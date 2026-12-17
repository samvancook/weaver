#!/usr/bin/env python3
from __future__ import annotations

import json
import hashlib
import re
import os
import sys
import uuid
import time
import sqlite3
import unicodedata
from datetime import datetime
from typing import Any

from video_excerpt_delivery import queue as queue_video_excerpt_deliveries, get_queue as get_video_excerpt_delivery_queue, claim as claim_video_excerpt_delivery, finish as finish_video_excerpt_delivery, review as review_video_excerpt_delivery

from weaver_runtime_db import (
    DEFAULT_DB_PATH,
    FIRESTORE_EXCERPT_RECORDS_COLLECTION,
    FIRESTORE_GRAPHICS_COMPLETIONS_COLLECTION,
    FIRESTORE_GRAPHICS_QC_QUEUE_COLLECTION,
    FIRESTORE_COLLECTION,
    is_firestore_ledger,
    normalize_handoff_record,
    connect_firestore_ledger,
    connect_runtime_db,
    ensure_runtime_schema,
    find_editable_project_link_conflicts,
    claim_graphics_handoff,
    get_excerpt_handoffs,
    get_graphics_handoff,
    get_graphics_handoffs,
    get_graphics_handoff_queue,
    get_latest_graphics_qc_reviews,
    get_latest_poetry_please_handoffs,
    get_pending_graphics_qc_records,
    rebuild_graphics_qc_queue_cards,
    insert_graphics_completion,
    insert_graphics_qc_review,
    insert_poetry_please_handoff,
    replace_graphics_request_items,
    upsert_excerpt_handoff,
    update_graphics_handoff,
    upsert_graphics_handoff_request,
    upsert_graphics_request,
    utc_now_iso,
)


FIRESTORE_HANDOFF_ACTIONS = {
    "upsert_excerpt_handoffs", "get_excerpt_handoffs", "reconcile_excerpt_handoff",
    "save_footage_event", "get_footage_events",
    "upsert_completions",
    "insert_qc_reviews",
    "insert_poetry_please_handoffs",
    "get_graphics_state",
    "get_pending_graphics_qc",
    "rebuild_graphics_qc_queue",
    "upsert_graphics_qc_queue_cards",
    "upsert_handoff_requests",
    "get_handoff_queue",
    "claim_handoff_request",
    "patch_handoff_request",
    "get_handoff_request",
    "get_handoff_requests",
    "get_graphics_completion",
    "audit_editable_project_links",
    "recover_stalled_pig_requests",
    "upsert_repair_requests",
    "list_repair_requests",
    "update_repair_request",
    "reconcile_repair_request",
    "upsert_excerpt_records",
    "get_excerpt_records",
    "upsert_curation_review",
    "get_curation_reviews",
    "upsert_video_curation_gate",
    "resolve_video_curation_identity",
    "claim_video_curation_handoff",
    "release_video_curation_handoff_claim",
    "finish_video_curation_handoff",
    "refresh_video_curation_receipt",
    "get_video_curation_gates", "get_video_media_classification",
    "get_video_media_resolutions", "save_video_media_resolution", "prepare_resolved_video_gate",
    "queue_video_excerpt_deliveries", "get_video_excerpt_delivery_queue", "claim_video_excerpt_delivery", "finish_video_excerpt_delivery", "review_video_excerpt_delivery",
    "claim_video_pipeline", "save_video_pipeline", "get_video_pipeline", "enqueue_video_pipeline", "reconcile_video_pipeline_gate",
    "get_video_hosted_media_verification", "save_video_hosted_media_verification",
}

EXPECTED_FIRESTORE_PROJECT_ID = "button-weaver-internal"
EXPECTED_FIRESTORE_DATABASE_ID = "weaverledger"
FIRESTORE_REPAIR_REQUESTS_COLLECTION = "poetryPleaseRepairRequests"
FIRESTORE_CURATION_REVIEWS_COLLECTION = "curationReviews"
FIRESTORE_VIDEO_CURATION_GATES_COLLECTION = "videoCurationGates"
FIRESTORE_EXCERPT_HANDOFFS_COLLECTION = "excerptHandoffs"
FIRESTORE_HOSTED_MEDIA_VERIFICATIONS = "videoHostedMediaVerifications"
PIG_REPAIR_CONTENT_TYPES = {"QI", "FPI"}


def validate_production_handoff_backend(action: str) -> None:
    if not os.environ.get("K_SERVICE") or action not in FIRESTORE_HANDOFF_ACTIONS:
        return
    expected = {
        "WEAVER_LEDGER_BACKEND": "firestore",
        "WEAVER_FIRESTORE_PROJECT_ID": EXPECTED_FIRESTORE_PROJECT_ID,
        "WEAVER_FIRESTORE_DATABASE_ID": EXPECTED_FIRESTORE_DATABASE_ID,
    }
    invalid = [
        f"{name}={os.environ.get(name, '')!r}"
        for name, value in expected.items()
        if os.environ.get(name, "").strip() != value
    ]
    if invalid:
        raise RuntimeError(
            "Production graphics handoff storage is misconfigured: " + ", ".join(invalid)
        )


def load_payload() -> dict[str, Any]:
    raw = sys.stdin.read().strip()
    if not raw:
        return {}
    return json.loads(raw)


def normalize_text(value: Any) -> str:
    return str(value or "").strip()


def normalize_content_type(value: Any, default: str = "QI") -> str:
    normalized = normalize_text(value).upper()
    if normalized in {"QI", "QUOTE IMAGE"}:
        return "QI"
    if normalized in {"FP", "FULL POEM"}:
        return "FP"
    if normalized in {"FPI", "FULL POEM IMAGE", "FULL POEM IMAGE-BACKED", "FULL POEM IMAGE BACKED"}:
        return "FPI"
    return default


def resolve_content_type(record: dict[str, Any], default: str = "") -> str:
    content_type = normalize_content_type(
        record.get("contentType")
        or record.get("imageType")
        or record.get("content_type")
        or record.get("image_type"),
        "",
    )
    if content_type:
        return "FPI" if content_type == "FP" else content_type
    notes = str(record.get("productionNotes") or record.get("notes") or "")
    for line in notes.splitlines():
        if ":" not in line:
            continue
        label, value = line.split(":", 1)
        if normalize_text(label).lower() in {"content type", "image type", "type"}:
            resolved = normalize_content_type(value, default)
            return "FPI" if resolved == "FP" else resolved
    identity_values = [
        record.get("requestId"),
        record.get("graphicsRequestId"),
        record.get("sourceRecordId"),
        record.get("recordId"),
        record.get("canonicalPoemId"),
        record.get("poemId"),
    ]
    if any(re.search(r"(^|[-:])FPI?($|[-:])", normalize_text(value), re.IGNORECASE) for value in identity_values):
        return "FPI"
    if any(re.search(r"(^|[-:])QI($|[-:])", normalize_text(value), re.IGNORECASE) for value in identity_values):
        return "QI"
    return default


def sync_completions(connection, payload: dict[str, Any]) -> dict[str, Any]:
    completions = payload.get("completions") or []
    written = 0
    request_ids: list[str] = []
    repair_returns: list[dict[str, Any]] = []

    for completion in completions:
        request_id = normalize_text(completion.get("requestId") or completion.get("graphicsRequestId"))
        if not request_id:
            continue
        declared_type = normalize_content_type(
            completion.get("contentType") or completion.get("imageType")
            or completion.get("content_type") or completion.get("image_type"),
            "",
        )
        existing_handoff = get_graphics_handoff(connection, request_id)
        existing_type = normalize_content_type(
            (existing_handoff or {}).get("contentType") or (existing_handoff or {}).get("imageType"),
            "",
        )
        if existing_type == "FP":
            existing_type = "FPI"
        if declared_type == "FP":
            declared_type = "FPI"
        if existing_type and declared_type and existing_type != declared_type:
            raise ValueError(
                f"graphicsRequestId already belongs to contentType {existing_type}, not {declared_type}"
            )
        # A replacement can omit its type. Keep the ledger request's established
        # QI/FPI identity instead of guessing from the replacement file/record ID.
        content_type = existing_type if existing_type and not declared_type else resolve_content_type(completion)
        if not content_type:
            raise ValueError(f"contentType is required for completion {request_id}")
        completion = {**completion, "contentType": content_type, "imageType": content_type}

        request_record = {
            "id": request_id,
            "request_status": "COMPLETED_RETURNED",
            "source_type": "weaver_sheet_queue",
            "content_type": content_type,
            "image_type": content_type,
            "book_title": normalize_text(completion.get("bookTitle")),
            "poem_title": normalize_text(completion.get("poemTitle")),
            "author": normalize_text(completion.get("author")),
            "quote_text": str(completion.get("quoteText") or ""),
            "source_record_id": normalize_text(completion.get("sourceRecordId") or completion.get("recordId")),
            "source_sheet_name": "Queue - Needs Graphics",
            "source_sheet_row": completion.get("sourceSheetRow") or completion.get("sheetRow"),
            "source_payload": completion,
            "updated_at": normalize_text(completion.get("completedAt")) or utc_now_iso(),
        }
        upsert_graphics_request(connection, request_record)
        replace_graphics_request_items(connection, request_id, [{
            "source_record_id": request_record["source_record_id"],
            "source_sheet_name": request_record["source_sheet_name"],
            "source_sheet_row": request_record["source_sheet_row"],
            "book_title": request_record["book_title"],
            "poem_title": request_record["poem_title"],
            "author": request_record["author"],
            "quote_text": request_record["quote_text"],
            "created_at": normalize_text(completion.get("completedAt")) or utc_now_iso(),
        }])

        insert_graphics_completion(connection, {
            "id": normalize_text(completion.get("completionId") or completion.get("id")),
            "graphics_request_id": request_id,
            "source_tool": normalize_text(completion.get("sourceTool")) or "P.I.G.",
            "content_type": content_type,
            "image_type": content_type,
            "asset_url": normalize_text(completion.get("assetUrl") or completion.get("assetLinkUrl") or completion.get("driveUrl")),
            "asset_preview_url": normalize_text(completion.get("assetPreviewUrl") or completion.get("previewUrl") or completion.get("thumbnailUrl")),
            "asset_file_id": normalize_text(completion.get("assetFileId") or completion.get("driveFileId") or completion.get("fileId")),
            "drive_file_id": normalize_text(completion.get("driveFileId") or completion.get("assetFileId") or completion.get("fileId")),
            "pig_project_id": normalize_text(completion.get("pigProjectId")),
            "editable_project_file_id": normalize_text(completion.get("editableProjectFileId") or completion.get("projectFileId")),
            "editable_project_url": normalize_text(completion.get("editableProjectUrl")),
            "editable_project_kind": normalize_text(completion.get("editableProjectKind")),
            "editable_project_schema_version": normalize_text(completion.get("editableProjectSchemaVersion")),
            "production_notes": str(completion.get("productionNotes") or completion.get("notes") or ""),
            "completion_status": "RETURNED",
            "completed_at": normalize_text(completion.get("completedAt")) or utc_now_iso(),
            "source_payload": completion,
        })
        handoff = upsert_graphics_handoff_request(connection, {
            "graphicsRequestId": request_id,
            "sourceSystem": "weaver",
            "sourceStatus": "needs_graphics",
            "contentType": content_type,
            "imageType": content_type,
            "sourceCompletionId": normalize_text(completion.get("completionId") or completion.get("id")),
            "sourcePayload": request_record,
        })
        ledger_request_id = normalize_text(handoff.get("graphicsRequestId")) or request_id
        update_graphics_handoff(connection, ledger_request_id, {
            "contentType": content_type,
            "imageType": content_type,
            "sourceCompletionId": normalize_text(completion.get("completionId") or completion.get("id")),
            "pigStatus": "uploaded",
            "handoffStatus": "sent_to_weaver_qc",
            "qcStatus": "pending",
            "assetUrl": completion.get("assetUrl") or completion.get("assetLinkUrl") or completion.get("driveUrl"),
            "assetSet": completion.get("assetSet") or [],
            "affectedCardIndex": completion.get("affectedCardIndex"),
            "assetPreviewUrl": completion.get("assetPreviewUrl") or completion.get("previewUrl") or completion.get("thumbnailUrl"),
            "assetFileId": completion.get("assetFileId") or completion.get("driveFileId") or completion.get("fileId"),
            "driveFileId": completion.get("driveFileId") or completion.get("assetFileId") or completion.get("fileId"),
            "driveFileName": completion.get("driveFileName") or completion.get("fileName"),
            "mimeType": completion.get("mimeType"),
            "exportType": completion.get("exportType"),
            "variant": completion.get("variant"),
            "version": completion.get("version"),
            "pigProjectId": completion.get("pigProjectId"),
            "editableProjectFileId": completion.get("editableProjectFileId") or completion.get("projectFileId"),
            "editableProjectUrl": completion.get("editableProjectUrl"),
            "editableProjectKind": completion.get("editableProjectKind"),
            "editableProjectSchemaVersion": completion.get("editableProjectSchemaVersion"),
            "editableProjectAvailable": bool(completion.get("editableProjectAvailable")),
            "candidatePigProjectId": completion.get("candidatePigProjectId"),
            "candidateEditableProjectFileId": completion.get("candidateEditableProjectFileId"),
            "candidateEditableProjectUrl": completion.get("candidateEditableProjectUrl"),
            "editableProjectValidationStatus": completion.get("editableProjectValidationStatus"),
            "editableProjectValidationError": completion.get("editableProjectValidationError") or {},
            "pigPayload": completion,
        })
        written += 1
        request_ids.append(request_id)
        completion_payload = completion.get("sourcePayload") if isinstance(completion.get("sourcePayload"), dict) else {}
        repair_request_id = normalize_text(
            completion.get("repairRequestId")
            or completion_payload.get("repairRequestId")
        )
        replacement_asset_link = normalize_text(
            completion.get("assetUrl")
            or completion.get("assetLinkUrl")
            or completion.get("driveUrl")
        )
        replacement_asset_id = normalize_text(
            completion.get("assetFileId")
            or completion.get("driveFileId")
            or completion.get("fileId")
            or completion.get("contentId")
            or completion.get("imageId")
        )
        if repair_request_id and replacement_asset_link:
            existing_repair = connection.get_raw_document(
                FIRESTORE_REPAIR_REQUESTS_COLLECTION, repair_document_id(repair_request_id)
            ) or {}
            replacement_context = {
                "assetSet": completion.get("assetSet") or [],
                "affectedCardIndex": completion.get("affectedCardIndex") or completion_payload.get("affectedCardIndex") or existing_repair.get("affectedCardIndex"),
                "contentType": content_type,
                "sourceRecordId": existing_repair.get("sourceRecordId") or completion.get("sourceRecordId") or "",
                "sourceRequestId": existing_repair.get("sourceRequestId") or "",
                "sourceCompletionId": existing_repair.get("sourceCompletionId") or "",
                "pigProjectId": completion.get("pigProjectId") or "",
                "editableProjectFileId": completion.get("editableProjectFileId") or completion.get("projectFileId") or "",
                "editableProjectUrl": completion.get("editableProjectUrl") or "",
            }
            repair_update = update_repair_request(connection, {
                "repairRequestId": repair_request_id,
                "update": {
                    "weaverRepairStatus": "returned_pending_sync",
                    "replacementAssetId": replacement_asset_id,
                    "replacementAssetLink": replacement_asset_link,
                    **replacement_context,
                    "replacementPigCompletionId": normalize_text(
                        completion.get("completionId") or completion.get("id")
                    ),
                    "replacementAvailableAt": normalize_text(completion.get("completedAt")) or utc_now_iso(),
                    "retryable": True,
                    "historyEvent": "replacement_asset_received",
                    "historyNote": request_id,
                },
            })
            if repair_update.get("ok"):
                repair_returns.append({
                    "repairRequestId": repair_request_id,
                    "replacementAssetId": replacement_asset_id,
                    "replacementAssetLink": replacement_asset_link,
                    **replacement_context,
                    "weaverJobId": request_id,
                    "pigJobId": normalize_text(
                        completion.get("pigJobId")
                        or completion.get("completionId")
                        or completion.get("id")
                    ),
                    "pigCompletionId": normalize_text(completion.get("completionId") or completion.get("id")),
                })

    return {
        "ok": True,
        "written": written,
        "request_ids": request_ids,
        "repairReturns": repair_returns,
    }


def sync_qc_reviews(connection, payload: dict[str, Any]) -> dict[str, Any]:
    reviews = payload.get("reviews") or []
    written = 0
    prepared = []
    completion_ids = set()

    # Resolve every submitted completion before writing any decision. A later
    # missing or mispaired completion must not leave earlier reviews approved.
    for review in reviews:
        storage_target = normalize_text(review.get("storageTarget")).lower()
        completion_id = normalize_text(review.get("pigCompletionId") or review.get("graphicsCompletionId"))
        request_id = normalize_text(review.get("graphicsRequestId"))
        if storage_target == "cleanup_sheet" and not completion_id and request_id:
            completion_id = f"cleanup:{request_id}"
        if storage_target not in {"firestore", "pig_sheet", "cleanup_sheet"} or not completion_id:
            raise ValueError("Every QC review must identify its queue and completion")

        if not request_id:
            raise ValueError(f"graphicsRequestId is required for QC completion {completion_id}")
        if completion_id in completion_ids:
            raise ValueError(f"QC completion {completion_id} was submitted more than once")
        completion_ids.add(completion_id)
        if normalize_text(review.get("qcDecision")).lower() not in {"approve", "reject", "replace"}:
            raise ValueError(f"A valid QC decision is required for completion {completion_id}")
        content_type = resolve_content_type(review)
        if not content_type:
            raise ValueError(f"contentType is required for QC review {request_id}")

        if storage_target == "firestore":
            completion = connection.get_raw_document(
                FIRESTORE_GRAPHICS_COMPLETIONS_COLLECTION,
                completion_id,
            ) or {}
            completion_request_id = normalize_text(completion.get("graphicsRequestId"))
            if not completion_request_id:
                raise ValueError(f"Firestore completion {completion_id} was not found")
            if completion_request_id != request_id:
                raise ValueError(
                    f"Firestore completion {completion_id} belongs to {completion_request_id}, not {request_id}"
                )
            completion_payload = (
                completion.get("sourcePayload")
                if isinstance(completion.get("sourcePayload"), dict)
                else {}
            )
            pig_project_id = normalize_text(
                completion.get("pigProjectId") or completion_payload.get("pigProjectId")
            )
            editable_project_file_id = normalize_text(
                completion.get("editableProjectFileId")
                or completion_payload.get("editableProjectFileId")
                or completion_payload.get("projectFileId")
            )
            editable_project_url = normalize_text(
                completion.get("editableProjectUrl") or completion_payload.get("editableProjectUrl")
            )
            source_identity = completion.get("sourceIdentity") or completion_payload.get("sourceIdentity")
            if not isinstance(source_identity, dict):
                source_identity = {}
            content_id = normalize_text(
                completion.get("contentId")
                or completion.get("imageId")
                or completion_payload.get("contentId")
                or completion_payload.get("imageId")
                or completion_payload.get("sourceRecordId")
            )
            image_id = normalize_text(
                completion.get("imageId") or completion_payload.get("imageId") or content_id
            )
            text_hash = normalize_text(
                completion.get("textHash")
                or completion_payload.get("textHash")
                or source_identity.get("textHash")
            )
            editable_project_available = bool(
                pig_project_id and editable_project_file_id and editable_project_url
            )
            review = {
                **review,
                "pigProjectId": pig_project_id if editable_project_available else "",
                "editableProjectFileId": editable_project_file_id if editable_project_available else "",
                "editableProjectUrl": editable_project_url if editable_project_available else "",
                "editableProjectAvailable": editable_project_available,
                "contentId": content_id,
                "imageId": image_id,
                "sourceIdentity": source_identity,
                "textHash": text_hash,
            }

        prepared.append((review, storage_target, completion_id, request_id, content_type))

    for review, storage_target, completion_id, request_id, content_type in prepared:
        if storage_target != "firestore":
            upsert_graphics_request(connection, {
                "id": request_id,
                "request_status": "COMPLETED_RETURNED",
                "source_type": "weaver_sheet_queue",
                "content_type": content_type,
                "image_type": content_type,
                "book_title": normalize_text(review.get("bookTitle")),
                "poem_title": normalize_text(review.get("poemTitle")),
                "author": normalize_text(review.get("author")),
                "quote_text": str(review.get("quoteText") or ""),
                "source_record_id": normalize_text(review.get("recordId")),
                "source_sheet_name": str(review.get("storageTarget") or ""),
                "source_sheet_row": review.get("sheetRow") or 0,
                "source_payload": review,
                "latest_completion_id": completion_id,
            })

            insert_graphics_completion(connection, {
                "id": completion_id,
                "graphics_request_id": request_id,
                "source_tool": normalize_text(review.get("sourceTool") or "P.I.G."),
                "content_type": content_type,
                "image_type": content_type,
                "asset_url": str(review.get("assetUrl") or ""),
                "asset_preview_url": str(review.get("assetPreviewUrl") or review.get("assetUrl") or ""),
                "production_notes": str(review.get("notes") or ""),
                "completion_status": "RETURNED",
                "completed_at": normalize_text(review.get("completedAt")) or utc_now_iso(),
                "source_payload": review,
            })

        insert_graphics_qc_review(connection, {
            "graphics_completion_id": completion_id,
            "decision": normalize_text(review.get("qcDecision")).upper(),
            "metadata_issue": normalize_text(review.get("metadataIssue")),
            "aesthetic_issue": normalize_text(review.get("aestheticIssue")),
            "note": str(review.get("qcNote") or ""),
            "reviewed_by": normalize_text(review.get("reviewedBy")),
            "reviewed_at": utc_now_iso(),
            "source_payload": review,
        })
        decision = normalize_text(review.get("qcDecision")).lower()
        if request_id:
            revision_reject = decision == "reject" and is_revision_reject(review)
            if storage_target == "firestore":
                ledger_request_id = request_id
            else:
                handoff = upsert_graphics_handoff_request(connection, {
                    "graphicsRequestId": request_id,
                    "sourceSystem": "weaver",
                    "sourceStatus": "qc_review",
                    "contentType": content_type,
                    "imageType": content_type,
                    "sourceCompletionId": completion_id,
                    "sourcePayload": review,
                    "handoffStatus": "sent_to_weaver_qc",
                    "pigStatus": "uploaded",
                    "qcStatus": "pending",
                })
                ledger_request_id = normalize_text(handoff.get("graphicsRequestId")) or request_id
            update_graphics_handoff(connection, ledger_request_id, {
                "contentType": content_type,
                "imageType": content_type,
                "sourceCompletionId": completion_id,
                "handoffStatus": "approved" if decision == "approve" else "rejected",
                "pigStatus": "not_started" if revision_reject else None,
                "qcStatus": "approved" if decision == "approve" else ("needs_revision" if revision_reject else "rejected"),
                "assetUrl": str(review.get("assetUrl") or review.get("assetLinkUrl") or ""),
                "assetPreviewUrl": str(review.get("assetPreviewUrl") or ""),
                "pigProjectId": str(review.get("pigProjectId") or ""),
                "editableProjectFileId": str(review.get("editableProjectFileId") or ""),
                "editableProjectUrl": str(review.get("editableProjectUrl") or ""),
                "editableProjectAvailable": bool(review.get("editableProjectAvailable")),
                "contentId": str(review.get("contentId") or ""),
                "imageId": str(review.get("imageId") or ""),
                "sourceIdentity": review.get("sourceIdentity") or {},
                "textHash": str(review.get("textHash") or ""),
                "qcPayload": review,
            })
        written += 1

    return {
        "ok": True,
        "written": written,
        "skipped": [],
    }


def upsert_graphics_qc_queue_cards(connection, payload: dict[str, Any]) -> dict[str, Any]:
    cards = payload.get("cards") or []
    written = 0
    for card in cards:
        request_id = normalize_text(card.get("graphicsRequestId"))
        completion_id = normalize_text(card.get("pigCompletionId"))
        if not completion_id and normalize_text(card.get("storageTarget")).lower() == "cleanup_sheet":
            completion_id = f"cleanup:{request_id}"
        if not completion_id:
            continue
        connection.write_raw_document(FIRESTORE_GRAPHICS_QC_QUEUE_COLLECTION, completion_id, {
            **card,
            "pigCompletionId": completion_id,
            "isPendingQc": True,
            "updatedAt": utc_now_iso(),
        })
        written += 1
    return {"ok": True, "written": written}


def is_revision_reject(review: dict[str, Any]) -> bool:
    reject_reason = normalize_text(
        review.get("rejectReason")
        or review.get("qcRejectReason")
        or review.get("revisionReason")
        or review.get("reworkReason")
        or review.get("qcStatus")
    ).lower()
    if reject_reason in {"needs_revision", "correct_and_recreate"}:
        return True
    qc_note = normalize_text(review.get("qcNote") or review.get("graphicsQcNote")).lower()
    return "reject reason: correct and recreate" in qc_note


def sync_poetry_please_handoffs(connection, payload: dict[str, Any]) -> dict[str, Any]:
    handoffs = payload.get("handoffs") or []
    written = 0

    for handoff in handoffs:
      completion_id = normalize_text(handoff.get("graphics_completion_id") or handoff.get("graphicsCompletionId"))
      if not completion_id:
          continue

      insert_poetry_please_handoff(connection, {
          "graphics_completion_id": completion_id,
          "handoff_status": normalize_text(handoff.get("handoff_status") or handoff.get("handoffStatus")),
          "handoff_mode": normalize_text(handoff.get("handoff_mode") or handoff.get("handoffMode")) or "auto",
          "handed_off_at": normalize_text(handoff.get("handed_off_at") or handoff.get("handedOffAt")) or utc_now_iso(),
          "poetry_please_item_id": normalize_text(handoff.get("poetry_please_item_id") or handoff.get("poetryPleaseItemId")),
          "payload": handoff.get("payload") or {},
      })
      written += 1

    return {
        "ok": True,
        "written": written,
    }


def sync_excerpt_handoffs(connection, payload: dict[str, Any]) -> dict[str, Any]:
    handoffs = payload.get("handoffs") or []
    if payload.get("handoff"):
        handoffs = [payload["handoff"]]
    if hasattr(connection, "get_raw_document_versioned"):
        records = []
        for handoff in handoffs:
            record_id = normalize_text(handoff.get("recordId"))
            if not record_id:
                raise ValueError("recordId is required")
            document_id = excerpt_handoff_document_id(record_id)
            existing, version = connection.get_raw_document_versioned(FIRESTORE_EXCERPT_HANDOFFS_COLLECTION, document_id)
            existing = existing or {}
            if (existing.get("delivery") or {}).get("schemaVersion") == "1":
                raise ValueError("Scheduled video excerpt delivery requires its guarded queue actions")
            if existing.get("sourceRecordId") and existing.get("sourceRecordId") != handoff.get("sourceRecordId"):
                raise ValueError("Excerpt handoff source identity changed")
            if existing.get("reconciliation"):
                if (handoff.get("handoffStatus") != "sent"
                        or handoff.get("poetryPleaseItemId") != existing.get("poetryPleaseItemId")
                        or excerpt_receipt_fingerprint(handoff.get("excerpt")) != excerpt_receipt_fingerprint(existing.get("excerpt"))):
                    raise ValueError("Verified excerpt receipt changed; reconcile before another write")
            record = {**existing, **handoff, "recordId": record_id,
                      "createdAt": existing.get("createdAt") or handoff.get("createdAt") or utc_now_iso(),
                      "ledgerUpdatedAt": utc_now_iso()}
            saved = (connection.write_raw_document_if_unchanged(FIRESTORE_EXCERPT_HANDOFFS_COLLECTION, document_id, record, version)
                     if version else connection.create_raw_document_if_absent(FIRESTORE_EXCERPT_HANDOFFS_COLLECTION, document_id, record))
            if not saved:
                raise ValueError("Excerpt handoff changed concurrently; refresh before retry")
            records.append(saved)
    else:
        records = [upsert_excerpt_handoff(connection, handoff) for handoff in handoffs]
    return {"ok": True, "records": records, "count": len(records)}


def excerpt_handoff_document_id(record_id):
    return hashlib.sha256(record_id.encode("utf-8")).hexdigest()[:32]


def excerpt_receipt_fingerprint(value):
    text = " ".join(unicodedata.normalize("NFKC", str(value or "")).split()).lower()
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def legacy_excerpt_handoffs(record_ids):
    # Historical image data is a read-only compatibility baseline, never the
    # destination of a hosted status update. Firestore always overrides it.
    if not DEFAULT_DB_PATH.exists():
        return []
    with sqlite3.connect(f"file:{DEFAULT_DB_PATH}?mode=ro", uri=True) as legacy:
        legacy.row_factory = sqlite3.Row
        if not legacy.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='excerpt_handoff_ledger'").fetchone():
            return []
        return get_excerpt_handoffs(legacy, record_ids)


def fetch_excerpt_handoffs(connection, payload: dict[str, Any]) -> dict[str, Any]:
    record_ids = payload.get("recordIds") or []
    if hasattr(connection, "list_raw_documents"):
        baseline = legacy_excerpt_handoffs(record_ids)
        if record_ids and len(record_ids) <= 20:
            durable = [connection.get_raw_document(FIRESTORE_EXCERPT_HANDOFFS_COLLECTION, excerpt_handoff_document_id(record_id))
                       for record_id in record_ids]
        else:
            durable = connection.list_raw_documents(FIRESTORE_EXCERPT_HANDOFFS_COLLECTION)
            if record_ids:
                requested = set(record_ids)
                durable = [row for row in durable if row.get("recordId") in requested]
        merged = {row["recordId"]: row for row in baseline}
        merged.update({row["recordId"]: row for row in durable if row})
        return {"ok": True, "records": list(merged.values()), "backend": "firestore", "legacyBaseline": True}
    return {
        "ok": True,
        "records": get_excerpt_handoffs(connection, record_ids),
    }


def reconcile_excerpt_handoff(connection, payload):
    if not hasattr(connection, "get_raw_document_versioned"):
        raise ValueError("Excerpt receipt reconciliation requires Firestore")
    expected = payload.get("expectedRecord") or {}
    receipt = payload.get("receipt") or {}
    record_id = normalize_text(expected.get("recordId"))
    if not record_id or not normalize_text(payload.get("checkedBy")):
        raise ValueError("Exact handoff and verified actor required")
    document_id = excerpt_handoff_document_id(record_id)
    current, version = connection.get_raw_document_versioned(FIRESTORE_EXCERPT_HANDOFFS_COLLECTION, document_id)
    if current is None:
        current = next((row for row in legacy_excerpt_handoffs([record_id]) if row["recordId"] == record_id), None)
    if current is None and payload.get("approvedBaseline") is True:
        # Only the server's freshly re-read approved source can seed an absent
        # ledger. Receipt verification and create-if-absent still apply below.
        current = expected
    if current != expected:
        return {"ok": True, "saved": False, "reason": "excerpt_handoff_changed"}
    if (current.get("delivery") or {}).get("schemaVersion") == "1" and current["delivery"].get("state") in {"sending", "needs_source_review"}:
        return {"ok": True, "saved": False, "reason": "excerpt_delivery_requires_source_review"}
    chain = receipt.get("survivorChain") or []
    original = normalize_text(receipt.get("originalCanonicalExcerptId"))
    chain_ids = set()
    if chain:
        if not original or not isinstance(chain, list) or len(chain) > 8:
            return {"ok": True, "saved": False, "reason": "excerpt_survivor_unverified"}
        cursor = original
        chain_ids.add(cursor)
        for link in chain:
            if (not isinstance(link, dict) or link.get("fromItemId") != cursor
                    or not isinstance(link.get("toItemId"), str) or not link["toItemId"].strip()
                    or link["toItemId"] != link["toItemId"].strip() or link["toItemId"] in chain_ids):
                return {"ok": True, "saved": False, "reason": "excerpt_survivor_unverified"}
            cursor = link["toItemId"]
            chain_ids.add(cursor)
        if cursor != receipt.get("canonicalExcerptId"):
            return {"ok": True, "saved": False, "reason": "excerpt_survivor_unverified"}
    elif original:
        return {"ok": True, "saved": False, "reason": "excerpt_survivor_unverified"}
    checked_at = receipt.get("checkedAtMs")
    if (receipt.get("verified") is not True or not isinstance(checked_at, (float, int))
            or not 0 <= time.time() * 1000 - checked_at <= 30000
            or receipt.get("sourceRecordId") != current.get("sourceRecordId")
            or receipt.get("excerptFingerprint") != excerpt_receipt_fingerprint(current.get("excerpt"))
            or not normalize_text(receipt.get("canonicalExcerptId"))
            or not receipt.get("importLedgerIds")
            or current.get("handoffStatus") not in {"failed", "queued", "sent"}
            or current.get("poetryPleaseItemId") not in {None, "", receipt.get("canonicalExcerptId"), *chain_ids}):
        return {"ok": True, "saved": False, "reason": "excerpt_receipt_unverified"}
    prior_receipt = (current.get("reconciliation") or {}).get("receipt") or {}
    delivery = current.get("delivery") or {}
    if (current.get("handoffStatus") == "sent" and prior_receipt.get("verified") is True
            and prior_receipt.get("canonicalExcerptId") == receipt.get("canonicalExcerptId")
            and prior_receipt.get("excerptFingerprint") == receipt.get("excerptFingerprint")
            and current.get("poetryPleaseItemId") == receipt.get("canonicalExcerptId")
            and not current.get("errorMessage")
            and (delivery.get("schemaVersion") != "1"
                 or delivery.get("state") == "received" and not delivery.get("lastCheckError"))):
        return {"ok": True, "saved": True, "alreadyVerified": True, "record": current}
    now = utc_now_iso()
    audit = {"checkedBy": payload["checkedBy"], "checkedAt": now, "receipt": receipt,
             "previousStatus": current.get("handoffStatus"), "previousError": current.get("errorMessage"),
             "previousHandedOffAt": current.get("handedOffAt"),
             "previousPoetryPleaseItemId": current.get("poetryPleaseItemId"), "mode": "receipt_only_no_resend"}
    if current.get("reconciliation"):
        audit["previousReconciliation"] = current["reconciliation"]
    if delivery:
        audit["previousDelivery"] = delivery
    record = {**current, "handoffStatus": "sent", "poetryPleaseItemId": receipt["canonicalExcerptId"],
              "errorMessage": "", "reconciliation": audit, "ledgerUpdatedAt": now}
    if (current.get("delivery") or {}).get("schemaVersion") == "1":
        record["delivery"] = {**current["delivery"], "state": "received", "leaseExpiresAt": 0,
                              "checkedAt": now, "lastCheckError": ""}
    saved = (connection.write_raw_document_if_unchanged(FIRESTORE_EXCERPT_HANDOFFS_COLLECTION, document_id, record, version)
                     if version else connection.create_raw_document_if_absent(FIRESTORE_EXCERPT_HANDOFFS_COLLECTION, document_id, record))
    return {"ok": True, "saved": bool(saved), "record": saved, "reason": "" if saved else "excerpt_handoff_changed"}


def normalize_excerpt_record(record: dict[str, Any]) -> dict[str, Any]:
    source_record_id = normalize_text(record.get("sourceRecordId") or record.get("recordId"))
    if not source_record_id:
        raise ValueError("sourceRecordId is required")
    now = utc_now_iso()
    return {
        "recordId": source_record_id,
        "sourceKind": normalize_text(record.get("sourceKind")) or "weaver",
        "sourceRecordId": source_record_id,
        "sourceRow": int(record.get("sourceRow") or 0),
        "intakeMode": normalize_text(record.get("intakeMode")),
        "intakeLabel": normalize_text(record.get("intakeLabel")),
        "submittedBy": normalize_text(record.get("submittedBy") or record.get("email")),
        "author": normalize_text(record.get("author")),
        "poemTitle": normalize_text(record.get("poemTitle") or record.get("title")),
        "bookTitle": normalize_text(record.get("bookTitle")),
        "excerptText": str(record.get("excerptText") or record.get("quote") or ""),
        "poemKey": normalize_text(record.get("poemKey") or record.get("poem_key")),
        "poemKeySource": normalize_text(record.get("poemKeySource") or record.get("poem_key_source")),
        "sourceEvent": normalize_text(record.get("sourceEvent") or record.get("eventName")),
        "sourceVideoUrl": normalize_text(record.get("sourceVideoUrl")),
        "sourceVideoSetId": normalize_text(record.get("sourceVideoSetId") or record.get("prioritySetId")),
        "sourceVideoFolderId": normalize_text(record.get("sourceVideoFolderId") or record.get("sourceFolderId")),
        "sourceVideoFileId": normalize_text(record.get("sourceVideoFileId") or record.get("sourceFileId")),
        "sourceVideoFileName": normalize_text(record.get("sourceVideoFileName") or record.get("sourceFileName")),
        "curationRating": normalize_text(record.get("curationRating") or record.get("rating")),
        "curationLegacyScore": record.get("curationLegacyScore"),
        "curationNotes": str(record.get("curationNotes") or ""),
        "notes": str(record.get("notes") or ""),
        "contentType": normalize_text(record.get("contentType")) or "EXC",
        "releaseCatalog": normalize_text(record.get("releaseCatalog")),
        "bookShortener": normalize_text(record.get("bookShortener")),
        "socialMediaHandle": normalize_text(record.get("socialMediaHandle")),
        "reviewDecision": normalize_text(record.get("reviewDecision")).upper(),
        "approvedForUse": bool(record.get("approvedForUse")),
        "approvedForQuoteImage": bool(record.get("approvedForQuoteImage")),
        "approvedForGraphics": bool(record.get("approvedForGraphics")),
        "useForInt": bool(record.get("useForInt")),
        "excluded": bool(record.get("excluded")),
        "needsCorrection": bool(record.get("needsCorrection")),
        "correctionNote": str(record.get("correctionNote") or ""),
        "correctedAuthor": normalize_text(record.get("correctedAuthor")),
        "correctedPoemTitle": normalize_text(record.get("correctedPoemTitle") or record.get("correctedTitle")),
        "correctedBookTitle": normalize_text(record.get("correctedBookTitle")),
        "correctedExcerptText": str(record.get("correctedExcerptText") or record.get("correctedExcerpt") or ""),
        "duplicateGroupId": normalize_text(record.get("duplicateGroupId")),
        "validation": record.get("validation") if isinstance(record.get("validation"), dict) else {},
        "sourcePayload": record.get("sourcePayload") if isinstance(record.get("sourcePayload"), dict) else record,
        "createdAt": normalize_text(record.get("createdAt")) or now,
        "updatedAt": normalize_text(record.get("updatedAt")) or now,
    }


def upsert_excerpt_records(connection, payload: dict[str, Any]) -> dict[str, Any]:
    records = payload.get("records") or []
    if payload.get("record"):
        records = [payload["record"]]
    written = []
    for source in records:
        record = normalize_excerpt_record(source)
        existing = connection.get_raw_document(
            FIRESTORE_EXCERPT_RECORDS_COLLECTION,
            record["sourceRecordId"],
        ) or {}
        if payload.get("intakeOnly") and existing:
            # An intake replay confirms the original save; it is not a review
            # edit. Do not rewrite even unchanged fields: a concurrent approval
            # or correction may have advanced since the intake was submitted.
            written.append(existing)
            continue
        merged = {
            **existing,
            **record,
            "createdAt": normalize_text(existing.get("createdAt")) or record["createdAt"],
        }
        if not record["poemKey"] and existing.get("poemKey"):
            merged["poemKey"] = existing["poemKey"]
            merged["poemKeySource"] = existing.get("poemKeySource", "")
        written.append(connection.write_raw_document(
            FIRESTORE_EXCERPT_RECORDS_COLLECTION,
            record["sourceRecordId"],
            merged,
        ))
    return {"ok": True, "records": written, "count": len(written)}


def fetch_excerpt_records(connection, payload: dict[str, Any]) -> dict[str, Any]:
    record_ids = {
        normalize_text(value)
        for value in (payload.get("recordIds") or [])
        if normalize_text(value)
    }
    records = connection.list_raw_documents(FIRESTORE_EXCERPT_RECORDS_COLLECTION)
    if record_ids:
        records = [record for record in records if normalize_text(record.get("sourceRecordId")) in record_ids]
    records.sort(key=lambda record: normalize_text(record.get("createdAt")))
    return {"ok": True, "records": records, "count": len(records)}


def upsert_curation_review(connection, payload: dict[str, Any]) -> dict[str, Any]:
    source = payload.get("review") or payload
    priority_set_id = normalize_text(source.get("prioritySetId"))
    source_file_id = normalize_text(source.get("sourceFileId"))
    reviewer_email = normalize_text(source.get("reviewerEmail") or source.get("email")).lower()
    rating = normalize_text(source.get("rating")).lower()
    legacy_import = bool(source.get("legacyImport"))
    numeric_score = source.get("numericScore") if source.get("ratingSource") == "numeric" else None
    if numeric_score is not None:
        if isinstance(numeric_score, bool) or not isinstance(numeric_score, (int, float)) or not 1 <= numeric_score <= 10:
            raise ValueError("numericScore must be between 1 and 10")
    raw_legacy_score = source.get("legacyScore")
    legacy_score = None
    if raw_legacy_score not in (None, ""):
        try:
            legacy_score = float(raw_legacy_score)
        except (TypeError, ValueError) as error:
            raise ValueError("legacyScore must be numeric") from error
        if not 0 <= legacy_score <= 10:
            raise ValueError("legacyScore must be between 0 and 10")
    if not priority_set_id or not source_file_id or not reviewer_email:
        raise ValueError("prioritySetId, sourceFileId, and reviewerEmail are required")
    if not legacy_import and rating not in {"dislike", "meh", "like", "moved_me"}:
        raise ValueError("rating must be dislike, meh, like, or moved_me")
    review_id = hashlib.sha256(
        f"{priority_set_id}|{source_file_id}|{reviewer_email}".encode("utf-8")
    ).hexdigest()[:32]
    now = utc_now_iso()
    existing = connection.get_raw_document(FIRESTORE_CURATION_REVIEWS_COLLECTION, review_id) or {}
    excerpt_record_ids = {
        normalize_text(value)
        for value in (existing.get("excerptRecordIds") or [])
        if normalize_text(value)
    }
    if normalize_text(source.get("excerptRecordId")):
        excerpt_record_ids.add(normalize_text(source.get("excerptRecordId")))
    legacy_rating = ""
    if legacy_score is not None:
        if legacy_score < 3.75:
            legacy_rating = "dislike"
        elif legacy_score < 6.25:
            legacy_rating = "meh"
        elif legacy_score < 8.75:
            legacy_rating = "like"
        else:
            legacy_rating = "moved_me"
    existing_rating = normalize_text(existing.get("rating")).lower()
    preserve_current_rating = (
        legacy_import
        and existing_rating in {"dislike", "meh", "like", "moved_me"}
        and normalize_text(existing.get("ratingSource")) != "legacy_import"
    )
    record = {
        **existing,
        "reviewId": review_id,
        "prioritySetId": priority_set_id,
        "sourceFolderId": normalize_text(source.get("sourceFolderId")),
        "sourceFileId": source_file_id,
        "sourceFileName": normalize_text(source.get("sourceFileName")),
        "sourceVideoUrl": normalize_text(source.get("sourceVideoUrl")),
        "eventName": normalize_text(source.get("eventName")),
        "author": normalize_text(source.get("author")),
        "poemTitle": normalize_text(source.get("poemTitle")),
        "bookTitle": normalize_text(source.get("bookTitle")),
        "reviewerEmail": reviewer_email,
        "rating": existing_rating if preserve_current_rating else (legacy_rating if legacy_import else rating),
        "ratingSource": normalize_text(existing.get("ratingSource")) if preserve_current_rating else ("legacy_import" if legacy_import else ("numeric" if numeric_score is not None else "current")),
        "notes": str(existing.get("notes") or "") if preserve_current_rating else (str(source.get("legacyNotes") or "") if legacy_import else str(source.get("notes") or "")),
        "excerptRecordIds": sorted(excerpt_record_ids),
        "status": "reviewed",
        "createdAt": normalize_text(existing.get("createdAt")) or now,
        "updatedAt": now,
    }
    if not preserve_current_rating:
        record.pop("numericScore", None)
        if numeric_score is not None:
            record["numericScore"] = numeric_score
    if legacy_score is not None:
        record.update({
            "legacyScore": legacy_score,
            "legacyRating": legacy_rating,
            "legacyNotes": str(source.get("legacyNotes") or ""),
            "legacyReviewedAt": normalize_text(source.get("legacyReviewedAt")),
            "legacySourceSpreadsheetId": normalize_text(source.get("legacySourceSpreadsheetId")),
            "legacySource": normalize_text(source.get("legacySource")) or "numeric_curation_form",
        })
    return {
        "ok": True,
        "record": connection.write_raw_document(
            FIRESTORE_CURATION_REVIEWS_COLLECTION,
            review_id,
            record,
        ),
    }


def fetch_curation_reviews(connection, payload: dict[str, Any]) -> dict[str, Any]:
    priority_set_id = normalize_text(payload.get("prioritySetId"))
    reviewer_email = normalize_text(payload.get("reviewerEmail") or payload.get("email")).lower()
    records = connection.list_raw_documents(FIRESTORE_CURATION_REVIEWS_COLLECTION)
    if priority_set_id:
        records = [record for record in records if normalize_text(record.get("prioritySetId")) == priority_set_id]
    if reviewer_email:
        records = [record for record in records if normalize_text(record.get("reviewerEmail")).lower() == reviewer_email]
    return {"ok": True, "records": records, "count": len(records)}


def upsert_video_curation_gate(connection, payload: dict[str, Any]) -> dict[str, Any]:
    source = payload.get("gate") or payload
    priority_set_id = normalize_text(source.get("prioritySetId"))
    source_file_id = normalize_text(source.get("sourceFileId"))
    decision = normalize_text(source.get("decision")).lower()
    if not priority_set_id or not source_file_id:
        raise ValueError("prioritySetId and sourceFileId are required")
    if decision not in {"send_to_editing", "ready_for_poetry_please", "hold", "reject"}:
        raise ValueError("Unsupported video curation decision")
    publishable_asset_url = normalize_text(source.get("publishableAssetUrl"))
    if decision == "ready_for_poetry_please" and not publishable_asset_url:
        raise ValueError("A final publishable asset is required before Poetry Please handoff")

    gate_id = hashlib.sha256(f"{priority_set_id}|{source_file_id}".encode("utf-8")).hexdigest()[:32]
    now = utc_now_iso()
    existing = connection.get_raw_document(FIRESTORE_VIDEO_CURATION_GATES_COLLECTION, gate_id) or {}
    accepted_handoff = existing.get("poetryPleaseHandoff") or {}
    if normalize_text(accepted_handoff.get("status")) == "sent_to_poetry_please":
        accepted_source = normalize_text(accepted_handoff.get("sourceRecordId"))
        incoming_source = normalize_text(source.get("sourceReviewFileId")) or source_file_id
        if accepted_source and accepted_source != f"weaver:video:{incoming_source}":
            raise ValueError("An accepted video cannot change its original review source")
    selected_excerpt_record_ids = sorted({
        normalize_text(value)
        for value in (source.get("selectedExcerptRecordIds") or [])
        if normalize_text(value)
    })
    handoff_update = source.get("poetryPleaseHandoff")
    if not isinstance(handoff_update, dict):
        handoff_update = {}
    poetry_please_handoff = {
        **(existing.get("poetryPleaseHandoff") or {}),
        **handoff_update,
    }
    history = list(existing.get("history") or [])
    if handoff_update:
        history.append({
            "event": "poetry_please_handoff",
            "status": normalize_text(handoff_update.get("status")),
            "at": now,
        })
    else:
        history.append({
            "decision": decision,
            "decidedBy": normalize_text(source.get("decidedBy")),
            "note": str(source.get("note") or ""),
            "at": now,
        })
    handoff_status = "ready" if decision == "ready_for_poetry_please" else "not_applicable"
    # A later decision edit must not make a held or completed attempt appear
    # ready again. The attempt result remains authoritative until reconciled.
    if poetry_please_handoff.get("status"):
        handoff_status = normalize_text(poetry_please_handoff.get("status"))
    record = {
        **existing,
        "gateId": gate_id,
        "candidateId": f"weaver:video:{priority_set_id}:{source_file_id}",
        "videoRecordId": normalize_text(source.get("videoRecordId")) or normalize_text(existing.get("videoRecordId")) or f"weaver:video:{source_file_id}",
        "prioritySetId": priority_set_id,
        "sourceFileId": source_file_id,
        "sourceReviewFileId": normalize_text(source.get("sourceReviewFileId")) or normalize_text(existing.get("sourceReviewFileId")),
        "footageConnections": source.get("footageConnections", existing.get("footageConnections", [])),
        "sourceFileName": normalize_text(source.get("sourceFileName")),
        "sourceVideoUrl": normalize_text(source.get("sourceVideoUrl")),
        "author": normalize_text(source.get("author")),
        "poemTitle": normalize_text(source.get("poemTitle")),
        "bookTitle": normalize_text(source.get("bookTitle")),
        "eventName": normalize_text(source.get("eventName")),
        "sourceEvent": normalize_text(source.get("sourceEvent")) or normalize_text(existing.get("sourceEvent")),
        "sourceEventLabel": normalize_text(source.get("sourceEventLabel")) or normalize_text(existing.get("sourceEventLabel")),
        "eventReleaseCatalog": normalize_text(source.get("eventReleaseCatalog")) or normalize_text(existing.get("eventReleaseCatalog")),
        "releaseCatalog": normalize_text(source.get("releaseCatalog")) or normalize_text(existing.get("releaseCatalog")),
        "releaseStatus": normalize_text(source.get("releaseStatus")),
        "publicationRestricted": bool(source.get("publicationRestricted")),
        "baseScore": source.get("baseScore"),
        "excerptBonus": source.get("excerptBonus"),
        "candidateScore": source.get("candidateScore"),
        "selectedExcerptRecordIds": selected_excerpt_record_ids,
        "decision": decision,
        "status": decision,
        "editingInstructions": str(source.get("editingInstructions") or ""),
        "publishableAssetUrl": publishable_asset_url,
        "handoffStatus": handoff_status,
        "poetryPleaseHandoff": poetry_please_handoff,
        "note": str(source.get("note") or ""),
        "decidedBy": normalize_text(source.get("decidedBy")),
        "decidedAt": normalize_text(existing.get("decidedAt")) if handoff_update else now,
        "history": history[-20:],
        "createdAt": normalize_text(existing.get("createdAt")) or now,
        "updatedAt": now,
    }
    return {
        "ok": True,
        "record": connection.write_raw_document(FIRESTORE_VIDEO_CURATION_GATES_COLLECTION, gate_id, record),
    }


def resolve_video_curation_identity(connection, payload: dict[str, Any]) -> dict[str, Any]:
    priority_set_id = normalize_text(payload.get("prioritySetId"))
    source_file_id = normalize_text(payload.get("sourceFileId"))
    review = payload.get("review") or {}
    root = normalize_text(review.get("sourceReviewFileId"))
    gate_id = hashlib.sha256(f"{priority_set_id}|{source_file_id}".encode("utf-8")).hexdigest()[:32]
    existing, update_time = connection.get_raw_document_versioned(FIRESTORE_VIDEO_CURATION_GATES_COLLECTION, gate_id)
    prior_handoff = (existing or {}).get("poetryPleaseHandoff") or {}
    legacy_raw_block = ((existing or {}).get("handoffStatus") == "blocked"
                        and prior_handoff.get("status") == "blocked"
                        and prior_handoff.get("sourceRecordId") == f"weaver:video:{source_file_id}"
                        and prior_handoff.get("error") == "final_asset_matches_raw_source"
                        and prior_handoff.get("ok") is False
                        and not any(normalize_text(prior_handoff.get(key)) for key in
                                    ["attemptId", "canonicalVideoId", "canonicalVideoUrl", "finalAssetUrl"]))
    if (not existing or existing != payload.get("expectedGate")
            or existing.get("prioritySetId") != priority_set_id or existing.get("sourceFileId") != source_file_id
            or existing.get("decision") != "ready_for_poetry_please"
            or existing.get("sourceReviewFileId")
            or (prior_handoff.get("status") and not legacy_raw_block)
            or not root or root not in (review.get("reviewSourceFileIds") or [])
            or not normalize_text(review.get("reviewedBy"))
            or not normalize_text(review.get("evidenceUrl"))
            or len(normalize_text(review.get("note"))) < 40):
        return {"ok": True, "saved": False, "reason": "identity_gate_changed_or_invalid"}
    checked_ids = set(payload.get("checkedSourceFileIds") or [])
    receipts = payload.get("receipts") or []
    if not {root, source_file_id}.issubset(checked_ids) or len(receipts) != len(checked_ids):
        return {"ok": True, "saved": False, "reason": "identity_receipts_incomplete"}
    seen = set()
    for receipt in receipts:
        source = normalize_text(receipt.get("sourceRecordId"))
        checked_at = receipt.get("checkedAtMs")
        if (source not in {f"weaver:video:{file_id}" for file_id in checked_ids}
                or source in seen or receipt.get("ok") is not True
                or receipt.get("received") is not False or receipt.get("ambiguousVideoMatch")
                or receipt.get("canonicalVideoId") or (receipt.get("ledger") or {}).get("count") != 0
                or not isinstance(checked_at, (int, float))
                or not 0 <= time.time() * 1000 - checked_at <= 30000):
            return {"ok": True, "saved": False, "reason": "identity_receiver_changed_or_stale"}
        seen.add(source)
    now = utc_now_iso()
    audit = {"status": "verified", "sourceFileId": source_file_id, "sourceReviewFileId": root,
             "reviewedBy": normalize_text(review["reviewedBy"]), "reviewedAt": now,
             "evidenceUrl": review["evidenceUrl"], "note": review["note"],
             "checkedSourceFileIds": sorted(checked_ids)}
    if legacy_raw_block:
        audit["previousHandoff"] = prior_handoff
        audit["recoveryMode"] = "legacy_raw_source_rejection_no_receiver_attempt"
    record = {**existing, "sourceReviewFileId": root, "videoRecordId": f"weaver:video:{root}",
              "identityReview": audit, "updatedAt": now,
              "history": (list(existing.get("history") or []) + [{"event": "canonical_identity_review", **audit}])[-20:]}
    if legacy_raw_block:
        record.update({"handoffStatus": "ready", "poetryPleaseHandoff": {}})
    saved = connection.write_raw_document_if_unchanged(FIRESTORE_VIDEO_CURATION_GATES_COLLECTION, gate_id, record, update_time)
    return {"ok": True, "saved": bool(saved), "reason": "" if saved else "concurrent_identity_change", "record": saved}


FIRESTORE_VIDEO_PIPELINE_COLLECTION = "videoPipelineStates"
FIRESTORE_VIDEO_PIPELINE_CONTROL = "videoPipelineControl"


def write_video_pipeline_record(connection, collection, key, record, version):
    if not version:
        return connection.create_raw_document_if_absent(collection, key, record)
    return connection.write_raw_document_if_unchanged(collection, key, record, version)


def reconcile_video_pipeline_gate(connection, payload):
    expected = payload.get("expectedGate") or {}
    receipt = payload.get("receipt") or {}
    event = normalize_text(expected.get("prioritySetId"))
    source = normalize_text(expected.get("sourceFileId"))
    key = hashlib.sha256(f"{event}|{source}".encode()).hexdigest()[:32]
    old, version = connection.get_raw_document_versioned(FIRESTORE_VIDEO_CURATION_GATES_COLLECTION, key)
    prior = (old or {}).get("poetryPleaseHandoff") or {}
    media = receipt.get("media") or {}
    context = receipt.get("review") or {}
    def drive_id(value):
        match = re.search(r"(?:/d/|[?&]id=)([A-Za-z0-9_-]+)", str(value or ""))
        return match.group(1) if match else ""
    if (not old or old != expected or old.get("decision") != "ready_for_poetry_please"
            or prior.get("status") not in {"sending", "failed", "needs_reconciliation"}
            or receipt.get("ok") is not True or receipt.get("received") is not True
            or receipt.get("ambiguousVideoMatch") or not normalize_text(receipt.get("canonicalVideoId"))
            or receipt.get("sourceRecordId") != old.get("videoRecordId")
            or prior.get("sourceRecordId", old.get("videoRecordId")) != old.get("videoRecordId")
            or (prior.get("canonicalVideoId") and prior["canonicalVideoId"] != receipt["canonicalVideoId"])
            or (receipt.get("event") or {}).get("sourceEvent") != old.get("sourceEvent")
            or media.get("reviewOnly") is not True
            or not drive_id(old.get("publishableAssetUrl"))
            or drive_id(media.get("driveLink")) != drive_id(old.get("publishableAssetUrl"))
            or not isinstance(context.get("reviewCount"), int)
            or context["reviewCount"] < int(old.get("reviewCount") or 0)
            or not isinstance(context.get("selectedExcerptIdCount"), int)
            or context["selectedExcerptIdCount"] < len(old.get("selectedExcerptRecordIds") or [])):
        return {"ok": True, "saved": False, "reason": "receiver_or_gate_changed"}
    now = utc_now_iso()
    handoff = {**prior, "previousHandoff": prior, "status": "sent_to_poetry_please", "ok": True,
               "sourceRecordId": receipt["sourceRecordId"], "canonicalVideoId": receipt["canonicalVideoId"],
               "canonicalVideoUrl": "https://poetryplease.org/m?item=" + receipt["canonicalVideoId"],
               "storedReviewCount": context["reviewCount"], "storedSelectedExcerptIdCount": context["selectedExcerptIdCount"],
               "receiptCheckedAt": now, "reconciledBy": "weaver:video-pipeline"}
    record = {**old, "poetryPleaseHandoff": handoff, "handoffStatus": "sent_to_poetry_please", "updatedAt": now,
              "history": (list(old.get("history") or []) + [{"event": "video_pipeline_receiver_reconciliation", "at": now,
                            "previousStatus": prior.get("status"), "canonicalVideoId": receipt["canonicalVideoId"]}])[-20:]}
    saved = connection.write_raw_document_if_unchanged(FIRESTORE_VIDEO_CURATION_GATES_COLLECTION, key, record, version)
    return {"ok": True, "saved": bool(saved), "record": saved}


def hosted_media_verification_key(record):
    fields = [normalize_text(record.get(k)) for k in
              ("sourceRecordId", "canonicalVideoId", "bucket", "objectName", "generation")]
    if (not fields[0].startswith("weaver:video:") or not fields[1]
            or fields[2] != "poetry-please.firebasestorage.app"
            or not fields[3].startswith("content-library/videos/" + fields[1].lower() + "/")
            or "/../" in fields[3] or not re.fullmatch(r"[0-9]+", fields[4])):
        raise ValueError("Exact existing hosted video identity required")
    return hashlib.sha256(json.dumps(fields, separators=(",", ":")).encode()).hexdigest()[:32]


def get_video_hosted_media_verification(connection, payload):
    key = hosted_media_verification_key(payload)
    record, _ = connection.get_raw_document_versioned(FIRESTORE_HOSTED_MEDIA_VERIFICATIONS, key)
    if record and any(record.get(k) != payload.get(k) for k in
                      ("sourceRecordId", "canonicalVideoId", "bucket", "objectName", "generation")):
        raise ValueError("Hosted media verification identity conflict")
    return {"ok": True, "record": record}


def save_video_hosted_media_verification(connection, payload):
    record = payload.get("record") or {}
    key = hosted_media_verification_key(record)
    byte_count = record.get("byteCount")
    if (record.get("schemaVersion") != "1" or record.get("validation") != "full_bytes_md5"
            or not isinstance(byte_count, int) or isinstance(byte_count, bool)
            or not 0 < byte_count <= 600 * 1024 * 1024
            or not re.fullmatch(r"[a-f0-9]{64}", record.get("sha256", ""))
            or not re.fullmatch(r"[A-Za-z0-9+/]{22}==", record.get("md5Hash", ""))
            or not re.fullmatch(r"\d{4}-\d\d-\d\dT.+Z", record.get("verifiedAt", ""))):
        raise ValueError("Full hosted-media byte verification evidence required")
    # This ledger stores evidence, never approval, send or readiness flags/tokens.
    allowed = {"schemaVersion", "sourceRecordId", "canonicalVideoId", "bucket", "objectName",
               "generation", "byteCount", "md5Hash", "sha256", "validation", "verifiedAt"}
    if set(record) != allowed:
        raise ValueError("Unexpected hosted-media verification fields")
    old, version = connection.get_raw_document_versioned(FIRESTORE_HOSTED_MEDIA_VERIFICATIONS, key)
    if old:
        if any(old.get(k) != record.get(k) for k in allowed - {"verifiedAt"}):
            raise ValueError("Immutable hosted-media byte receipt conflict")
        return {"ok": True, "saved": False, "record": old}
    saved = connection.create_raw_document_if_absent(FIRESTORE_HOSTED_MEDIA_VERIFICATIONS, key, record)
    return {"ok": bool(saved), "saved": bool(saved), "record": saved}


def claim_video_pipeline(connection, payload):
    now = time.time()
    prior, version = connection.get_raw_document_versioned(FIRESTORE_VIDEO_PIPELINE_CONTROL, "runner")
    if float((prior or {}).get("leaseExpiresAt") or 0) > now:
        return {"ok": True, "claimed": False, "reason": "runner_active"}
    token = uuid.uuid4().hex
    record = {**(prior or {}), "token": token, "leaseExpiresAt": now + 330,
              "startedAt": utc_now_iso(), "trigger": normalize_text(payload.get("trigger"))}
    saved = write_video_pipeline_record(connection, FIRESTORE_VIDEO_PIPELINE_CONTROL, "runner", record, version)
    return {"ok": True, "claimed": bool(saved), "token": token if saved else ""}


def enqueue_video_pipeline(connection, payload):
    event = normalize_text(payload.get("prioritySetId"))
    source = normalize_text(payload.get("sourceFileId"))
    if not event or not source:
        raise ValueError("An exact pipeline source is required")
    key = hashlib.sha256(f"{event}|{source}".encode()).hexdigest()[:32]
    old, version = connection.get_raw_document_versioned(FIRESTORE_VIDEO_PIPELINE_COLLECTION, key)
    record = {**(old or {}), "pipelineId": key, "prioritySetId": event, "sourceFileId": source,
              "requestedAt": utc_now_iso(), "requestTrigger": normalize_text(payload.get("trigger")),
              "calendarReady": False}
    saved = write_video_pipeline_record(connection, FIRESTORE_VIDEO_PIPELINE_COLLECTION, key, record, version)
    return {"ok": bool(saved), "queued": bool(saved)}


def get_video_pipeline(connection, payload):
    records = connection.list_raw_documents(FIRESTORE_VIDEO_PIPELINE_COLLECTION)
    event = normalize_text(payload.get("prioritySetId"))
    control, _ = connection.get_raw_document_versioned(FIRESTORE_VIDEO_PIPELINE_CONTROL, "runner")
    snapshot = (control or {}).get("activeSnapshot")
    if snapshot and not payload.get("includeArchived"):
        active = set(snapshot["pipelineIds"])
        # Events arriving during/after the completed scan remain visible until
        # the next scan resolves them. Historical states are retained in storage.
        records = [r for r in records if r.get("pipelineId") in active
                   or r.get("requestedAt", "") >= snapshot["startedAt"]]
    return {"ok": True, "records": [r for r in records if not event or r.get("prioritySetId") == event]}


def save_video_pipeline(connection, payload):
    lease, version = connection.get_raw_document_versioned(FIRESTORE_VIDEO_PIPELINE_CONTROL, "runner")
    if (not lease or not normalize_text(payload.get("token"))
            or lease.get("token") != payload.get("token")
            or float(lease.get("leaseExpiresAt") or 0) <= time.time()):
        return {"ok": False, "error": "pipeline_lease_changed"}
    records = payload.get("states") or []
    if not isinstance(records, list) or len(records) > 500:
        raise ValueError("Invalid pipeline state batch")
    summary = payload.get("summary") or {}
    complete_scan = payload.get("completeScan") is True
    if complete_scan and (summary.get("error") or summary.get("count") != len(records)):
        raise ValueError("Completed pipeline scan count does not match its states")
    keys = set()
    for state in records:
        key = hashlib.sha256(f"{state.get('prioritySetId')}|{state.get('sourceFileId')}".encode()).hexdigest()[:32]
        if key != state.get("pipelineId") or key in keys:
            raise ValueError("Pipeline state identity is missing or duplicated")
        keys.add(key)
    for state in records:
        key = state["pipelineId"]
        prior, state_version = connection.get_raw_document_versioned(FIRESTORE_VIDEO_PIPELINE_COLLECTION, key)
        record = {**(prior or {}), **state}
        # Do not consume a review/edit event that arrived after this scan began.
        if (prior or {}).get("requestedAt", "") > lease.get("startedAt", ""):
            record["calendarReady"] = False
        saved = write_video_pipeline_record(connection, FIRESTORE_VIDEO_PIPELINE_COLLECTION, key, record, state_version)
        if not saved:
            raise ValueError("Pipeline state changed during save; next scan will reconcile")
    record = {**lease, "leaseExpiresAt": 0, "finishedAt": utc_now_iso(),
              "lastRun": summary}
    if complete_scan:
        record["activeSnapshot"] = {"pipelineIds": sorted(keys), "startedAt": lease["startedAt"],
                                    "completedAt": record["finishedAt"], "token": lease["token"]}
    saved = write_video_pipeline_record(connection, FIRESTORE_VIDEO_PIPELINE_CONTROL, "runner", record, version)
    return {"ok": bool(saved), "savedCount": len(records), "finished": bool(saved)}


VIDEO_MEDIA_RESOLUTIONS = "videoMediaResolutions"


def video_resolution_key(event, source):
    return hashlib.sha256(f"{event}|{source}".encode()).hexdigest()[:32]


def get_video_media_resolutions(connection, payload):
    event = normalize_text(payload.get("prioritySetId"))
    source = normalize_text(payload.get("sourceFileId"))
    if source:
        if not event:
            raise ValueError("prioritySetId is required")
        record = connection.get_raw_document(VIDEO_MEDIA_RESOLUTIONS, video_resolution_key(event, source))
        records = [record] if record else []
    else:
        records = connection.list_raw_documents(VIDEO_MEDIA_RESOLUTIONS)
        if event:
            records = [r for r in records if r.get("prioritySetId") == event]
    return {"ok": True, "records": records}


def save_video_media_resolution(connection, payload):
    record = dict(payload.get("record") or {})
    event, source = normalize_text(record.get("prioritySetId")), normalize_text(record.get("sourceFileId"))
    if not event or record.get("type") not in {"recording", "event_scope"}:
        raise ValueError("Exact event and resolution type are required")
    if record["type"] == "recording" and not source:
        raise ValueError("Exact reviewed source file is required")
    key = video_resolution_key(event, source if record["type"] == "recording" else "@scope")
    old, version = connection.get_raw_document_versioned(VIDEO_MEDIA_RESOLUTIONS, key)
    if int((old or {}).get("revision") or 0) != payload.get("expectedRevision", 0):
        return {"ok": False, "conflict": True, "reason": "resolution_changed"}
    now = utc_now_iso()
    record.update({"resolutionId": key, "revision": int((old or {}).get("revision") or 0) + 1,
                   "createdAt": (old or {}).get("createdAt") or now, "updatedAt": now})
    event_note = {"at": now, "actor": normalize_text(payload.get("actor")), "action": normalize_text(payload.get("event")),
                  "status": record.get("status"), "primaryFileId": record.get("primaryFileId")}
    record["history"] = (list((old or {}).get("history") or []) + [event_note])[-40:]
    saved = (connection.write_raw_document_if_unchanged(VIDEO_MEDIA_RESOLUTIONS, key, record, version)
             if old else connection.create_raw_document_if_absent(VIDEO_MEDIA_RESOLUTIONS, key, record))
    return {"ok": bool(saved), "saved": bool(saved), "conflict": not bool(saved), "record": saved}


def prepare_resolved_video_gate(connection, payload):
    candidate = dict(payload.get("candidate") or {})
    event, source = normalize_text(candidate.get("prioritySetId")), normalize_text(candidate.get("sourceFileId"))
    if not event or not source:
        raise ValueError("Exact reviewed source required")
    key = video_resolution_key(event, source)
    resolution = connection.get_raw_document(VIDEO_MEDIA_RESOLUTIONS, key) or {}
    primary = next((a for a in resolution.get("assets", []) if a.get("fileId") == resolution.get("primaryFileId")), {})
    if resolution.get("status") != "resolved" or (resolution.get("pairing") or {}).get("status") != "verified" or primary.get("mediaType") != "FV":
        return {"ok": False, "reason": "media_not_resolved"}
    old, version = connection.get_raw_document_versioned(FIRESTORE_VIDEO_CURATION_GATES_COLLECTION, key)
    if old != payload.get("expectedGate"):
        return {"ok": False, "reason": "gate_changed"}
    if (old or {}).get("decision") in {"hold", "reject"} or ((old or {}).get("poetryPleaseHandoff") or {}).get("status"):
        return {"ok": False, "reason": "explicit_hold_or_attempt"}
    old_restriction = (old or {}).get("releaseStatus") or ("restricted" if (old or {}).get("publicationRestricted") else "")
    if old_restriction and old_restriction not in {"inventory_curation_only", "usage_approval_document_unlinked"}:
        return {"ok": False, "reason": "explicit_publication_restriction"}
    if candidate.get("publicationRestricted") or candidate.get("releaseStatus") or float(candidate.get("baseScore") or 0) < 8.5 or int(candidate.get("reviewCount") or 0) < 5 or not candidate.get("excerptRecordIds"):
        return {"ok": False, "reason": "standing_policy_not_satisfied"}
    released_file = re.match(r"^https://drive\.google\.com/file/d/([A-Za-z0-9_-]+)(?:/|$)", normalize_text((old or {}).get("publishableAssetUrl")))
    if not old_restriction and (old or {}).get("decision") == "ready_for_poetry_please" and released_file and released_file.group(1) == primary.get("fileId") and (candidate.get("sourceMediaType") != "FV" or (old or {}).get("sourceReviewFileId")):
        return {"ok": True, "saved": False, "record": old}
    now = utc_now_iso()
    root = normalize_text((old or {}).get("sourceReviewFileId")) or normalize_text(resolution.get("reviewedSourceFileId")) or source
    record = {**candidate, **(old or {}), "gateId": key, "candidateId": f"weaver:video:{event}:{source}",
              "videoRecordId": f"weaver:video:{root}", "sourceReviewFileId": root,
              "decision": "ready_for_poetry_please", "status": "ready_for_poetry_please", "handoffStatus": "ready",
              "publicationRestricted": False, "releaseStatus": "",
              "baseScore": candidate.get("baseScore"), "candidateScore": candidate.get("baseScore"), "excerptBonus": 0, "reviewCount": candidate.get("reviewCount"),
              "publishableAssetUrl": primary["url"], "selectedExcerptRecordIds": (old or {}).get("selectedExcerptRecordIds") or candidate["excerptRecordIds"],
              "decidedBy": ((old or {}).get("decidedBy") if (old or {}).get("decision") == "ready_for_poetry_please" else None) or "weaver:auto",
              "decidedAt": ((old or {}).get("decidedAt") if (old or {}).get("decision") == "ready_for_poetry_please" else None) or now, "updatedAt": now,
              "releaseApproval": ((old or {}).get("releaseApproval") if (old or {}).get("decision") == "ready_for_poetry_please" else None)
                  or {"kind": "standing_policy", "minScore": 8.5, "minReviewers": 5, "mediaResolutionRevision": resolution["revision"], "at": now},
              "history": (list((old or {}).get("history") or []) + [{"event": "standing_policy_ready_after_media_resolution", "at": now, "previousDecision": (old or {}).get("decision"), "previousReleaseStatus": old_restriction}])[-40:]}
    for field in ["gate", "mediaResolution", "knownAssets", "ratings", "reviewEvidence"]:
        record.pop(field, None)
    saved = (connection.write_raw_document_if_unchanged(FIRESTORE_VIDEO_CURATION_GATES_COLLECTION, key, record, version)
             if old else connection.create_raw_document_if_absent(FIRESTORE_VIDEO_CURATION_GATES_COLLECTION, key, record))
    return {"ok": bool(saved), "saved": bool(saved), "record": saved, "reason": "" if saved else "gate_changed"}


def get_video_media_classification(connection, payload):
    folder_id = normalize_text(payload.get("sourceFolderId"))
    if not re.fullmatch(r"[A-Za-z0-9_-]{15,}", folder_id):
        raise ValueError("Exact Drive sourceFolderId is required")
    record = connection.get_raw_document("videoMediaClassifications", folder_id)
    return {"ok": True, "records": [record] if record else []}


def fetch_video_curation_gates(connection, payload: dict[str, Any]) -> dict[str, Any]:
    priority_set_id = normalize_text(payload.get("prioritySetId"))
    source_file_id = normalize_text(payload.get("sourceFileId"))
    if priority_set_id or source_file_id:
        if not priority_set_id or not source_file_id:
            raise ValueError("prioritySetId and sourceFileId are required")
        gate_id = hashlib.sha256(f"{priority_set_id}|{source_file_id}".encode("utf-8")).hexdigest()[:32]
        record = connection.get_raw_document(FIRESTORE_VIDEO_CURATION_GATES_COLLECTION, gate_id)
        records = [record] if record else []
    else:
        records = connection.list_raw_documents(FIRESTORE_VIDEO_CURATION_GATES_COLLECTION)
    return {"ok": True, "records": records, "count": len(records)}


def claim_video_curation_handoff(connection, payload: dict[str, Any]) -> dict[str, Any]:
    priority_set_id = normalize_text(payload.get("prioritySetId"))
    source_file_id = normalize_text(payload.get("sourceFileId"))
    if not priority_set_id or not source_file_id:
        raise ValueError("prioritySetId and sourceFileId are required")
    gate_id = hashlib.sha256(f"{priority_set_id}|{source_file_id}".encode("utf-8")).hexdigest()[:32]
    existing, update_time = connection.get_raw_document_versioned(FIRESTORE_VIDEO_CURATION_GATES_COLLECTION, gate_id)
    if not existing or existing.get("decision") != "ready_for_poetry_please":
        return {"ok": True, "claimed": False, "reason": "gate_not_ready"}
    prior_handoff = existing.get("poetryPleaseHandoff") or {}
    retry = payload.get("retryFailedProof")
    if retry is not None:
        if (not isinstance(retry, dict)
                or prior_handoff.get("status") != "failed"
                or prior_handoff.get("ok") is True
                or normalize_text(prior_handoff.get("canonicalVideoId"))
                or retry.get("expectedHandoff") != prior_handoff
                or not normalize_text(retry.get("importLedgerId"))
                or not normalize_text(retry.get("sourceRecordId"))
                or retry.get("sourceRecordId") != prior_handoff.get("sourceRecordId")
                or retry.get("sourceRecordId") != existing.get("videoRecordId")
                or not isinstance(retry.get("receiptCheckedAtMs"), (int, float))
                or not 0 <= time.time() * 1000 - retry["receiptCheckedAtMs"] <= 30000):
            return {"ok": True, "claimed": False, "reason": "retry_receipt_or_attempt_changed", "record": existing}
    elif normalize_text(prior_handoff.get("status")):
        return {"ok": True, "claimed": False, "reason": "handoff_already_started", "record": existing}
    now = utc_now_iso()
    attempt_id = uuid.uuid4().hex
    record = {
        **existing,
        "poetryPleaseHandoff": {"status": "sending", "attemptId": attempt_id, "updatedAt": now,
            **({"previousHandoff": prior_handoff, "retryOfLedgerId": retry["importLedgerId"]} if retry else {})},
        "handoffStatus": "sending",
        "updatedAt": now,
        "history": (list(existing.get("history") or []) + [{"event": "poetry_please_handoff", "status": "sending", "attemptId": attempt_id, "at": now}])[-20:],
    }
    saved = connection.write_raw_document_if_unchanged(FIRESTORE_VIDEO_CURATION_GATES_COLLECTION, gate_id, record, update_time)
    return {"ok": True, "claimed": bool(saved), "reason": "" if saved else "concurrent_claim", "record": saved}


def release_video_curation_handoff_claim(connection, payload: dict[str, Any]) -> dict[str, Any]:
    priority_set_id = normalize_text(payload.get("prioritySetId"))
    source_file_id = normalize_text(payload.get("sourceFileId"))
    attempt_id = normalize_text(payload.get("attemptId"))
    if not priority_set_id or not source_file_id or not attempt_id:
        raise ValueError("A claimed video handoff is required")
    gate_id = hashlib.sha256(f"{priority_set_id}|{source_file_id}".encode("utf-8")).hexdigest()[:32]
    existing, update_time = connection.get_raw_document_versioned(FIRESTORE_VIDEO_CURATION_GATES_COLLECTION, gate_id)
    handoff = (existing or {}).get("poetryPleaseHandoff") or {}
    if normalize_text(handoff.get("status")) != "sending" or normalize_text(handoff.get("attemptId")) != attempt_id:
        return {"ok": True, "released": False, "reason": "handoff_attempt_changed", "record": existing}
    now = utc_now_iso()
    record = {
        **existing,
        "poetryPleaseHandoff": handoff.get("previousHandoff") or {},
        "handoffStatus": (handoff.get("previousHandoff") or {}).get("status") or "ready",
        "updatedAt": now,
        "history": (list(existing.get("history") or []) + [{"event": "poetry_please_handoff", "status": "claim_released_before_send", "attemptId": attempt_id, "at": now}])[-20:],
    }
    saved = connection.write_raw_document_if_unchanged(FIRESTORE_VIDEO_CURATION_GATES_COLLECTION, gate_id, record, update_time)
    return {"ok": True, "released": bool(saved), "reason": "" if saved else "concurrent_update", "record": saved}


def finish_video_curation_handoff(connection, payload: dict[str, Any]) -> dict[str, Any]:
    priority_set_id = normalize_text(payload.get("prioritySetId"))
    source_file_id = normalize_text(payload.get("sourceFileId"))
    attempt_id = normalize_text(payload.get("attemptId"))
    update = payload.get("poetryPleaseHandoff")
    if not priority_set_id or not source_file_id or not attempt_id or not isinstance(update, dict):
        raise ValueError("A claimed video handoff and result are required")
    status = normalize_text(update.get("status"))
    if status not in {"sent_to_poetry_please", "blocked", "failed", "needs_reconciliation"}:
        raise ValueError("Unsupported video handoff result")
    if status == "sent_to_poetry_please" and not all(normalize_text(update.get(key)) for key in ("canonicalVideoId", "canonicalVideoUrl", "sourceRecordId")):
        raise ValueError("A sent handoff requires the canonical ID, URL, and source record ID")
    gate_id = hashlib.sha256(f"{priority_set_id}|{source_file_id}".encode("utf-8")).hexdigest()[:32]
    existing, update_time = connection.get_raw_document_versioned(FIRESTORE_VIDEO_CURATION_GATES_COLLECTION, gate_id)
    handoff = (existing or {}).get("poetryPleaseHandoff") or {}
    if normalize_text(handoff.get("status")) != "sending" or normalize_text(handoff.get("attemptId")) != attempt_id:
        return {"ok": True, "saved": False, "reason": "handoff_attempt_changed", "record": existing}
    now = utc_now_iso()
    record = {
        **existing,
        "poetryPleaseHandoff": {**handoff, **update, "attemptId": attempt_id, "updatedAt": now},
        "handoffStatus": status,
        "updatedAt": now,
        "history": (list(existing.get("history") or []) + [{"event": "poetry_please_handoff", "status": status, "attemptId": attempt_id, "at": now}])[-20:],
    }
    saved = connection.write_raw_document_if_unchanged(FIRESTORE_VIDEO_CURATION_GATES_COLLECTION, gate_id, record, update_time)
    return {"ok": True, "saved": bool(saved), "reason": "" if saved else "concurrent_update", "record": saved}


def refresh_video_curation_receipt(connection, payload: dict[str, Any]) -> dict[str, Any]:
    priority_set_id = normalize_text(payload.get("prioritySetId"))
    source_file_id = normalize_text(payload.get("sourceFileId"))
    receipt = payload.get("receipt")
    if not priority_set_id or not source_file_id or not isinstance(receipt, dict):
        raise ValueError("A video gate and verified receiver receipt are required")
    gate_id = hashlib.sha256(f"{priority_set_id}|{source_file_id}".encode("utf-8")).hexdigest()[:32]
    existing, version = connection.get_raw_document_versioned(FIRESTORE_VIDEO_CURATION_GATES_COLLECTION, gate_id)
    handoff = (existing or {}).get("poetryPleaseHandoff") or {}
    if (handoff.get("status") != "sent_to_poetry_please"
            or normalize_text(handoff.get("attemptId")) != normalize_text(payload.get("attemptId"))
            or not normalize_text(receipt.get("canonicalVideoId"))
            or receipt.get("canonicalVideoId") != handoff.get("canonicalVideoId")
            or receipt.get("sourceRecordId") != handoff.get("sourceRecordId")):
        return {"ok": True, "saved": False, "reason": "handoff_attempt_changed", "record": existing}
    fields = {"durableCopyStatus", "durableCopyError", "durableByteCount", "durableChecksum",
              "storageMode", "mediaStatus", "reviewOnly", "storedReviewCount",
              "storedSelectedExcerptIdCount", "finalAssetUrl", "receivedFootageConnections",
              "receivedFootageConnectionCount", "storedFootageConnectionCount"}
    now = utc_now_iso()
    record = {**existing,
              "poetryPleaseHandoff": {**handoff, **{k: v for k, v in receipt.items() if k in fields},
                                     "receiptCheckedAt": now},
              "updatedAt": now,
              "history": (list(existing.get("history") or []) + [{
                  "event": "poetry_please_receipt", "status": normalize_text(receipt.get("durableCopyStatus")),
                  "actor": normalize_text(payload.get("checkedBy")), "at": now}])[-20:]}
    saved = connection.write_raw_document_if_unchanged(FIRESTORE_VIDEO_CURATION_GATES_COLLECTION, gate_id, record, version)
    return {"ok": True, "saved": bool(saved), "reason": "" if saved else "concurrent_update", "record": saved}


def fetch_graphics_state(connection, payload: dict[str, Any]) -> dict[str, Any]:
    completion_ids = [
        normalize_text(value)
        for value in (payload.get("completionIds") or [])
        if normalize_text(value)
    ]
    return {
        "ok": True,
        "qc_reviews": get_latest_graphics_qc_reviews(connection, completion_ids),
        "handoffs": get_latest_poetry_please_handoffs(connection, completion_ids),
    }


def upsert_handoff_requests(connection, payload: dict[str, Any]) -> dict[str, Any]:
    requests = payload.get("requests") or []
    if payload.get("request"):
        requests = [payload["request"]]
    if payload.get("createManualReworkOnly"):
        if not is_firestore_ledger(connection):
            raise ValueError("Manual rework creation requires the authoritative Firestore ledger")
        # Validate the entire batch before creating anything. A repeat must never
        # reset a claimed, completed or rejected revision back to requested.
        for request in requests:
            completion_id = normalize_text(request.get("sourceCompletionId"))
            if (not completion_id or request.get("sourceSystem") != "weaver_manual_rework"
                    or request.get("graphicsRequestId") != f"manual-rework:{completion_id}"
                    or request.get("contentType") not in {"QI", "FPI"}
                    or not normalize_text(request.get("requestedChanges"))
                    or not request.get("originalGraphicsRequestId")
                    or not request.get("sourcePayload")):
                raise ValueError("Invalid manual graphics revision request")
        records, created_count = [], 0
        for request in requests:
            record = normalize_handoff_record({**request, "createdAt": utc_now_iso(), "updatedAt": utc_now_iso()})
            created = connection.create_raw_document_if_absent(FIRESTORE_COLLECTION, record["graphicsRequestId"], record)
            saved = created or get_graphics_handoff(connection, record["graphicsRequestId"])
            if not saved:
                raise RuntimeError("Manual revision acknowledgment missing; inspect existing request before retrying")
            records.append(saved)
            created_count += int(created is not None)
        return {"ok": True, "records": records, "count": len(records), "createdCount": created_count}
    records = [upsert_graphics_handoff_request(connection, request) for request in requests]
    return {"ok": True, "records": records, "count": len(records)}


def fetch_handoff_queue(connection, payload: dict[str, Any]) -> dict[str, Any]:
    limit = max(1, min(int(payload.get("limit") or 100), 500))
    cursor = max(0, int(payload.get("cursor") or 0))
    records = get_graphics_handoff_queue(
        connection,
        limit + 1,
        normalize_text(payload.get("filter") or "all"),
        cursor,
        normalize_text(payload.get("contentType")),
    )
    has_more = len(records) > limit
    return {
        "ok": True,
        "contentType": normalize_text(payload.get("contentType")).upper(),
        "records": records[:limit],
        "nextCursor": str(cursor + limit) if has_more else "",
    }


def claim_handoff_request(connection, payload: dict[str, Any]) -> dict[str, Any]:
    graphics_request_id = normalize_text(payload.get("graphicsRequestId"))
    if not graphics_request_id:
        return {"ok": False, "error": "graphicsRequestId is required"}
    return {
        "ok": True,
        "record": claim_graphics_handoff(connection, graphics_request_id, normalize_text(payload.get("claimedBy"))),
    }


def patch_handoff_request(connection, payload: dict[str, Any]) -> dict[str, Any]:
    graphics_request_id = normalize_text(payload.get("graphicsRequestId"))
    if not graphics_request_id:
        return {"ok": False, "error": "graphicsRequestId is required"}
    update = payload.get("update") or {}
    return {
        "ok": True,
        "record": update_graphics_handoff(connection, graphics_request_id, update),
    }


def fetch_handoff_request(connection, payload: dict[str, Any]) -> dict[str, Any]:
    graphics_request_id = normalize_text(payload.get("graphicsRequestId"))
    if not graphics_request_id:
        return {"ok": False, "error": "graphicsRequestId is required"}
    record = get_graphics_handoff(connection, graphics_request_id)
    return {"ok": bool(record), "record": record, "error": "" if record else "not_found"}


def fetch_handoff_requests(connection, payload: dict[str, Any]) -> dict[str, Any]:
    if payload.get("manualReworkHistory"):
        if is_firestore_ledger(connection):
            records = connection.query_raw_documents(FIRESTORE_COLLECTION, "sourceSystem", "weaver_manual_rework")
        else:
            raise ValueError("Manual revision history requires the authoritative Firestore ledger")
        return {"ok": True, "records": records, "count": len(records)}
    request_ids = [
        normalize_text(value)
        for value in (payload.get("graphicsRequestIds") or payload.get("requestIds") or [])
        if normalize_text(value)
    ]
    records = get_graphics_handoffs(connection, request_ids)
    return {"ok": True, "records": records, "count": len(records)}


def repair_document_id(repair_request_id: str) -> str:
    return hashlib.sha256(repair_request_id.encode("utf-8")).hexdigest()


def repair_source_value(request: dict[str, Any], *keys: str) -> Any:
    original = request.get("originalContent") if isinstance(request.get("originalContent"), dict) else {}
    for key in keys:
        value = request.get(key)
        if value not in (None, "", [], {}):
            return value
        value = original.get(key)
        if value not in (None, "", [], {}):
            return value
    return ""


def contest_repair_context(request: dict[str, Any]) -> dict[str, str]:
    original = request.get("originalContent")
    if not isinstance(original, dict):
        return {}
    submission_id = normalize_text(original.get("sourceSubmissionId"))
    program_id = normalize_text(original.get("sourceProgramId"))
    source_record_id = normalize_text(original.get("sourceRecordId"))
    source_event = normalize_text(original.get("sourceEvent"))
    if not all((submission_id, program_id, source_event)):
        return {}
    if source_record_id != f"poetryplease:contest:{program_id}:{submission_id}":
        return {}
    if normalize_text(request.get("imageId")) != f"PP-CONTEST-QI-{submission_id}":
        return {}
    if normalize_text(request.get("contentType")).upper() != "QI":
        return {}
    return {
        "sourceSubmissionId": submission_id,
        "sourceProgramId": program_id,
        "sourceRecordId": source_record_id,
        "sourceEvent": source_event,
        "sourceEventLabel": normalize_text(original.get("sourceEventLabel")) or source_event,
    }


def repair_source_text(request: dict[str, Any]) -> str:
    text = normalize_text(repair_source_value(
        request, "quoteText", "sourceText", "text", "excerpt", "fullText", "ocrText",
    ))
    if text:
        return text
    original = request.get("originalContent") if isinstance(request.get("originalContent"), dict) else {}
    misc = normalize_text(original.get("misc"))
    match = re.search(r'(?:^|\s\|\s)sourceExcerpt="(.+)"\s*$', misc, re.DOTALL)
    if match:
        return normalize_text(match.group(1))
    if not contest_repair_context(request):
        return ""
    match = re.search(r"(?:^|\s\|\s)sourceExcerpt=([\s\S]*?)(?=\s\|\s[A-Za-z][A-Za-z0-9]*=|$)", misc)
    return normalize_text(match.group(1)) if match else ""


def append_repair_history(
    history: Any,
    status: str,
    event: str,
    note: str = "",
    at: str = "",
) -> list[dict[str, Any]]:
    entries = [entry for entry in (history or []) if isinstance(entry, dict)]
    next_entry = {
        "at": at or utc_now_iso(),
        "status": status,
        "event": event,
        "note": note,
    }
    if entries and all(entries[-1].get(key) == next_entry.get(key) for key in ("status", "event", "note")):
        return entries[-99:]
    entries.append(next_entry)
    return entries[-100:]


def original_repair_editable_project(connection, request: dict[str, Any], source_text: str) -> dict[str, Any]:
    original_content = request.get("originalContent") if isinstance(request.get("originalContent"), dict) else {}
    misc = normalize_text(original_content.get("misc"))
    request_match = re.search(r"(?:^|\s\|\s)weaverSourceRequestId=([^\s|]+)", misc)
    completion_match = re.search(r"(?:^|\s\|\s)weaverSourceCompletionId=([^\s|]+)", misc)
    original_id = normalize_text(request.get("sourceRequestId") or original_content.get("sourceRequestId")) or (request_match.group(1) if request_match else "")
    completion_id = normalize_text(request.get("sourceCompletionId") or original_content.get("sourceCompletionId")) or (completion_match.group(1) if completion_match else "")
    if not original_id or not completion_id:
        return {}
    original = get_graphics_handoff(connection, original_id)
    if not original or normalize_text(original.get("sourceCompletionId")) != completion_id:
        return {}
    normalize_poem = lambda value: re.sub(r"\s+", " ", normalize_text(value)).casefold()
    if (
        normalize_text(original.get("contentType")).upper() != normalize_text(request.get("contentType")).upper()
        or normalize_text(original.get("author")).casefold() != normalize_text(request.get("author")).casefold()
        or (source_text and normalize_poem(original.get("quoteText") or original.get("text")) != normalize_poem(source_text))
        or normalize_text(original.get("editableProjectValidationStatus")) != "verified"
    ):
        return {}
    fields = ("pigProjectId", "editableProjectFileId", "editableProjectUrl")
    if not all(normalize_text(original.get(field)) for field in fields):
        return {}
    return {
        "originalGraphicsRequestId": original_id,
        "revisionOf": completion_id,
        **{field: original[field] for field in fields},
        "editableProjectKind": normalize_text(original.get("editableProjectKind")),
        "editableProjectSchemaVersion": original.get("editableProjectSchemaVersion") or "",
    }


def build_repair_handoff_request(
    request: dict[str, Any],
    repair_request_id: str,
    pig_job_id: str,
    editable_project: dict[str, Any] | None = None,
) -> dict[str, Any]:
    content_type = normalize_text(request.get("contentType")).upper()
    original_content = request.get("originalContent") if isinstance(request.get("originalContent"), dict) else {}
    contest_context = contest_repair_context(request)
    source_text = repair_source_text(request)
    original_asset_link = normalize_text(repair_source_value(
        request,
        "originalAssetLink",
        "assetUrl",
        "assetLinkUrl",
        "imageUrl",
        "driveLink",
        "previewUrl",
    ))
    issue_reason = normalize_text(request.get("issueReason"))
    request_note = normalize_text(request.get("requestNote"))
    card_context = repair_card_context(request)
    return {
        **card_context,
        "graphicsRequestId": pig_job_id,
        "sourceSystem": "poetry_please_repair",
        "sourceStatus": "repair_requested",
        "contentType": content_type,
        "imageType": content_type,
        "repairRequestId": repair_request_id,
        "handoffStatus": "requested",
        "pigStatus": "not_started",
        "qcStatus": "not_sent",
        "queueView": "rework",
        "reworkReason": issue_reason or "poetry_please_flag",
        "requestedChanges": request_note or issue_reason,
        **(editable_project or {}),
        "sourcePayload": {
            **card_context,
            "repairRequestId": repair_request_id,
            "sourceFlagId": normalize_text(request.get("sourceFlagId")),
            "originalContentId": normalize_text(request.get("imageId")),
            "originalDocId": normalize_text(request.get("originalDocId")),
            "originalCollection": normalize_text(request.get("originalCollection")),
            "contentType": content_type,
            "imageType": content_type,
            "author": normalize_text(request.get("author")),
            "bookTitle": normalize_text(request.get("book")),
            "book": normalize_text(request.get("book")),
            "poemTitle": normalize_text(request.get("title")),
            "title": normalize_text(request.get("title")),
            "releaseCatalog": normalize_text(request.get("releaseCatalog")),
            "bookShortener": normalize_text(request.get("bookShortener")),
            **contest_context,
            "quoteText": source_text,
            "sourceText": source_text,
            "previousAssetUrl": original_asset_link,
            "assetUrl": original_asset_link,
            "issueReason": issue_reason,
            "requestNote": request_note,
            "requestedChanges": request_note or issue_reason,
            "originalContent": original_content,
            "existingPigHistory": original_content.get("pigHistory") or original_content.get("pig") or {},
            "existingWeaverHistory": original_content.get("weaverHistory") or original_content.get("weaver") or {},
            "queueView": "rework",
            "nextAction": "rework",
            **(editable_project or {}),
        },
    }


def repair_card_context(request: dict[str, Any]) -> dict[str, Any]:
    original = request.get("originalContent") if isinstance(request.get("originalContent"), dict) else {}
    assets = request.get("assetSet") if isinstance(request.get("assetSet"), list) else original.get("assetSet") or []
    if not isinstance(assets, list) or len(assets) > 20 or any(
        not isinstance(asset, dict) or asset.get("index") != index
        for index, asset in enumerate(assets, 1)
    ):
        raise ValueError("assetSet must be an ordered list of up to 20 cards")
    affected = request.get("affectedCardIndex", original.get("affectedCardIndex"))
    if affected is not None and (isinstance(affected, bool) or not isinstance(affected, int) or not 1 <= affected <= len(assets)):
        raise ValueError("affectedCardIndex must be a 1-based index into assetSet")
    return {
        "assetSet": assets,
        "previousAssetSet": assets,
        "affectedCardIndex": affected,
        **{key: normalize_text(request.get(key) or original.get(key)) for key in (
            "sourceRecordId", "sourceRequestId", "sourceCompletionId",
        )},
    }


def upsert_repair_requests(connection, payload: dict[str, Any]) -> dict[str, Any]:
    if not hasattr(connection, "write_raw_document"):
        return {"ok": False, "error": "Repair request ingestion requires Firestore."}
    requests = payload.get("requests") or []
    created_count = 0
    updated_count = 0
    duplicate_count = 0
    blocked_count = 0
    error_count = 0
    accepted_for_status_sync: list[dict[str, Any]] = []
    records: list[dict[str, Any]] = []
    errors: list[dict[str, str]] = []

    for request in requests:
        repair_request_id = normalize_text(request.get("id"))
        if not repair_request_id:
            error_count += 1
            errors.append({"repairRequestId": "", "error": "missing_repair_request_id"})
            continue
        try:
            now = utc_now_iso()
            document_id = repair_document_id(repair_request_id)
            existing = connection.get_raw_document(FIRESTORE_REPAIR_REQUESTS_COLLECTION, document_id) or {}
            content_type = normalize_text(request.get("contentType")).upper()
            destination = "pig" if content_type in PIG_REPAIR_CONTENT_TYPES else "weaver_review"
            original_content = request.get("originalContent") if isinstance(request.get("originalContent"), dict) else {}
            contest_context = contest_repair_context(request)
            original_asset_link = normalize_text(repair_source_value(
                request,
                "originalAssetLink",
                "assetUrl",
                "assetLinkUrl",
                "imageUrl",
                "driveLink",
                "previewUrl",
            ))
            pig_job_id = normalize_text(existing.get("pigJobId"))
            existing_handoff = get_graphics_handoff(connection, pig_job_id) if pig_job_id else None
            source_text = repair_source_text(request) or normalize_text(existing.get("sourceText"))
            if not source_text and existing_handoff:
                source_text = normalize_text((existing_handoff.get("sourcePayload") or {}).get("sourceText"))
            missing_fields = [
                label for label, value in (
                    ("imageId", request.get("imageId")),
                    ("contentType", content_type),
                    ("author", request.get("author")),
                    ("book", request.get("book") if not contest_context else "contest"),
                    ("title", request.get("title") if not contest_context else "contest"),
                )
                if not normalize_text(value)
            ]
            if destination == "pig" and not (source_text or original_asset_link):
                missing_fields.append("sourceTextOrAsset")
            elif destination == "pig" and content_type == "QI" and not source_text:
                missing_fields.append("sourceText")
            blocked_reason = (
                f"missing_required_metadata:{','.join(missing_fields)}"
                if missing_fields
                else ""
            )
            editable_project = (
                original_repair_editable_project(connection, request, source_text)
                if destination == "pig" and not blocked_reason else {}
            )
            handed_off_at = normalize_text(existing.get("handedOffAt"))
            if destination == "pig" and not blocked_reason and (
                not existing_handoff or normalize_text(existing_handoff.get("handoffStatus")) == "blocked"
            ):
                pig_job_id = pig_job_id or f"weaver:repair:{hashlib.sha256(repair_request_id.encode('utf-8')).hexdigest()[:32]}"
                handoff = upsert_graphics_handoff_request(
                    connection,
                    build_repair_handoff_request({**request, "sourceText": source_text}, repair_request_id, pig_job_id, editable_project),
                )
                pig_job_id = normalize_text(handoff.get("graphicsRequestId")) or pig_job_id
                existing_handoff = handoff
                handed_off_at = now
            elif destination == "pig" and editable_project and existing_handoff:
                if (
                    normalize_text((existing_handoff.get("sourcePayload") or {}).get("repairRequestId")) == repair_request_id
                    and normalize_text(existing_handoff.get("handoffStatus")) in {"requested", "claimed"}
                    and not any(normalize_text(existing_handoff.get(field)) for field in (
                        "pigProjectId", "editableProjectFileId", "editableProjectUrl",
                    ))
                ):
                    existing_handoff = update_graphics_handoff(connection, pig_job_id, {
                        **editable_project,
                        "sourcePayload": editable_project,
                    })

            handoff_in_progress = False
            if destination == "pig" and not blocked_reason and (
                not existing_handoff or not existing_handoff.get("isActionable")
            ):
                handoff_status = normalize_text((existing_handoff or {}).get("handoffStatus"))
                if handoff_status in {"sent_to_weaver_qc", "approved", "uploaded"}:
                    handoff_in_progress = True
                else:
                    blocked_reason = normalize_text((existing_handoff or {}).get("blockedReason")) or "handoff_not_actionable"

            if blocked_reason:
                repair_status = "blocked"
            elif handoff_in_progress:
                repair_status = "in_progress"
            elif destination == "pig":
                repair_status = "waiting_on_pig"
            else:
                repair_status = "in_progress"

            terminal_status = normalize_text(existing.get("weaverRepairStatus")).lower()
            if terminal_status in {"returned", "resolved"}:
                repair_status = terminal_status
            source_snapshot = json.dumps(request, sort_keys=True, separators=(",", ":"))
            unchanged = bool(
                existing
                and existing.get("sourceSnapshot") == source_snapshot
                and normalize_text(existing.get("pigJobId")) == pig_job_id
                and normalize_text(existing.get("blockedReason")) == blocked_reason
            )
            if unchanged:
                duplicate_count += 1
                records.append(existing)
                if (
                    not blocked_reason
                    and normalize_text(existing.get("poetryPleaseStatus")).lower() == "requested"
                    and normalize_text(existing.get("weaverRepairStatus")).lower() not in {"returned", "resolved"}
                ):
                    accepted_for_status_sync.append({
                        "repairRequestId": repair_request_id,
                        "destination": destination,
                        "pigJobId": pig_job_id,
                    })
                continue

            event = "repair_imported" if not existing else "repair_metadata_updated"
            record = {
                **existing,
                **repair_card_context(request),
                **({"assetSet": existing.get("assetSet") or []} if existing.get("replacementAssetId") else {}),
                "id": document_id,
                "poetryPleaseRepairRequestId": repair_request_id,
                "sourceFlagId": normalize_text(request.get("sourceFlagId")),
                "originalContentId": normalize_text(request.get("imageId")),
                "originalDocId": normalize_text(request.get("originalDocId")),
                "originalCollection": normalize_text(request.get("originalCollection")),
                "contentType": content_type,
                "author": normalize_text(request.get("author")),
                "canonicalBook": normalize_text(request.get("book")),
                "poemTitle": normalize_text(request.get("title")),
                "releaseCatalog": normalize_text(request.get("releaseCatalog")),
                "bookShortener": normalize_text(request.get("bookShortener")),
                **contest_context,
                "issueReason": normalize_text(request.get("issueReason")),
                "repairInstructions": normalize_text(request.get("requestNote")),
                "originalAssetLink": original_asset_link,
                "originalAssetLinks": {
                    key: value for key, value in {
                        "assetUrl": normalize_text(original_content.get("assetUrl")),
                        "assetLinkUrl": normalize_text(original_content.get("assetLinkUrl")),
                        "imageUrl": normalize_text(original_content.get("imageUrl")),
                        "driveLink": normalize_text(original_content.get("driveLink")),
                    }.items() if value
                },
                "originalMetadata": original_content,
                "sourceText": source_text,
                "sourceRequest": request,
                "sourceCreatedAt": request.get("createdAt") or "",
                "sourceSnapshot": source_snapshot,
                "poetryPleaseStatus": normalize_text(existing.get("poetryPleaseStatus") or request.get("status") or "requested"),
                "weaverRepairStatus": repair_status,
                "repairDestination": destination,
                "repairDestinationReason": (
                    "image_backed_content_type"
                    if destination == "pig"
                    else f"unsupported_graphics_content_type:{content_type or 'missing'}"
                ),
                "pigJobId": pig_job_id,
                "weaverJobId": normalize_text(existing.get("weaverJobId")) or pig_job_id,
                "blockedReason": blocked_reason,
                "retryable": bool(blocked_reason),
                "createdAt": existing.get("createdAt") or now,
                "updatedAt": now,
                "handedOffAt": handed_off_at,
                "returnedAt": existing.get("returnedAt") or "",
                "resolvedAt": existing.get("resolvedAt") or "",
                "replacementAssetId": existing.get("replacementAssetId") or "",
                "replacementAssetLink": existing.get("replacementAssetLink") or "",
                "latestPoetryPleaseResponse": existing.get("latestPoetryPleaseResponse") or {
                    "ok": True,
                    "operation": "fetch_requested_repairs",
                    "at": now,
                },
                "statusHistory": append_repair_history(
                    existing.get("statusHistory"),
                    repair_status,
                    event,
                    blocked_reason or destination,
                    now,
                ),
            }
            written = connection.write_raw_document(
                FIRESTORE_REPAIR_REQUESTS_COLLECTION,
                document_id,
                record,
            )
            records.append(written)
            if existing:
                updated_count += 1
            else:
                created_count += 1
            if blocked_reason:
                blocked_count += 1
            else:
                accepted_for_status_sync.append({
                    "repairRequestId": repair_request_id,
                    "destination": destination,
                    "pigJobId": pig_job_id,
                })
        except Exception as error:
            error_count += 1
            errors.append({"repairRequestId": repair_request_id, "error": str(error)})

    return {
        "ok": error_count == 0,
        "createdCount": created_count,
        "updatedCount": updated_count,
        "duplicateCount": duplicate_count,
        "blockedCount": blocked_count,
        "errorCount": error_count,
        "acceptedForStatusSync": accepted_for_status_sync,
        "records": records,
        "errors": errors,
    }


def list_repair_requests(connection, payload: dict[str, Any]) -> dict[str, Any]:
    records = connection.list_raw_documents(FIRESTORE_REPAIR_REQUESTS_COLLECTION)
    status_filter = {
        normalize_text(value).lower()
        for value in (payload.get("statuses") or [])
        if normalize_text(value)
    }
    if status_filter:
        records = [
            record for record in records
            if normalize_text(record.get("weaverRepairStatus")).lower() in status_filter
        ]
    records.sort(key=lambda record: normalize_text(record.get("updatedAt")), reverse=True)
    limit = max(1, min(int(payload.get("limit") or 200), 500))
    return {"ok": True, "records": records[:limit], "count": min(len(records), limit)}


def update_repair_request(connection, payload: dict[str, Any]) -> dict[str, Any]:
    repair_request_id = normalize_text(payload.get("repairRequestId"))
    if not repair_request_id:
        return {"ok": False, "error": "repairRequestId is required"}
    document_id = repair_document_id(repair_request_id)
    existing = connection.get_raw_document(FIRESTORE_REPAIR_REQUESTS_COLLECTION, document_id)
    if not existing:
        return {"ok": False, "error": "repair_request_not_found"}
    now = utc_now_iso()
    update = payload.get("update") if isinstance(payload.get("update"), dict) else {}
    next_status = normalize_text(update.get("weaverRepairStatus") or existing.get("weaverRepairStatus"))
    event = normalize_text(update.get("historyEvent") or "repair_status_updated")
    note = normalize_text(update.get("historyNote"))
    record = {
        **existing,
        **update,
        "id": document_id,
        "poetryPleaseRepairRequestId": repair_request_id,
        "updatedAt": now,
        "statusHistory": append_repair_history(
            existing.get("statusHistory"),
            next_status,
            event,
            note,
            now,
        ),
    }
    written = connection.write_raw_document(FIRESTORE_REPAIR_REQUESTS_COLLECTION, document_id, record)
    return {"ok": True, "record": written}


def reconcile_repair_request(connection, payload: dict[str, Any]) -> dict[str, Any]:
    repair_request_id = normalize_text(payload.get("repairRequestId"))
    poetry_please_request = (
        payload.get("poetryPleaseRequest")
        if isinstance(payload.get("poetryPleaseRequest"), dict)
        else {}
    )
    if not repair_request_id:
        return {"ok": False, "error": "repairRequestId is required"}
    document_id = repair_document_id(repair_request_id)
    existing = connection.get_raw_document(FIRESTORE_REPAIR_REQUESTS_COLLECTION, document_id)
    if not existing:
        return {"ok": False, "error": "repair_request_not_found"}

    now = utc_now_iso()
    local_status = normalize_text(existing.get("weaverRepairStatus")).lower()
    poetry_please_status = normalize_text(poetry_please_request.get("status")).lower()
    review_status = normalize_text(poetry_please_request.get("returnReviewStatus")).lower()
    review_note = normalize_text(poetry_please_request.get("returnReviewNote"))
    review_at = poetry_please_request.get("returnReviewedAt") or ""
    review_by = normalize_text(poetry_please_request.get("returnReviewedBy"))
    returned_at = normalize_text(existing.get("returnedAt"))
    if review_status == "rejected" and local_status in {"returned", "returned_pending_sync"}:
        try:
            current_return = datetime.fromisoformat(returned_at.replace("Z", "+00:00"))
            reviewed = datetime.fromisoformat(normalize_text(review_at).replace("Z", "+00:00"))
            if reviewed < current_return:
                review_status, review_note, review_at, review_by = "pending", "", "", ""
        except (ValueError, TypeError):
            review_status, review_note, review_at, review_by = "pending", "", "", ""
    replacement_asset_id = normalize_text(
        poetry_please_request.get("replacementAssetId") or existing.get("replacementAssetId")
    )
    replacement_asset_link = normalize_text(
        poetry_please_request.get("replacementAssetLink") or existing.get("replacementAssetLink")
    )
    source_only_resolved = bool(
        poetry_please_status == "resolved"
        and normalize_text(existing.get("repairDestination")) == "weaver_review"
        and not review_status
        and not replacement_asset_id
        and not replacement_asset_link
    )
    accepted = review_status == "accepted" or (poetry_please_status == "resolved" and not source_only_resolved)
    rejected = review_status == "rejected"
    returned = poetry_please_status == "returned" or local_status in {"returned", "returned_pending_sync"}
    report = {
        "returnedMissingReplacementMetadata": bool(
            returned and not (replacement_asset_id and replacement_asset_link)
        ),
        "poetryPleaseAcceptedWeaverNotResolved": bool(accepted and local_status != "resolved"),
        "weaverResolvedPoetryPleasePending": bool(
            local_status == "resolved" and poetry_please_status != "resolved" and not accepted
        ),
        "replacementAssetUnavailable": bool(
            replacement_asset_link and payload.get("replacementAssetAvailable") is False
        ),
    }

    pig_job_id = normalize_text(existing.get("pigJobId") or existing.get("weaverJobId")) if rejected else ""
    repair_handoff = get_graphics_handoff(connection, pig_job_id) if pig_job_id else None
    if rejected and (
        not repair_handoff
        or normalize_text(repair_handoff.get("graphicsRequestId")) != pig_job_id
    ):
        return {"ok": False, "error": "repair_handoff_identity_mismatch", "report": report}
    already_reopened = bool(
        rejected
        and local_status == "waiting_on_pig"
        and normalize_text(existing.get("returnReviewStatus")).lower() == "rejected"
        and normalize_text(existing.get("returnReviewNote")) == review_note
        and normalize_text(repair_handoff.get("handoffStatus")) == "requested"
        and normalize_text(repair_handoff.get("pigStatus")) == "not_started"
        and normalize_text(repair_handoff.get("qcStatus")) == "needs_revision"
        and normalize_text(repair_handoff.get("queueView")) == "rework"
    )

    transition = "none"
    if source_only_resolved and local_status != "resolved":
        result = update_repair_request(connection, {
            "repairRequestId": repair_request_id,
            "update": {
                "weaverRepairStatus": "resolved",
                "poetryPleaseStatus": "resolved",
                "resolutionKind": "source_corrected",
                "resolvedAt": now,
                "retryable": False,
                "lastError": "",
                "latestPoetryPleaseResponse": poetry_please_request,
                "historyEvent": "poetry_please_source_corrected",
                "historyNote": normalize_text(poetry_please_request.get("statusNote")),
            },
        })
        transition = "resolved"
    elif accepted and local_status != "resolved":
        result = update_repair_request(connection, {
            "repairRequestId": repair_request_id,
            "update": {
                "weaverRepairStatus": "resolved",
                "poetryPleaseStatus": poetry_please_status or "resolved",
                "returnReviewStatus": review_status or "accepted",
                "returnReviewNote": review_note,
                "returnReviewedAt": review_at,
                "returnReviewedBy": review_by,
                "replacementAssetId": replacement_asset_id,
                "replacementAssetLink": replacement_asset_link,
                "resolvedAt": review_at or now,
                "retryable": False,
                "lastError": "",
                "latestPoetryPleaseResponse": poetry_please_request,
                "historyEvent": "poetry_please_repair_accepted",
                "historyNote": review_note or review_by,
            },
        })
        transition = "resolved"
    elif rejected and not already_reopened:
        prior_replacements = [
            item for item in (existing.get("replacementHistory") or [])
            if isinstance(item, dict)
        ]
        prior_replacement = {
            "assetSet": existing.get("assetSet") or [],
            "affectedCardIndex": existing.get("affectedCardIndex"),
            "assetId": normalize_text(existing.get("replacementAssetId")),
            "assetLink": normalize_text(existing.get("replacementAssetLink")),
            "pigCompletionId": normalize_text(existing.get("replacementPigCompletionId")),
            "returnedAt": existing.get("returnedAt") or "",
            "reviewNote": review_note,
        }
        if prior_replacement["assetId"] or prior_replacement["assetLink"]:
            if not prior_replacements or prior_replacements[-1] != prior_replacement:
                prior_replacements.append(prior_replacement)
        update_graphics_handoff(connection, pig_job_id, {
            "assetSet": existing.get("assetSet") or repair_handoff.get("assetSet") or [],
            "previousAssetSet": existing.get("assetSet") or repair_handoff.get("assetSet") or [],
            "affectedCardIndex": poetry_please_request.get("affectedCardIndex") or existing.get("affectedCardIndex"),
            "handoffStatus": "requested",
            "pigStatus": "not_started",
            "qcStatus": "needs_revision",
            "queueView": "rework",
            "nextAction": "rework",
            "reworkReason": "poetry_please_return_rejected",
            "requestedChanges": review_note or "Poetry Please rejected the returned repair.",
            "repairRequestId": repair_request_id,
        })
        result = update_repair_request(connection, {
            "repairRequestId": repair_request_id,
            "update": {
                "weaverRepairStatus": "waiting_on_pig",
                "poetryPleaseStatus": poetry_please_status or "returned",
                "returnReviewStatus": "rejected",
                "returnReviewNote": review_note,
                "returnReviewedAt": review_at,
                "returnReviewedBy": review_by,
                "replacementHistory": prior_replacements[-25:],
                "replacementAssetId": "",
                "replacementAssetLink": "",
                "replacementPigCompletionId": "",
                "returnedAt": "",
                "retryable": False,
                "lastError": "",
                "latestPoetryPleaseResponse": poetry_please_request,
                "historyEvent": "poetry_please_repair_rejected",
                "historyNote": review_note,
            },
        })
        transition = "reopened"
    elif rejected:
        result = {"ok": True, "record": existing}
    else:
        observed_update = {
            "poetryPleaseStatus": poetry_please_status,
            "returnReviewStatus": review_status,
            "returnReviewNote": review_note,
            "returnReviewedAt": review_at,
            "returnReviewedBy": review_by,
            "replacementAssetId": replacement_asset_id,
            "replacementAssetLink": replacement_asset_link,
        }
        observed_changed = any(
            normalize_text(existing.get(key)) != normalize_text(value)
            for key, value in observed_update.items()
        )
        if observed_changed:
            result = update_repair_request(connection, {
                "repairRequestId": repair_request_id,
                "update": {
                    **observed_update,
                    "latestPoetryPleaseResponse": poetry_please_request,
                    "historyEvent": "poetry_please_repair_observed",
                    "historyNote": review_status or poetry_please_status,
                },
            })
            transition = "observed"
        else:
            result = {"ok": True, "record": existing}

    return {
        "ok": bool(result.get("ok")),
        "transition": transition,
        "record": result.get("record") or existing,
        "report": report,
    }


def recover_stalled_pig_requests(connection, payload: dict[str, Any]) -> dict[str, Any]:
    if not hasattr(connection, "list_handoffs") or not hasattr(connection, "list_raw_documents"):
        return {"ok": False, "error": "Stalled P.I.G. recovery requires Firestore."}

    start_at = normalize_text(payload.get("startAt"))
    end_before = normalize_text(payload.get("endBefore"))
    apply_changes = bool(payload.get("apply"))
    requested_ids = {
        normalize_text(value)
        for value in (payload.get("graphicsRequestIds") or [])
        if normalize_text(value)
    }
    if not start_at or not end_before:
        return {"ok": False, "error": "startAt and endBefore are required"}

    completion_request_ids = {
        normalize_text(record.get("graphicsRequestId"))
        for record in connection.list_raw_documents(FIRESTORE_GRAPHICS_COMPLETIONS_COLLECTION)
        if normalize_text(record.get("graphicsRequestId"))
    }
    qc_request_ids = {
        normalize_text(record.get("graphicsRequestId"))
        for record in connection.list_raw_documents(FIRESTORE_GRAPHICS_QC_QUEUE_COLLECTION)
        if normalize_text(record.get("graphicsRequestId"))
    }

    candidates: list[dict[str, Any]] = []
    protected_qc_count = 0
    protected_completion_count = 0
    inspected = 0
    for record in connection.list_handoffs():
        request_id = normalize_text(record.get("graphicsRequestId"))
        if not request_id or (requested_ids and request_id not in requested_ids):
            continue
        inspected += 1
        activity_at = normalize_text(record.get("claimedAt") or record.get("updatedAt"))
        if not activity_at or activity_at < start_at or activity_at >= end_before:
            continue
        if request_id in qc_request_ids:
            protected_qc_count += 1
            continue
        if request_id in completion_request_ids:
            protected_completion_count += 1
            continue

        handoff_status = normalize_text(record.get("handoffStatus")).lower()
        pig_status = normalize_text(record.get("pigStatus")).lower()
        qc_status = normalize_text(record.get("qcStatus")).lower()
        if qc_status != "not_sent":
            continue
        if handoff_status in {"approved", "rejected", "sent_to_weaver_qc", "blocked"}:
            continue
        if record.get("isActionable"):
            continue
        if (
            handoff_status not in {"claimed", "generated", "exported", "uploaded", "errored", "requested"}
            and pig_status not in {"claimed", "generating", "generated", "exported", "uploaded", "failed"}
        ):
            continue

        source_payload = record.get("sourcePayload") if isinstance(record.get("sourcePayload"), dict) else {}
        candidates.append({
            "graphicsRequestId": request_id,
            "contentType": normalize_text(record.get("contentType") or record.get("imageType")).upper(),
            "author": normalize_text(record.get("author") or source_payload.get("author")),
            "poemTitle": normalize_text(record.get("poemTitle") or source_payload.get("poemTitle")),
            "bookTitle": normalize_text(record.get("bookTitle") or source_payload.get("bookTitle")),
            "activityAt": activity_at,
            "previousHandoffStatus": handoff_status,
            "previousPigStatus": pig_status,
            "previousQcStatus": qc_status,
        })

    repaired: list[dict[str, Any]] = []
    if apply_changes:
        now = utc_now_iso()
        for candidate in candidates:
            request_id = candidate["graphicsRequestId"]
            record = connection.get_handoff(request_id)
            if not record:
                continue
            transition_log = [
                entry for entry in (record.get("transitionLog") or [])
                if isinstance(entry, dict)
            ]
            transition_log.append({
                "at": now,
                "event": "stalled_completion_reset",
                "reason": "completion_failed_before_graphics_qc",
                "previousHandoffStatus": candidate["previousHandoffStatus"],
                "previousPigStatus": candidate["previousPigStatus"],
            })
            record.update({
                "handoffStatus": "requested",
                "pigStatus": "not_started",
                "qcStatus": "not_sent",
                "queueView": (
                    record.get("queueView")
                    if record.get("queueView") in {"current_titles", "coverage_needs"}
                    else "current_titles"
                ),
                "sourceCompletionId": "",
                "claimedBy": "",
                "claimedAt": "",
                "assetUrl": "",
                "assetPreviewUrl": "",
                "driveFileId": "",
                "driveFileName": "",
                "mimeType": "",
                "exportType": "",
                "variant": "",
                "pigProjectId": "",
                "editableProjectFileId": "",
                "editableProjectUrl": "",
                "editableProjectAvailable": False,
                "candidatePigProjectId": "",
                "candidateEditableProjectFileId": "",
                "candidateEditableProjectUrl": "",
                "editableProjectValidationStatus": "",
                "editableProjectValidationError": {},
                "errorMessage": "",
                "blockedReason": "",
                "generatedAt": "",
                "uploadedAt": "",
                "sentToQcAt": "",
                "updatedAt": now,
                "transitionLog": transition_log,
            })
            repaired.append(connection.write_record(record))

    return {
        "ok": True,
        "dryRun": not apply_changes,
        "startAt": start_at,
        "endBefore": end_before,
        "inspectedCount": inspected,
        "eligibleCount": len(candidates),
        "repairedCount": len(repaired),
        "protectedCompletionCount": protected_completion_count,
        "protectedQcCount": protected_qc_count,
        "candidates": candidates,
        "repairedGraphicsRequestIds": [
            normalize_text(record.get("graphicsRequestId"))
            for record in repaired
        ],
    }


FOOTAGE_EVENTS_COLLECTION = "footageEventIntakes"


def save_footage_event(connection, payload):
    # This receipt must survive a Cloud Run restart. Never silently use SQLite.
    if not hasattr(connection, "create_raw_document_if_absent"):
        raise ValueError("Footage event intake requires the Firestore ledger")
    record = dict(payload.get("record") or {})
    event_id = normalize_text(record.get("eventId"))
    if not event_id.startswith("inventory-") or not record.get("digest"):
        raise ValueError("Event ID and manifest digest are required")
    for _ in range(3):
        existing, version = connection.get_raw_document_versioned(FOOTAGE_EVENTS_COLLECTION, event_id)
        if existing and existing.get("digest") != record["digest"]:
            return {"ok": False, "conflict": True, "error": "Inventory changed since this event was sent. Existing receipt was preserved."}
        if existing and ((existing.get("routingDigest") and existing["routingDigest"] != record.get("routingDigest"))
                         or (existing.get("prioritySetId") and existing["prioritySetId"] != record.get("prioritySetId"))):
            return {"ok": False, "conflict": True, "error": "Existing event or asset association changed. Earlier receipt was preserved."}
        if existing:
            pair = lambda title: (title.get("inventorySourceFileId") or title.get("sourceFileId"), title.get("sourceFileId"))
            old_titles = {pair(t): t for t in existing.get("accepted", [])}
            new_titles = {pair(t): t for t in record.get("accepted", [])}
            if not old_titles.keys() <= new_titles.keys():
                return {"ok": False, "conflict": True, "error": "This retry could not verify all saved links. Earlier links were preserved; check the receipt or retry when access is restored."}
            for title_pair, old_title in old_titles.items():
                new_types = {a.get("driveFileId"): a.get("mediaType") for a in new_titles[title_pair].get("assets", [])}
                if any(a.get("mediaType") in {"OM", "FV"} and new_types.get(a.get("driveFileId")) != a["mediaType"]
                       for a in old_title.get("assets", [])):
                    return {"ok": False, "conflict": True, "error": "A saved OM/FV classification changed. Earlier roles were preserved; review the asset relationship explicitly."}
        now = utc_now_iso()
        record.update({"createdAt": (existing or {}).get("createdAt") or now, "updatedAt": now})
        saved = (connection.write_raw_document_if_unchanged(FOOTAGE_EVENTS_COLLECTION, event_id, record, version)
                 if existing else connection.create_raw_document_if_absent(FOOTAGE_EVENTS_COLLECTION, event_id, record))
        if saved is not None:
            verified = connection.get_raw_document(FOOTAGE_EVENTS_COLLECTION, event_id)
            if verified != record:
                raise ValueError("Event receipt readback did not match")
            return {"ok": True, "record": verified}
    return {"ok": False, "conflict": True, "error": "Event receipt changed concurrently; retry."}


def get_footage_events(connection, payload):
    if not hasattr(connection, "list_raw_documents"):
        raise ValueError("Footage event intake requires the Firestore ledger")
    event_id = normalize_text(payload.get("eventId"))
    records = ([connection.get_raw_document(FOOTAGE_EVENTS_COLLECTION, event_id)] if event_id
               else connection.list_raw_documents(FOOTAGE_EVENTS_COLLECTION))
    return {"ok": True, "records": [record for record in records if record]}


def main() -> int:
    payload = load_payload()
    action = normalize_text(payload.get("action"))
    validate_production_handoff_backend(action)
    use_firestore = (
        os.environ.get("WEAVER_LEDGER_BACKEND", "").strip().lower() == "firestore"
        and action in FIRESTORE_HANDOFF_ACTIONS
    )
    connection = connect_firestore_ledger() if use_firestore else connect_runtime_db()
    try:
        if not use_firestore:
            ensure_runtime_schema(connection)
        if action == "save_footage_event":
            result = save_footage_event(connection, payload)
        elif action == "get_footage_events":
            result = get_footage_events(connection, payload)
        elif action == "upsert_completions":
            result = sync_completions(connection, payload)
        elif action == "insert_qc_reviews":
            result = sync_qc_reviews(connection, payload)
        elif action == "insert_poetry_please_handoffs":
            result = sync_poetry_please_handoffs(connection, payload)
        elif action == "upsert_excerpt_handoffs":
            result = sync_excerpt_handoffs(connection, payload)
        elif action == "queue_video_excerpt_deliveries":
            result = queue_video_excerpt_deliveries(connection, payload)
        elif action == "get_video_excerpt_delivery_queue":
            result = get_video_excerpt_delivery_queue(connection, payload)
        elif action == "claim_video_excerpt_delivery":
            result = claim_video_excerpt_delivery(connection, payload)
        elif action == "finish_video_excerpt_delivery":
            result = finish_video_excerpt_delivery(connection, payload)
        elif action == "review_video_excerpt_delivery":
            result = review_video_excerpt_delivery(connection, payload)
        elif action == "get_excerpt_handoffs":
            result = fetch_excerpt_handoffs(connection, payload)
        elif action == "reconcile_excerpt_handoff":
            result = reconcile_excerpt_handoff(connection, payload)
        elif action == "get_graphics_state":
            result = fetch_graphics_state(connection, payload)
        elif action == "get_pending_graphics_qc":
            records = get_pending_graphics_qc_records(
                connection,
                include_cleanup=bool(payload.get("includeCleanup")),
                include_reviewed=bool(payload.get("includeReviewed")),
            )
            result = {"ok": True, "records": records, "count": len(records)}
        elif action == "rebuild_graphics_qc_queue":
            result = rebuild_graphics_qc_queue_cards(connection)
        elif action == "upsert_graphics_qc_queue_cards":
            result = upsert_graphics_qc_queue_cards(connection, payload)
        elif action == "upsert_handoff_requests":
            result = upsert_handoff_requests(connection, payload)
        elif action == "get_handoff_queue":
            result = fetch_handoff_queue(connection, payload)
        elif action == "claim_handoff_request":
            result = claim_handoff_request(connection, payload)
        elif action == "patch_handoff_request":
            result = patch_handoff_request(connection, payload)
        elif action == "get_handoff_request":
            result = fetch_handoff_request(connection, payload)
        elif action == "get_handoff_requests":
            result = fetch_handoff_requests(connection, payload)
        elif action == "get_graphics_completion":
            completion_id = normalize_text(payload.get("completionId") or payload.get("pigCompletionId"))
            record = connection.get_raw_document(
                FIRESTORE_GRAPHICS_COMPLETIONS_COLLECTION,
                completion_id,
            ) if completion_id else None
            result = {"ok": True, "record": record or {}}
        elif action == "audit_editable_project_links":
            records = connection.list_raw_documents(FIRESTORE_GRAPHICS_COMPLETIONS_COLLECTION)
            conflicts = find_editable_project_link_conflicts(records)
            result = {
                "ok": True,
                "completionCount": len(records),
                "conflictCount": len(conflicts),
                "conflicts": conflicts,
            }
        elif action == "recover_stalled_pig_requests":
            result = recover_stalled_pig_requests(connection, payload)
        elif action == "upsert_repair_requests":
            result = upsert_repair_requests(connection, payload)
        elif action == "list_repair_requests":
            result = list_repair_requests(connection, payload)
        elif action == "update_repair_request":
            result = update_repair_request(connection, payload)
        elif action == "reconcile_repair_request":
            result = reconcile_repair_request(connection, payload)
        elif action == "upsert_excerpt_records":
            result = upsert_excerpt_records(connection, payload)
        elif action == "get_excerpt_records":
            result = fetch_excerpt_records(connection, payload)
        elif action == "upsert_curation_review":
            result = upsert_curation_review(connection, payload)
        elif action == "get_curation_reviews":
            result = fetch_curation_reviews(connection, payload)
        elif action == "upsert_video_curation_gate":
            result = upsert_video_curation_gate(connection, payload)
        elif action == "resolve_video_curation_identity":
            result = resolve_video_curation_identity(connection, payload)
        elif action == "claim_video_curation_handoff":
            result = claim_video_curation_handoff(connection, payload)
        elif action == "release_video_curation_handoff_claim":
            result = release_video_curation_handoff_claim(connection, payload)
        elif action == "finish_video_curation_handoff":
            result = finish_video_curation_handoff(connection, payload)
        elif action == "refresh_video_curation_receipt":
            result = refresh_video_curation_receipt(connection, payload)
        elif action == "reconcile_video_pipeline_gate":
            result = reconcile_video_pipeline_gate(connection, payload)
        elif action == "claim_video_pipeline":
            result = claim_video_pipeline(connection, payload)
        elif action == "save_video_pipeline":
            result = save_video_pipeline(connection, payload)
        elif action == "get_video_media_resolutions":
            result = get_video_media_resolutions(connection, payload)
        elif action == "save_video_media_resolution":
            result = save_video_media_resolution(connection, payload)
        elif action == "prepare_resolved_video_gate":
            result = prepare_resolved_video_gate(connection, payload)
        elif action == "get_video_media_classification":
            result = get_video_media_classification(connection, payload)
        elif action == "get_video_pipeline":
            result = get_video_pipeline(connection, payload)
        elif action == "get_video_hosted_media_verification":
            result = get_video_hosted_media_verification(connection, payload)
        elif action == "save_video_hosted_media_verification":
            result = save_video_hosted_media_verification(connection, payload)
        elif action == "enqueue_video_pipeline":
            result = enqueue_video_pipeline(connection, payload)
        elif action == "get_video_curation_gates":
            result = fetch_video_curation_gates(connection, payload)
        else:
            result = {
                "ok": False,
                "error": f"Unsupported action: {action or '(blank)'}",
            }
    finally:
        connection.close()

    print(json.dumps(result))
    return 0 if result.get("ok") else 1


if __name__ == "__main__":
    raise SystemExit(main())
