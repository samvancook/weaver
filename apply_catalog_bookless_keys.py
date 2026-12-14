"""Write Sam-approved catalog poem keys onto Weaver's bookless excerptRecords.

Input: data/catalog_bookless_keys/approved-2026-12-13.csv (documentId, poemKey,
poemKeySource). Sam approved the first 353 on 2026-12-12 and the other 322 on
2026-12-13 (catalog thread "Roadmap the four big data gaps"; approval notes atop
the Weaver poem-key handoff doc).

Each write is conditional on the document's updateTime and only fills a blank
poemKey. A record that already has a different key, is missing, or changed
under us is reported, never overwritten. Dry run by default.
"""

import argparse
import csv
import json
import urllib.parse
from collections import Counter
from pathlib import Path

from weaver_runtime_db import (
    FIRESTORE_EXCERPT_RECORDS_COLLECTION,
    connect_firestore_ledger,
    firestore_encode_value,
)

PROJECT_ID = "button-weaver-internal"
DATABASE_ID = "weaverledger"
DEFAULT_INPUT = Path(__file__).parent / "data" / "catalog_bookless_keys" / "approved-2026-12-13.csv"


def load_approved(path: Path) -> list[dict]:
    rows = list(csv.DictReader(path.open(encoding="utf-8")))
    seen = set()
    for row in rows:
        if not row["documentId"] or not row["poemKey"].startswith("BPP-") or not row["poemKeySource"]:
            raise ValueError(f"Incomplete approved row: {row}")
        if row["documentId"] in seen:
            raise ValueError(f"Duplicate documentId: {row['documentId']}")
        seen.add(row["documentId"])
    return rows


def classify(current: dict | None, row: dict) -> str:
    """What to do with one record: write, already_keyed, or a reason to skip."""
    if not current:
        return "missing_record"
    existing = str(current.get("poemKey") or "").strip()
    if existing == row["poemKey"]:
        return "already_keyed"
    if existing:
        return "has_other_key"
    return "write"


def run(input_path: Path, apply: bool = False, limit: int | None = None, client=None) -> dict:
    rows = load_approved(input_path)
    client = client or connect_firestore_ledger(PROJECT_ID, DATABASE_ID)
    summary = Counter()
    examples: dict[str, list[str]] = {}
    writes = 0
    for row in rows:
        doc_id = row["documentId"]
        current, update_time = client.get_raw_document_versioned(FIRESTORE_EXCERPT_RECORDS_COLLECTION, doc_id)
        action = classify(current, row)
        if action != "write" or not apply or (limit is not None and writes >= limit):
            summary[action if action != "write" else ("would_write" if not apply else "held_by_limit")] += 1
            if len(examples.setdefault(action, [])) < 5:
                examples[action].append(doc_id)
            continue
        query = urllib.parse.urlencode([
            ("updateMask.fieldPaths", "poemKey"),
            ("updateMask.fieldPaths", "poemKeySource"),
            ("currentDocument.updateTime", update_time),
        ])
        url = f"{client.document_url_for(FIRESTORE_EXCERPT_RECORDS_COLLECTION, doc_id)}?{query}"
        try:
            client.request("PATCH", url, {"fields": {
                "poemKey": firestore_encode_value(row["poemKey"]),
                "poemKeySource": firestore_encode_value(row["poemKeySource"]),
            }})
        except RuntimeError as error:
            summary["write_conflict" if "HTTP 412" in str(error) else "write_error"] += 1
            continue
        writes += 1
        saved = client.get_raw_document(FIRESTORE_EXCERPT_RECORDS_COLLECTION, doc_id)
        ok = saved and saved.get("poemKey") == row["poemKey"] and saved.get("poemKeySource") == row["poemKeySource"]
        summary["written_verified" if ok else "written_unverified"] += 1
    return {"approvedRows": len(rows), "apply": apply, "counts": dict(sorted(summary.items())), "examples": examples}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT)
    parser.add_argument("--apply", action="store_true")
    parser.add_argument("--limit", type=int)
    args = parser.parse_args()
    print(json.dumps(run(args.input, args.apply, args.limit), indent=2, sort_keys=True))
