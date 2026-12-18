import {createCatalogIntakeClient} from './catalog_intake_client.mjs';
import {createCatalogIntakeStore} from './catalog_intake_store.mjs';
import {runCatalogIntake,CATALOG_INTAKE_PROTOCOL,CATALOG_INTAKE_AUDIENCE} from './catalog_intake_sender.mjs';
import {exportSince, buildCatalogApprovalFeed} from './approved_excerpt_export.mjs';
import {acceptVideoReview} from './video_review_input.mjs';
import {createCurationStore,curatorKey} from './curation_store.mjs';
import {createVolunteerVerifier} from './volunteer_auth.mjs';
import {createVolunteerCuration} from './volunteer_curation.mjs';
import {createAssignmentService} from './review_assignments.mjs';
import {createAssignmentStore} from './review_assignment_store.mjs';
import {sendAssignmentMail} from './review_assignment_mail.mjs';
import {videoEventCurationMilestone} from "./video_event_milestone.mjs";
import {refreshAcceptedVideoReceipt} from './video_receipt_refresh.mjs';
import {groupVideoVersionFiles, videoPerformanceContext, videoFamilyForFile, candidateMatchesVideoSource, listVideoVersionSetFiles} from "./video_version_families.mjs";
import {runVideoExcerptDeliveries,videoExcerptDeliveryFingerprint} from './video_excerpt_delivery.mjs';
import {createVideoResolutionService} from './video_resolution_service.mjs';
import {assertResolvedVideoMedia,mediaResolutionPublic,normalizeVideoIdentity} from './video_resolution.mjs';
import {recordedFolderMediaType,traceVideoFolderMediaType,videoFileMediaType} from './video_media_classification.mjs';
import {VIDEO_AUTO_POLICY, advanceVideoPipeline, applyVideoPipelineReceiver, localVideoPipelineState, publicVideoPipelineState, videoPipelineKey} from './video_pipeline.mjs';
import {inspectExistingHostedVideo} from './video_hosted_media.mjs';
import {verifyVideoPipelineCaller} from './video_pipeline_auth.mjs';
import { resolveEventTarget } from "./footage_event_links.mjs";
import { buildFootageProgress, footageProvenanceForFile } from "./footage_event_progress.mjs";
import { prepareEventIntake, footageEventAsSet, currentEventReceipt, validateEventManifest, videoPublicationRestriction, fileId as footageFileId } from "./footage_event_intake.mjs";
import { verifyFootageHelperCaller } from "./footage_helper_auth.mjs";
import http from "node:http";
import { spawn } from "node:child_process";
import { createHash, randomUUID, timingSafeEqual } from "node:crypto";
import { excerptFingerprint, findExcerptAcknowledgement, findExactExcerptAcknowledgement, verifyExcerptReadback, readSurvivingContent, verifySurvivingContent } from "./excerpt_receipt.mjs";
import { readFile } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { videoReviewProgress, videoLibraryStatus, prepareVideoIdentityReview, assertVideoRetryPreflight, syncVideoReviewContext, buildVideoReviewEvidence, summarizeVideoReceiverState, readVideoRenditions, assertVideoClaimMatchesRecord, assertVideoImportPreflight, assertVideoImportReadback, buildReviewerProgressExport, buildWeaverVideoImport, classifyDriveFolderPath, driveFileId, listKnownVideoAssets, parsePoetryPleaseVideoImport, parsePoetryPleaseVideoReceipt, poetryPleaseVideoIdForSourceFile, reconcileVideoReviews, requiresManualVideoIdentityReview, resolveCurrentVideoFileId, resolveVideoReviewSourceFileId } from "./video_curation_handoff.mjs";
import { verifyProgressExportCaller } from "./weaver_progress_auth.mjs";
import { findApprovedTextExcerptMatch } from "./video_excerpt_folding.mjs";
import { poemKeyForExcerptText, POEM_KEY_SEED_SOURCE } from "./poem_key_seed.mjs";
import { claimBookIntakeRecord } from "./book_intake_claim.mjs";
import { buildPublishingBookReadiness } from "./book_intake_readiness.mjs";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const publicDir = path.join(__dirname, "public");
const port = Number(process.env.PORT || 8080);
const appVersion =
  process.env.K_REVISION ||
  process.env.WEAVER_APP_VERSION ||
  "dev-local";
const excerptStorageMode = cleanSheetWhitespace(process.env.WEAVER_EXCERPT_STORAGE_MODE).toLowerCase()
  || (process.env.K_SERVICE ? "dual" : "sheet");
const spreadsheetId =
  process.env.WEAVER_SPREADSHEET_ID ||
  "1yTCRQKAavimDEJka1-Ice4xlJ1mCm8hq0-G1PTQkTLM";
const sourceSheetName =
  process.env.WEAVER_SOURCE_SHEET_NAME ||
  "Excerpt Tool 1.20";
const graphicsReviewSheetName =
  process.env.WEAVER_GRAPHICS_REVIEW_SHEET_NAME ||
  "New - Quote Creation Tool Database";
const graphicsQueueSheetName =
  process.env.WEAVER_GRAPHICS_QUEUE_SHEET_NAME ||
  "Queue - Needs Graphics";
const graphicsCleanupSheetName =
  process.env.WEAVER_GRAPHICS_CLEANUP_SHEET_NAME ||
  "Cleanup - Created Graphics";
const pigCompletedGraphicsSheetName =
  process.env.WEAVER_PIG_COMPLETIONS_SHEET_NAME ||
  "PIG - Completed Graphics";
const publishingOrderSpreadsheetId =
  process.env.WEAVER_PUBLISHING_ORDER_SPREADSHEET_ID ||
  "1eG0llCHGRukTtxi7SS-VUoSez7g4MfECqejKcyLyrR0";
const publishingOrderSheetName =
  process.env.WEAVER_PUBLISHING_ORDER_SHEET_NAME ||
  "Publishing Order & Shorthand";
const defaultGoogleOAuthClientId =
  process.env.WEAVER_GOOGLE_OAUTH_CLIENT_ID ||
  "912447899335-a7uuvddqb8g1llm7bt3ov5rao0ie13qf.apps.googleusercontent.com";
const weaverAdminEmails = new Set(
  String(process.env.WEAVER_ADMIN_EMAILS || "")
    .split(",")
    .map(value => value.trim().toLowerCase())
    .filter(Boolean)
);
const weaverAdminEmailDomains = new Set(
  String(process.env.WEAVER_ADMIN_EMAIL_DOMAINS || "buttonpoetry.com")
    .split(",")
    .map(value => value.trim().toLowerCase().replace(/^@/, ""))
    .filter(Boolean)
);
const adminTokenCache = new Map();
const poetryPleaseApiUrl =
  process.env.POETRY_PLEASE_API_URL ||
  "https://poetryplease.org/api";
const poetryPleaseApiKey =
  String(process.env.POETRY_PLEASE_API_KEY || "").trim();
const weaverPublicBaseUrl =
  cleanSheetWhitespace(process.env.WEAVER_PUBLIC_BASE_URL) ||
  "https://weaver.buttonpoetry.com";
const fallbackReviewQueueIncludeTitles = [
  "A Choir of Honest Killers",
  "unreliable narrator",
  "Coin Laundry at Midnight",
  "DON’T BE AFRAID TO BE BAD: A Big Book of Button Poetry Writing Prompts",
  "Flee",
  "Living at Baggage Claim",
  "My Dear Cult Leader",
  "Pink Elephant",
  "Roads",
  "Stunt Water: The Work of Buddy Wakefield",
  "Tooth Gaps in the Archives",
  "good luck in the real world",
  "without the frills"
];
const PRIORITY_VIDEO_SETS = new Map([
  ["bpl-charm-city-2026", { id: "bpl-charm-city-2026", label: "BPL Charm City 2026", folderId: "1dj6yrZTR8YUMjqw-QPoEMLCgmgjGCBit" }],
  ["mn-writers-respond-loft", { id: "mn-writers-respond-loft", label: "MN Writers Respond @ The Loft", folderId: "1eKj0DFq1Qflks0LDtqhZX7iCinl9O0ib" }],
  ["mpmu-2026-finals", { id: "mpmu-2026-finals", label: "MPMU 2026 Finals", folderId: "1zaFfA8AodYcvzg1fB32g7vBvjzUvN2vk" }],
  ["ollie-schminkey-action-cam", { id: "ollie-schminkey-action-cam", label: "Ollie Schminkey - Action Cam", folderId: "1ATxYkZP4tlgoaXzbbrSJsC_XeU0pGIJ_" }],
  ["pages-matam-san-diego-2026-labc", {
    id: "pages-matam-san-diego-2026-labc",
    label: "PAGES Matam in San Diego - 2026",
    eventName: "PAGES Matam in San Diego - 2026",
    folderId: "1thHVjqRxU1xsrm9sCNdnOQ26Ndx84g-d",
    bookTitle: "Living at Baggage Claim",
    releaseCatalog: "Fall 2026",
    requireUsageApprovalEvidence: true,
    includeFileIds: [
      "14NdOdzkV1F4dScR2QYk8k20WTAlyJF2g",
      "1eoqefV0zfkzR9fEZ8Zr4HFY5rsGVw-FA",
      "1Te0zeh7tmd820BBoUw2HOcDCbkBMjGwH",
      "1MwOqcF4HWhB2ukcs58mzbbRU2xunipTO"
    ]
  }],
  ["publishers-poetry-slam-2026-camera-y", {
    id: "publishers-poetry-slam-2026-camera-y",
    label: "Publisher's Poetry Slam 2026 - Camera Y",
    eventName: "Publisher's Poetry Slam 2026",
    sourceEventLabel: "Publisher's Poetry Slam 2026",
    folderId: "1D5gKXfvHPIOdyQCaV6yOoA4K8_IClzFs",
    excludeNoPoem: true,
    releaseConfirmedFileIds: [
      "1UySxYK-AB0pXsV9LcIb2wBbEcOx2Zg8m",
      "1cd_ZK-RSbjTqD41fdmRjoRmURfZlmuZq"
    ]
  }]
]);

const PRIORITY_VIDEO_NO_POEM_PATTERN = /\bno\s+poem\b/i;
const PRIORITY_VIDEO_RELEASE_MARKER_PATTERN = /\bno\s+video\s+release\b|\bopt\s*out\b/i;
const VIDEO_CURATION_SCORE_BY_RATING = Object.freeze({
  dislike: 2.5,
  meh: 5,
  like: 7.5,
  moved_me: 10
});
const VIDEO_CURATION_CANDIDATE_THRESHOLD = 7;

function getPriorityVideoReleaseStatus(fileName, set = null, fileId = "", connections = []) {
  return videoPublicationRestriction(fileName, set || {}, cleanSheetWhitespace(fileId), connections);
}

const contentTypes = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".svg": "image/svg+xml"
};
const SHEET_SOURCE_CONFIG = {
  startRow: 2,
  columnMap: {
    recordId: 25,
    author: 26,
    title: 27,
    excerpt: 28,
    bookTitle: 29,
    exclude: 30,
    duplicateGroupId: 32,
    exactPullCount: 34,
    approved: 35,
    statusIndicator: 36,
    quoteCreatedQc: 37,
    correctionNote: 46,
    validationStatus: 47,
    validationCanonicalBook: 48,
    validationCanonicalAuthor: 49,
    validationMatchedPoemTitle: 50,
    validationGlobalMatchBook: 51,
    validationGlobalMatchAuthor: 52,
    validationGlobalMatchPoem: 53,
    validationValidatedAt: 54,
    excerptReviewDecision: 55,
    useForInt: 56,
    correctedAuthor: 57,
    correctedTitle: 58,
    correctedBookTitle: 59,
    correctedExcerpt: 60,
    validationPrimarySourceFormat: 61,
    excerptPoetryPleaseStatus: 62,
    excerptPoetryPleaseUpdatedAt: 63,
    excerptPoetryPleaseNote: 64,
    poemKey: 65
  }
};
const PIG_COMPLETION_COLUMNS = {
  completionId: 1,
  requestId: 2,
  author: 3,
  poemTitle: 4,
  bookTitle: 5,
  quoteText: 6,
  assetUrl: 7,
  assetPreviewUrl: 8,
  sourceRecordId: 9,
  sourceSheetRow: 10,
  productionNotes: 11,
  completedAt: 12,
  qcDecision: 13,
  qcNote: 14,
  qcUpdatedAt: 15,
  sourceTool: 16,
  poetryPleaseStatus: 17,
  poetryPleaseUpdatedAt: 18,
  poetryPleaseNote: 19,
  excerptEntryId: 20,
  poemKey: 21
};
const QUEUE_CACHE_TTL_MS = 5000;
const queueSnapshotCache = new Map();
const SOURCE_SHEET_CACHE_KEY = "source-sheet-values";
const ADMIN_MUTATION_PATHS = new Set([
  "/api/excerpts/handoffs/reconcile",
  "/api/excerpts/handoffs/retry",
  "/api/excerpts/handoffs/backfill-approved",
  "/api/graphics/folder-import/apply",
  "/api/graphics/handoffs/retry",
  "/api/graphics/links",
  "/api/graphics/rework-request",
  "/api/repair-requests/reconcile",
  "/api/repair-requests/sync",
  "/api/save-graphics-qc",
  "/api/save-review-single",
  "/api/save-reviews",
  "/api/admin/review-assignments/preview",
  "/api/admin/review-assignments/commit",
  "/api/admin/review-assignments/send-unsent",
  "/api/admin/video-pipeline/run",
  "/api/admin/video-media-links", "/api/admin/video-media-scope", "/api/admin/video-media-resolutions",
  "/api/admin/video-curation-gates",
  "/api/admin/video-curation-gates/handoff",
  "/api/admin/video-curation-gates/context",
  "/api/admin/video-curation-gates/identity",
  "/api/admin/video-curation-gates/receipt"
]);

function isAdministrativeMutationRequest(req, url) {
  if (!["POST", "PATCH", "PUT", "DELETE"].includes(req.method || "")) return false;
  if (ADMIN_MUTATION_PATHS.has(url.pathname)) return true;
  if (url.pathname === "/api/graphics/stalled-pig-recovery" && req.method === "POST") return true;
  return /^\/api\/repair-requests\/[^/]+\/retry-status$/.test(url.pathname);
}

function isPoetryPleaseNotification(req) {
  const supplied = req.headers["x-api-key"];
  if (!poetryPleaseApiKey || typeof supplied !== "string") return false;
  const expectedHash = createHash("sha256").update(poetryPleaseApiKey).digest();
  const suppliedHash = createHash("sha256").update(supplied).digest();
  return timingSafeEqual(expectedHash, suppliedHash);
}

function adminAuthError(message, statusCode = 401) {
  const error = new Error(message);
  error.statusCode = statusCode;
  return error;
}

async function verifyAdministrativeCaller(req) {
  const authorization = String(req.headers.authorization || "").trim();
  const match = authorization.match(/^Bearer\s+(.+)$/i);
  if (!match) {
    throw adminAuthError("administrator_authentication_required");
  }

  const accessToken = match[1].trim();
  const cacheKey = createHash("sha256").update(accessToken).digest("hex");
  const cached = adminTokenCache.get(cacheKey);
  if (cached?.expiresAt > Date.now()) {
    return cached.principal;
  }

  const tokenInfoUrl = new URL("https://oauth2.googleapis.com/tokeninfo");
  tokenInfoUrl.searchParams.set("access_token", accessToken);
  const response = await fetch(tokenInfoUrl, {
    headers: { Accept: "application/json" }
  });
  const tokenInfo = await response.json().catch(() => ({}));
  if (!response.ok || tokenInfo.error) {
    throw adminAuthError("administrator_token_invalid");
  }

  const tokenAudiences = [
    tokenInfo.audience,
    tokenInfo.aud,
    tokenInfo.issued_to
  ].map(cleanSheetWhitespace).filter(Boolean);
  if (!tokenAudiences.includes(defaultGoogleOAuthClientId)) {
    throw adminAuthError("administrator_token_wrong_audience");
  }

  const userInfoResponse = await fetch("https://openidconnect.googleapis.com/v1/userinfo", {
    headers: {
      Accept: "application/json",
      Authorization: `Bearer ${accessToken}`
    }
  });
  const userInfo = userInfoResponse.ok
    ? await userInfoResponse.json().catch(() => ({}))
    : {};
  const email = cleanSheetWhitespace(userInfo.email || tokenInfo.email).toLowerCase();
  const emailVerified = [
    userInfo.email_verified,
    tokenInfo.email_verified,
    tokenInfo.verified_email
  ].some(value => value === true || value === "true");
  if (!email) {
    throw adminAuthError("administrator_email_missing", 403);
  }
  if (!emailVerified) {
    throw adminAuthError("administrator_verified_email_required", 403);
  }
  const domain = email.includes("@") ? email.split("@").pop() : "";
  if (!weaverAdminEmails.has(email) && !weaverAdminEmailDomains.has(domain)) {
    throw adminAuthError("administrator_access_denied", 403);
  }

  const principal = {
    email,
    subject: cleanSheetWhitespace(userInfo.sub || tokenInfo.user_id || tokenInfo.sub),
    audience: defaultGoogleOAuthClientId
  };
  const expiresInSeconds = Math.max(1, Number(tokenInfo.expires_in || 60));
  adminTokenCache.set(cacheKey, {
    principal,
    expiresAt: Date.now() + Math.min(expiresInSeconds * 1000, 5 * 60 * 1000)
  });
  return principal;
}

async function getCachedQueueSnapshot(key, loader, ttlMs = QUEUE_CACHE_TTL_MS) {
  const now = Date.now();
  const current = queueSnapshotCache.get(key);
  if (current && current.expiresAt > now) {
    return current.value;
  }
  if (current?.promise) {
    return current.promise;
  }

  queueSnapshotCache.set(key, {
    value: current?.value,
    expiresAt: current?.expiresAt || 0,
    promise: null
  });
  const entry = queueSnapshotCache.get(key);
  entry.promise = Promise.resolve()
    .then(loader)
    .then(value => {
      if (queueSnapshotCache.get(key) === entry) {
        queueSnapshotCache.set(key, {
          value,
          expiresAt: Date.now() + ttlMs,
          promise: null
        });
      }
      return value;
    })
    .catch(error => {
      if (queueSnapshotCache.get(key) === entry) {
        queueSnapshotCache.delete(key);
      }
      throw error;
    });
  return entry.promise;
}

function invalidateQueueSnapshots() {
  queueSnapshotCache.clear();
}

async function getSourceSheetValuesCached() {
  await ensureExcerptPoetryPleaseColumnsServer();
  const range = `'${sourceSheetName.replace(/'/g, "''")}'!A2:BM`;
  return getCachedQueueSnapshot(SOURCE_SHEET_CACHE_KEY, () => fetchSheetValuesServer(range));
}
const PIG_COMPLETION_HEADERS = [[
  "completion_id",
  "request_id",
  "author",
  "poem_title",
  "book_title",
  "quote_text",
  "asset_url",
  "asset_preview_url",
  "source_record_id",
  "source_sheet_row",
  "production_notes",
  "completed_at",
  "graphic_qc_decision",
  "graphic_qc_note",
  "graphic_qc_updated_at",
  "source_tool",
  "poetry_please_handoff_status",
  "poetry_please_handoff_updated_at",
  "poetry_please_handoff_note",
  "excerpt_entry_id",
  "poem_key"
]];
const GRAPHICS_QC_REJECT_REASON_LABELS = new Map([
  ["mismatched_graphic", "Mismatched graphic"],
  ["correct_and_recreate", "Correct and recreate"],
  ["final_reject", "Final reject"]
]);

function cleanSheetWhitespace(text) {
  return String(text || "").replace(/\s+/g, " ").trim();
}

function slugToken(text) {
  return cleanSheetWhitespace(text)
    .normalize("NFKD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/['’]/g, "")
    .replace(/[^A-Za-z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "")
    .toUpperCase();
}

function normalizeExcerptTransferText(text) {
  return String(text || "").replace(/\r\n?/g, "\n").trim();
}

function canonicalFullPoemSourceRecordId(record) {
  const bookShortener = cleanSheetWhitespace(record?.bookShortener);
  const poemTitle = cleanSheetWhitespace(record?.poemTitle || record?.title);
  if (!bookShortener || !poemTitle) return "";
  return `${slugToken(bookShortener)}-FP-${slugToken(poemTitle)}`;
}

function normalizeExcerptContentType(value) {
  const cleaned = cleanSheetWhitespace(value).toUpperCase();
  if (cleaned === "FP" || cleaned === "FULL POEM") return "FP";
  if (
    cleaned === "FPI"
    || cleaned === "FULL POEM IMAGE"
    || cleaned === "FULL POEM IMAGE-BACKED"
    || cleaned === "FULL POEM IMAGE BACKED"
  ) return "FPI";
  return "EXC";
}

function normalizeCurationRating(value) {
  const normalized = cleanSheetWhitespace(value).toLowerCase().replace(/[\s-]+/g, "_");
  return ["dislike", "meh", "like", "moved_me"].includes(normalized) ? normalized : "";
}

function normalizeOptionalCurationScore(value) {
  if (value === null || value === undefined || String(value).trim() === "") return null;
  const score = Number(value);
  return Number.isFinite(score) && score >= 0 && score <= 10 ? score : null;
}

function normalizePoetryPleaseContentType(value, fallback = "EXC") {
  const cleaned = cleanSheetWhitespace(value).toUpperCase();
  if (cleaned === "QI" || cleaned === "QUOTE IMAGE") return "QI";
  if (cleaned === "FP" || cleaned === "FULL POEM") return "FP";
  if (
    cleaned === "FPI"
    || cleaned === "FULL POEM IMAGE"
    || cleaned === "FULL POEM IMAGE-BACKED"
    || cleaned === "FULL POEM IMAGE BACKED"
  ) return "FPI";
  return fallback;
}

function inferPoetryPleaseContentType(record, fallback = "QI") {
  const explicitType = normalizePoetryPleaseContentType(record?.contentType || record?.imageType, fallback);
  const ids = [
    record?.graphicsRequestId,
    record?.sourceRequestId,
    record?.sourceRecordId,
    record?.recordId
  ].map(cleanSheetWhitespace);
  if (explicitType === "QI" && ids.some(id => /(^|[-:])FP[-:]/i.test(id))) {
    return "FPI";
  }
  return explicitType;
}

function parseIntakeMetadataFromNotes(text) {
  const noteText = String(text || "");
  const result = {
    releaseCatalog: "",
    bookShortener: "",
    contentType: "",
    socialMediaHandle: "",
    sourceEvent: "",
    curationRating: "",
    curationLegacyScore: null,
    curationNotes: "",
    sourceVideoUrl: ""
  };
  noteText.split(/\r?\n/).forEach(line => {
    const match = line.match(/^\s*([^:]+):\s*(.+?)\s*$/);
    if (!match) return;
    const label = cleanSheetWhitespace(match[1]).toLowerCase();
    const value = cleanSheetWhitespace(match[2]);
    if (!value) return;
    if (label === "release catalog" || label === "catalog") {
      result.releaseCatalog = value;
    } else if (label === "book shortener" || label === "shortener") {
      result.bookShortener = value;
    } else if (label === "content type" || label === "type") {
      result.contentType = normalizeExcerptContentType(value);
    } else if (label === "project/event" || label === "source event" || label === "event") {
      result.sourceEvent = value;
    } else if (label === "curation rating") {
      result.curationRating = normalizeCurationRating(value);
    } else if (label === "curation legacy score" || label === "curation score") {
      result.curationLegacyScore = normalizeOptionalCurationScore(value);
    } else if (label === "curation notes") {
      result.curationNotes = value;
    } else if (label === "source video url") {
      result.sourceVideoUrl = value;
    } else if (
      label === "instagram handle"
      || label === "ig handle"
      || label === "social media handle"
      || label === "instagram"
      || label === "handle"
    ) {
      result.socialMediaHandle = value;
    }
  });
  return result;
}

function decodeUnicodeEscapes(text) {
  return String(text || "").replace(/\\u([0-9a-fA-F]{4})/g, (_match, hex) => {
    try {
      return String.fromCharCode(parseInt(hex, 16));
    } catch {
      return "";
    }
  });
}

function decodeHtmlEntities(text) {
  return String(text || "")
    .replace(/&amp;/g, "&")
    .replace(/&#39;/g, "'")
    .replace(/&quot;/g, "\"")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">");
}

function decodeJsString(text) {
  return decodeHtmlEntities(
    decodeUnicodeEscapes(String(text || ""))
      .replace(/\\"/g, "\"")
      .replace(/\\\\/g, "\\")
  );
}

function stripHtmlTags(text) {
  return String(text || "").replace(/<[^>]+>/g, " ");
}

function normalizeVideoPlaylistLabel(text) {
  return decodeHtmlEntities(decodeUnicodeEscapes(String(text || "")))
    .replace(/\s+/g, " ")
    .trim();
}

function derivePlaylistEventName(formTitle) {
  const cleaned = normalizeVideoPlaylistLabel(formTitle);
  return cleaned
    .replace(/^Curation Form\s*-?\s*/i, "")
    .replace(/^Vertical Versions\s*-?\s*/i, "")
    .trim();
}

function parseVideoQuestionLabel(labelText) {
  const cleaned = normalizeVideoPlaylistLabel(labelText);
  if (!cleaned.includes("[Vertical Version]")) return null;
  const versionIndex = cleaned.indexOf("[Vertical Version]");
  const labelStart = versionIndex >= 0 ? versionIndex + "[Vertical Version]".length : 0;
  const movIndex = cleaned.indexOf(".mov");
  if (movIndex < 0) return null;
  const coreLabel = normalizeVideoPlaylistLabel(cleaned.slice(labelStart, movIndex));
  const separatorIndex = coreLabel.indexOf(" - ");
  if (separatorIndex < 0) return null;
  const author = normalizeVideoPlaylistLabel(coreLabel.slice(0, separatorIndex));
  const poemTitle = normalizeVideoPlaylistLabel(coreLabel.slice(separatorIndex + 3));
  const videoUrlMatch = cleaned.match(/https:\/\/drive\.google\.com\/file\/d\/[A-Za-z0-9_-]+\/view\?usp=drivesdk/i);
  const videoUrl = String(videoUrlMatch?.[0] || "").trim();
  if (!author || !poemTitle || !videoUrl) return null;
  return { author, poemTitle, videoUrl };
}

function extractGoogleFormResponseUrl(html) {
  const formIdMatch = String(html || "").match(/"e\/1FAIpQL[^"]+"/);
  if (!formIdMatch?.[0]) return "";
  const formId = formIdMatch[0].slice(1, -1);
  return `https://docs.google.com/forms/d/${formId}/formResponse`;
}

function parseVideoPlaylistItemsFromFormHtml(html, sourceUrl) {
  const decodedHtml = decodeUnicodeEscapes(String(html || ""));
  const titleMatch = String(html || "").match(/<title>([^<]+)<\/title>/i);
  const formTitle = normalizeVideoPlaylistLabel(titleMatch?.[1] || "");
  const eventName = derivePlaylistEventName(formTitle);
  const formResponseUrl = extractGoogleFormResponseUrl(html);
  const items = [];
  const seen = new Set();
  const questionRecords = [];
  const normalizedQuestionSource = decodeHtmlEntities(decodedHtml);
  const questionPattern = /\[(\d+),"((?:[^"\\]|\\.)*)",(?:null|"((?:[^"\\]|\\.)*)"),([01]),\[\[(\d+)(?:,[^\]]*)?\]\]/g;
  let questionMatch;
  while ((questionMatch = questionPattern.exec(normalizedQuestionSource))) {
    questionRecords.push({
      questionId: cleanSheetWhitespace(questionMatch[1]),
      label: normalizeVideoPlaylistLabel(stripHtmlTags(decodeJsString(questionMatch[2] || ""))),
      required: questionMatch[4] === "0",
      entryId: cleanSheetWhitespace(questionMatch[5])
    });
  }

  const byCompositeKey = new Map();
  for (let index = 0; index < questionRecords.length; index += 1) {
    const record = questionRecords[index];
    if (!record.label.includes("[Vertical Version]")) continue;
    const noteRecord = questionRecords[index + 1];
    const parsed = parseVideoQuestionLabel(record.label);
    if (!parsed) continue;
    const compositeKey = `${parsed.author}||${parsed.poemTitle}||${parsed.videoUrl}`;
    byCompositeKey.set(compositeKey, {
      scoreEntryId: record.entryId,
      notesEntryId: noteRecord?.label?.startsWith("Additional Notes - ") ? noteRecord.entryId : "",
      formResponseUrl
    });
  }
  const spanPattern = /<span class="M7eMe">([\s\S]*?)<\/span>/g;
  let match;
  while ((match = spanPattern.exec(decodedHtml))) {
    const spanText = normalizeVideoPlaylistLabel(stripHtmlTags(match[1] || ""));
    if (!spanText.includes("[Vertical Version]") || !spanText.includes("drive.google.com/file/d/")) {
      continue;
    }
    const versionIndex = spanText.indexOf("[Vertical Version]");
    const labelStart = versionIndex >= 0 ? versionIndex + "[Vertical Version]".length : 0;
    const movIndex = spanText.indexOf(".mov");
    if (movIndex < 0) continue;
    const label = normalizeVideoPlaylistLabel(spanText.slice(labelStart, movIndex));
    const videoUrlMatch = spanText.match(/https:\/\/drive\.google\.com\/file\/d\/[A-Za-z0-9_-]+\/view\?usp=drivesdk/i);
    const videoUrl = String(videoUrlMatch?.[0] || "").trim();
    if (!label || !videoUrl) continue;
    const separatorIndex = label.indexOf(" - ");
    if (separatorIndex < 0) continue;
    const author = normalizeVideoPlaylistLabel(label.slice(0, separatorIndex));
    const poemTitle = normalizeVideoPlaylistLabel(label.slice(separatorIndex + 3));
    if (!author || !poemTitle) continue;
    const responseMeta = byCompositeKey.get(`${author}||${poemTitle}||${videoUrl}`) || {};
    const key = `${author}||${poemTitle}||${videoUrl}`;
    if (seen.has(key)) continue;
    seen.add(key);
    items.push({
      author,
      poemTitle,
      videoUrl,
      eventName,
      formResponseUrl: responseMeta.formResponseUrl || formResponseUrl,
      scoreEntryId: responseMeta.scoreEntryId || "",
      notesEntryId: responseMeta.notesEntryId || ""
    });
  }
  return {
    ok: true,
    sourceUrl,
    formTitle,
    eventName,
    formResponseUrl,
    count: items.length,
    items
  };
}

function validateVideoPlaylistScore(scoreText) {
  const raw = String(scoreText || "").trim();
  if (!raw) {
    throw new Error("Curation score is required.");
  }
  const score = Number(raw);
  if (!Number.isFinite(score) || score < 0 || score > 10) {
    throw new Error("Curation score must be a number between 0 and 10.");
  }
  return raw;
}

async function submitVideoPlaylistScore(payload) {
  const formResponseUrl = String(payload?.formResponseUrl || "").trim();
  const scoreEntryId = cleanSheetWhitespace(payload?.scoreEntryId);
  const notesEntryId = cleanSheetWhitespace(payload?.notesEntryId);
  const score = validateVideoPlaylistScore(payload?.score);
  const notes = String(payload?.notes || "").trim();
  if (!formResponseUrl || !scoreEntryId) {
    throw new Error("Missing playlist scoring metadata.");
  }
  const formData = new URLSearchParams();
  formData.set(`entry.${scoreEntryId}`, score);
  if (notesEntryId && notes) {
    formData.set(`entry.${notesEntryId}`, notes);
  }
  formData.set("fvv", "1");
  formData.set("pageHistory", "0");
  const response = await fetch(formResponseUrl, {
    method: "POST",
    headers: {
      "Content-Type": "application/x-www-form-urlencoded;charset=UTF-8",
      "User-Agent": "Weaver video playlist scorer"
    },
    body: formData.toString(),
    redirect: "manual"
  });
  if (!(response.status >= 200 && response.status < 400)) {
    throw new Error(`Form score submit failed with ${response.status}.`);
  }
  return {
    ok: true,
    formResponseUrl,
    scoreEntryId,
    notesEntryId,
    score,
    notes
  };
}

async function loadVideoPlaylistFromFormUrl(formUrl) {
  const sourceUrl = String(formUrl || "").trim();
  if (!sourceUrl) {
    throw new Error("formUrl is required.");
  }
  let parsedUrl;
  try {
    parsedUrl = new URL(sourceUrl);
  } catch {
    throw new Error("Invalid form URL.");
  }
  const allowedHost = /(^|\.)forms\.gle$|(^|\.)docs\.google\.com$/i.test(parsedUrl.hostname);
  if (!allowedHost) {
    throw new Error("Only Google Form URLs are supported.");
  }
  const response = await fetch(sourceUrl, {
    redirect: "follow",
    headers: {
      "User-Agent": "Weaver video playlist loader"
    }
  });
  if (!response.ok) {
    throw new Error(`Form fetch failed with ${response.status}.`);
  }
  const html = await response.text();
  const result = parseVideoPlaylistItemsFromFormHtml(html, sourceUrl);
  if (!result.items.length) {
    throw new Error("No playable video entries were found in that form.");
  }
  return result;
}

function getBookBaseTitle(text) {
  const cleanedTitle = cleanSheetWhitespace(text);
  if (!cleanedTitle) return "";

  if (cleanedTitle.includes(":")) {
    const colonBase = cleanedTitle.split(/\s*:\s*/, 1)[0]?.trim() || "";
    if (colonBase) {
      return colonBase;
    }
  }

  const editionMatch = cleanedTitle.match(/^(.*?)\s*-\s*(limited edition|special edition|re-?release)$/i);
  if (editionMatch?.[1]) {
    return cleanSheetWhitespace(editionMatch[1]);
  }

  const parenEditionMatch = cleanedTitle.match(/^(.*?)\s*\((limited edition|special edition|re-?release)\)$/i);
  if (parenEditionMatch?.[1]) {
    return cleanSheetWhitespace(parenEditionMatch[1]);
  }

  return cleanedTitle;
}

function normalizeBookKey(text) {
  return getBookBaseTitle(text).toLowerCase();
}

const CONTRIBUTOR_INVITES = [
  {
    email: "samvancook@gmail.com",
    role: "contributor",
    allowedBooks: ["without the frills"]
  },
  {
    email: "gigibellag@gmail.com",
    role: "contributor",
    allowedBooks: ["without the frills"]
  }
];

function getContributorInviteByEmail(email) {
  const cleanedEmail = cleanSheetWhitespace(email).toLowerCase();
  if (!cleanedEmail) return null;
  return CONTRIBUTOR_INVITES.find(invite => invite.email.toLowerCase() === cleanedEmail) || null;
}

function assertContributorIntakeAccess(payload = {}) {
  const invite = getContributorInviteByEmail(payload.email);
  if (!invite) {
    return;
  }

  const mode = cleanSheetWhitespace(payload.mode).toLowerCase();
  if (mode !== "book") {
    throw new Error("This contributor invite is limited to book excerpt gathering only.");
  }

  const allowedBooks = Array.isArray(invite.allowedBooks) ? invite.allowedBooks : [];
  const allowedBookKeys = new Set(allowedBooks.map(normalizeBookKey).filter(Boolean));
  const submittedBookKey = normalizeBookKey(payload.bookTitle);
  if (!submittedBookKey || !allowedBookKeys.has(submittedBookKey)) {
    throw new Error(`This contributor invite is limited to: ${allowedBooks.join(", ")}.`);
  }
}

function buildReviewQueueIncludeSetFromBooks(books = []) {
  return new Set(
    books
      .filter(book => cleanSheetWhitespace(book?.releaseCatalog) && cleanSheetWhitespace(book?.bookShortener))
      .map(book => normalizeBookKey(book.title))
      .filter(Boolean)
  );
}

async function getReleaseCatalogQueueBooks() {
  const books = await getPublishingOrderBooks();
  return books.filter(book => cleanSheetWhitespace(book?.releaseCatalog) && cleanSheetWhitespace(book?.bookShortener));
}

async function getReviewQueueIncludeSet() {
  try {
    return buildReviewQueueIncludeSetFromBooks(await getReleaseCatalogQueueBooks());
  } catch {
    return new Set(fallbackReviewQueueIncludeTitles.map(normalizeBookKey).filter(Boolean));
  }
}

async function getReviewQueueIncludeTitles() {
  try {
    return (await getReleaseCatalogQueueBooks()).map(book => book.title);
  } catch {
    return fallbackReviewQueueIncludeTitles;
  }
}

async function getReleaseCatalogMetadata() {
  try {
    const books = await getReleaseCatalogQueueBooks();
    const sortReleaseCatalogOptions = (left, right) => {
      const parseCatalog = value => {
        const cleaned = cleanSheetWhitespace(value);
        const match = cleaned.match(/^(Spring|Fall)\s+(\d{4})$/i);
        if (match) {
          return {
            raw: cleaned,
            recognized: true,
            seasonRank: match[1].toLowerCase() === "fall" ? 2 : 1,
            year: Number(match[2])
          };
        }
        return {
          raw: cleaned,
          recognized: false,
          seasonRank: 0,
          year: -Infinity
        };
      };

      const a = parseCatalog(left);
      const b = parseCatalog(right);
      if (a.recognized && b.recognized) {
        if (a.year !== b.year) return b.year - a.year;
        if (a.seasonRank !== b.seasonRank) return b.seasonRank - a.seasonRank;
        return a.raw.localeCompare(b.raw);
      }
      if (a.recognized) return -1;
      if (b.recognized) return 1;
      return a.raw.localeCompare(b.raw);
    };

    const releaseCatalogOptions = Array.from(new Set(
      books.map(book => cleanSheetWhitespace(book.releaseCatalog)).filter(Boolean)
    )).sort(sortReleaseCatalogOptions);
    const releaseCatalogByTitle = {};
    books.forEach(book => {
      const key = normalizeBookKey(book.title);
      if (!key) return;
      releaseCatalogByTitle[key] = cleanSheetWhitespace(book.releaseCatalog);
    });
    return { releaseCatalogOptions, releaseCatalogByTitle };
  } catch {
    return { releaseCatalogOptions: [], releaseCatalogByTitle: {} };
  }
}

function resolvePublishingBookMeta(bookTitle = "", canonicalBookTitle = "") {
  const rawTitles = [bookTitle, canonicalBookTitle].filter(Boolean);
  const keys = new Set();
  rawTitles.forEach(title => {
    const cleaned = cleanSheetWhitespace(title);
    const normalized = normalizeBookKey(cleaned);
    if (normalized) {
      keys.add(normalized);
    }
    if (cleaned.includes(":")) {
      const baseTitle = cleanSheetWhitespace(cleaned.split(/\s*:\s*/, 1)[0] || "");
      const baseKey = normalizeBookKey(baseTitle);
      if (baseKey) {
        keys.add(baseKey);
      }
    }
  });
  for (const key of keys) {
    const match = publishingBooksCache?.get(key);
    if (match) {
      return match;
    }
  }
  if (keys.has(normalizeBookKey("Tooth Gaps in the Archives"))) {
    return {
      title: "Tooth Gaps in the Archives",
      releaseCatalog: "Fall 2026",
      bookShortener: "TGIT"
    };
  }
  return null;
}

function canonicalizeKnownAuthorName(value, { bookTitle = "" } = {}) {
  const cleaned = cleanSheetWhitespace(value)
    .replace(/[’‘]/g, "'")
    .replace(/[“”]/g, "\"");
  const normalizedAuthor = cleaned
    .normalize("NFKD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/[.,()]/g, "")
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();
  const normalizedBook = normalizeBookKey(bookTitle);

  if (normalizedBook.startsWith("poetry by chance")) {
    return "Taylor Mali";
  }
  if (normalizedBook === "tooth gaps in the archives" && !cleaned) {
    return "Francis Dylan Waguespack";
  }
  if (normalizedBook === "tooth gaps in the archives" && normalizedAuthor.startsWith("francis")) {
    return "Francis Dylan Waguespack";
  }

  return cleaned;
}

function buildWeaverGraphicsRequestId({ recordId = "", author = "", poemTitle = "", bookTitle = "", quoteText = "" } = {}) {
  const stable = cleanSheetWhitespace(recordId);
  if (stable && !/^(?:weaver:)?row-\d+$/i.test(stable)) {
    return stable.startsWith("weaver:") ? stable : `weaver:${stable}`;
  }

  const excerptHash = createHash("sha256")
    .update([
      cleanSheetWhitespace(bookTitle).toLowerCase(),
      cleanSheetWhitespace(author).toLowerCase(),
      cleanSheetWhitespace(poemTitle).toLowerCase(),
      cleanSheetWhitespace(quoteText).toLowerCase()
    ].join("\n"))
    .digest("hex")
    .slice(0, 32);
  return `weaver:qi:${excerptHash}`;
}

function buildPigCompletionId(completion = {}) {
  const explicit = cleanSheetWhitespace(completion.completionId || completion.id);
  if (explicit) return explicit;

  const requestId = cleanSheetWhitespace(completion.requestId);
  if (requestId) {
    return `pig-${requestId}`;
  }

  return `pig-${createHash("sha1")
    .update(JSON.stringify({
      author: cleanSheetWhitespace(completion.author).toLowerCase(),
      poemTitle: cleanSheetWhitespace(completion.poemTitle).toLowerCase(),
      bookTitle: cleanSheetWhitespace(completion.bookTitle).toLowerCase(),
      quoteText: String(completion.quoteText || "").replace(/\r\n/g, "\n").trim(),
      assetUrl: cleanSheetWhitespace(completion.assetUrl || completion.assetLinkUrl || completion.driveUrl),
      completedAt: cleanSheetWhitespace(completion.completedAt)
    }))
    .digest("hex")
    .slice(0, 16)}`;
}

function buildGraphicsLookupKey({ author = "", poemTitle = "", bookTitle = "", quoteText = "" } = {}) {
  return [
    cleanSheetWhitespace(author).toLowerCase(),
    cleanSheetWhitespace(poemTitle).toLowerCase(),
    cleanSheetWhitespace(bookTitle).toLowerCase(),
    String(quoteText || "").replace(/\r\n/g, "\n").trim()
  ].join("||");
}

function normalizeDriveMatchText(value) {
  return String(value || "")
    .normalize("NFKD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/&/g, " and ")
    .replace(/[’‘]/g, "'")
    .replace(/[“”]/g, "\"")
    .replace(/[^a-zA-Z0-9]+/g, " ")
    .toLowerCase()
    .replace(/\s+/g, " ")
    .trim();
}

function stripFileExtension(name) {
  return String(name || "").replace(/\.[a-z0-9]{2,5}$/i, "").trim();
}

function buildDriveFolderImportCompletionId(fileId) {
  const cleaned = cleanSheetWhitespace(fileId);
  return cleaned ? `drive-folder-${cleaned}` : "";
}

function extractGoogleDriveFolderId(input) {
  const raw = cleanSheetWhitespace(input);
  if (!raw) {
    return "";
  }

  const directFolderMatch = raw.match(/\/folders\/([a-zA-Z0-9_-]+)/);
  if (directFolderMatch) {
    return directFolderMatch[1];
  }

  const idQueryMatch = raw.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (idQueryMatch) {
    return idQueryMatch[1];
  }

  if (/^[a-zA-Z0-9_-]{20,}$/.test(raw)) {
    return raw;
  }

  return "";
}

function extractGoogleDriveFileId(input) {
  const raw = cleanSheetWhitespace(input).replace(/[.,;:!?]+$/, "");
  if (!raw) {
    return "";
  }

  const filePathMatch = raw.match(/\/file\/d\/([a-zA-Z0-9_-]+)/);
  if (filePathMatch) {
    return filePathMatch[1];
  }

  const ucIdMatch = raw.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (ucIdMatch && !raw.includes("/folders/")) {
    return ucIdMatch[1];
  }

  return "";
}

function buildDriveImportBookVariants(bookTitle) {
  const variants = new Set();
  const cleaned = cleanSheetWhitespace(bookTitle);
  const normalized = normalizeDriveMatchText(cleaned);
  if (normalized) {
    variants.add(normalized);
  }
  const beforeColon = cleaned.split(":")[0] || "";
  const normalizedBeforeColon = normalizeDriveMatchText(beforeColon);
  if (normalizedBeforeColon) {
    variants.add(normalizedBeforeColon);
  }
  return Array.from(variants).filter(Boolean);
}

function buildDriveImportAuthorVariants(author) {
  const variants = new Set();
  const cleaned = cleanSheetWhitespace(author);
  const normalized = normalizeDriveMatchText(cleaned);
  if (normalized) {
    variants.add(normalized);
  }
  const parts = normalized.split(" ").filter(Boolean);
  if (parts.length) {
    variants.add(parts[parts.length - 1]);
  }
  return Array.from(variants).filter(Boolean);
}

function buildDriveImportShortenerVariants(shortener) {
  const cleaned = cleanSheetWhitespace(shortener);
  if (!cleaned) {
    return [];
  }
  const baseVariants = [
    normalizeDriveMatchText(cleaned),
    normalizeDriveMatchText(cleaned.replace(/[^a-zA-Z0-9]/g, ""))
  ].filter(Boolean);
  const allVariants = new Set(baseVariants);
  baseVariants.forEach(variant => {
    if (variant.length < 4) return;
    for (let index = 0; index < variant.length; index += 1) {
      const oneCharDropped = variant.slice(0, index) + variant.slice(index + 1);
      if (oneCharDropped.length >= 3) {
        allVariants.add(oneCharDropped);
      }
    }
  });
  return Array.from(allVariants);
}

async function loadDriveImportBookMetadata() {
  let publishingBooks = [];
  let catalogBooks = [];

  try {
    publishingBooks = await getPublishingOrderBooks();
  } catch (_error) {
    publishingBooks = [];
  }

  try {
    const catalogResult = await runIntakeCatalogLookup({ action: "books" });
    catalogBooks = Array.isArray(catalogResult?.books) ? catalogResult.books : [];
  } catch (_error) {
    catalogBooks = [];
  }

  const shortenerByBookKey = new Map();
  const sourceCatalogByBookKey = new Map();

  publishingBooks.forEach(book => {
    const key = normalizeBookKey(book.title);
    if (!key) return;
    if (book.bookShortener) {
      shortenerByBookKey.set(key, cleanSheetWhitespace(book.bookShortener));
    }
    sourceCatalogByBookKey.set(key, {
      releaseCatalog: cleanSheetWhitespace(book.releaseCatalog),
      bookShortener: cleanSheetWhitespace(book.bookShortener)
    });
  });

  catalogBooks.forEach(book => {
    const key = normalizeBookKey(book.title);
    if (!key) return;
    if (!shortenerByBookKey.has(key) && book.bookShortener) {
      shortenerByBookKey.set(key, cleanSheetWhitespace(book.bookShortener));
    }
    if (!sourceCatalogByBookKey.has(key)) {
      sourceCatalogByBookKey.set(key, {
        releaseCatalog: "",
        bookShortener: cleanSheetWhitespace(book.bookShortener)
      });
    }
  });

  return { shortenerByBookKey, sourceCatalogByBookKey };
}

function getAuthorLastNameLabelServer(author) {
  const cleaned = cleanSheetWhitespace(author);
  if (!cleaned) return "";
  const parts = cleaned.split(/\s+/).filter(Boolean);
  const lastName = parts.length ? parts[parts.length - 1] : cleaned;
  return lastName.replace(/[^A-Za-z0-9'-]/g, "").toUpperCase();
}

function buildGraphicsImportLabel(match, shortenerByBookKey = null) {
  const authorLastName = getAuthorLastNameLabelServer(match.author || "") || "UNKNOWN";
  const bookShortener = cleanSheetWhitespace(
    shortenerByBookKey?.get(normalizeBookKey(match.bookTitle)) || ""
  ) || "BOOK";
  const poemTitle = cleanSheetWhitespace(match.poemTitle || "").toUpperCase() || "UNTITLED";
  return `${authorLastName} - ${bookShortener} - QI - ${poemTitle}`;
}

function buildAuthorBookCardinality(records) {
  const booksByAuthor = new Map();
  records.forEach(record => {
    const authorKey = normalizeDriveMatchText(record.author);
    const bookKey = normalizeBookKey(record.bookTitle);
    if (!authorKey || !bookKey) return;
    if (!booksByAuthor.has(authorKey)) {
      booksByAuthor.set(authorKey, new Set());
    }
    booksByAuthor.get(authorKey).add(bookKey);
  });
  return booksByAuthor;
}

function scoreDriveFolderFileAgainstRequest(fileName, record, context = {}) {
  const normalizedFileName = normalizeDriveMatchText(stripFileExtension(fileName));
  const poemVariants = buildDriveImportBookVariants(record.poemTitle);
  const bookVariants = buildDriveImportBookVariants(record.bookTitle);
  const authorVariants = buildDriveImportAuthorVariants(record.author);
  const shortenerVariants = buildDriveImportShortenerVariants(
    context.shortenerByBookKey?.get(normalizeBookKey(record.bookTitle)) || ""
  );
  const authorBooks = context.booksByAuthor?.get(normalizeDriveMatchText(record.author));
  const reasons = [];

  let poemScore = 0;
  let hasBook = false;
  let hasAuthor = false;

  for (const variant of poemVariants) {
    if (!variant || variant.length < 3) continue;
    if (normalizedFileName === variant) {
      poemScore = Math.max(poemScore, 70);
      reasons.push("exact poem title");
      break;
    }
    if (normalizedFileName.includes(variant)) {
      poemScore = Math.max(poemScore, 45);
      reasons.push("poem title in filename");
    }
  }

  if (!poemScore) {
    return {
      score: 0,
      normalizedFileName,
      reasons: []
    };
  }

  for (const variant of bookVariants) {
    if (!variant || variant.length < 4) continue;
    if (normalizedFileName.includes(variant)) {
      hasBook = true;
      reasons.push("book title in filename");
      break;
    }
  }

  if (!hasBook) {
    for (const variant of shortenerVariants) {
      if (!variant || variant.length < 2) continue;
      if (normalizedFileName.includes(variant)) {
        hasBook = true;
        reasons.push("book shortener in filename");
        break;
      }
    }
  }

  for (const variant of authorVariants) {
    if (!variant || variant.length < 4) continue;
    if (normalizedFileName.includes(variant)) {
      hasAuthor = true;
      reasons.push("author in filename");
      break;
    }
  }

  if (!hasBook && hasAuthor && authorBooks?.size === 1) {
    hasBook = true;
    reasons.push("author maps to one open book");
  }

  const score = poemScore + (hasBook ? 20 : 0) + (hasAuthor ? 10 : 0);
  return {
    score,
    normalizedFileName,
    hasBook,
    hasAuthor,
    reasons: Array.from(new Set(reasons))
  };
}

function buildDrivePreviewUrl(fileId) {
  const cleaned = cleanSheetWhitespace(fileId);
  return cleaned ? `https://drive.google.com/uc?export=view&id=${encodeURIComponent(cleaned)}` : "";
}

function isSheetYes(value) {
  return cleanSheetWhitespace(value).toUpperCase() === "Y";
}

function parseSheetInteger(value) {
  const parsed = parseInt(value, 10);
  return Number.isNaN(parsed) ? 0 : parsed;
}

function toA1Column(columnNumber) {
  let current = Number(columnNumber);
  let label = "";
  while (current > 0) {
    const remainder = (current - 1) % 26;
    label = String.fromCharCode(65 + remainder) + label;
    current = Math.floor((current - 1) / 26);
  }
  return label;
}

function isTruthyParam(value) {
  const normalized = String(value || "").trim().toLowerCase();
  return normalized === "1" || normalized === "true" || normalized === "y" || normalized === "yes";
}

function normalizeDecision(value) {
  const normalized = String(value || "").trim().toLowerCase();
  if (normalized === "accept") return "accept";
  if (normalized === "accept_skip_graphic" || normalized === "accept_skip_graphics") return "accept_skip_graphic";
  if (normalized === "reject") return "reject";
  if (normalized === "needs_correction") return "needs_correction";
  if (normalized === "return_to_review") return "return_to_review";
  return "";
}

function normalizeReviewDecisionValue(value) {
  const normalized = normalizeDecision(value);
  if (normalized === "accept") return "ACCEPT";
  if (normalized === "accept_skip_graphic") return "ACCEPT_SKIP_GRAPHIC";
  if (normalized === "reject") return "REJECT";
  if (normalized === "needs_correction") return "NEEDS_CORRECTION";
  if (normalized === "return_to_review") return "RETURN_TO_REVIEW";
  return "";
}

function isAcceptedExcerptReviewDecision(value) {
  const normalized = normalizeReviewDecisionValue(value);
  return normalized === "ACCEPT" || normalized === "ACCEPT_SKIP_GRAPHIC";
}

function getBookTitleDisplayScore(title) {
  const text = String(title || "").trim().replace(/\s+/g, " ");
  if (!text) return -Infinity;

  let score = 0;
  if (text === String(title || "")) score += 2;
  if (/[a-z]/.test(text)) score += 3;
  if (/^[A-Z0-9\s&'"?!:;.,()\/|-]+$/.test(text) && !/[a-z]/.test(text)) score -= 2;
  score -= Math.max(0, text.length - text.trim().length);
  return score;
}

function choosePreferredBookTitle(currentTitle, candidateTitle) {
  if (!currentTitle) return candidateTitle;
  if (!candidateTitle) return currentTitle;

  const currentScore = getBookTitleDisplayScore(currentTitle);
  const candidateScore = getBookTitleDisplayScore(candidateTitle);
  if (candidateScore > currentScore) return candidateTitle;
  if (candidateScore < currentScore) return currentTitle;

  return candidateTitle.length < currentTitle.length ? candidateTitle : currentTitle;
}

function mergeBookSummariesByTitle(books = []) {
  const byKey = new Map();

  books.forEach(book => {
    const title = String(book?.title || "").trim().replace(/\s+/g, " ");
    const key = normalizeBookKey(title);
    if (!key) return;

    if (!byKey.has(key)) {
      byKey.set(key, {
        key,
        title,
        count: 0,
        variants: new Set()
      });
    }

    const summary = byKey.get(key);
    summary.title = choosePreferredBookTitle(summary.title, title);
    summary.count += Number(book?.count || 0);
    if (title) {
      summary.variants.add(title);
    }
  });

  return Array.from(byKey.values())
    .map(summary => ({
      title: summary.title,
      count: summary.count,
      variants: Array.from(summary.variants).sort((left, right) => left.localeCompare(right))
    }))
    .sort((left, right) => left.title.localeCompare(right.title));
}

function mergeRecordCollections(recordSets = []) {
  const byKey = new Map();

  recordSets.flat().forEach(record => {
    const key = record?.recordId || String(record?.sheetRow || record?.sourceRow || "");
    if (!key) return;
    if (!byKey.has(key)) {
      byKey.set(key, record);
    }
  });

  return Array.from(byKey.values());
}

function collapsePendingGraphicsQcRecords(records = []) {
  const groups = new Map();

  records.forEach(record => {
    const key = cleanSheetWhitespace(record?.graphicsRequestId)
      || cleanSheetWhitespace(record?.recordId)
      || String(record?.sheetRow || "");
    if (!key) return;
    if (!groups.has(key)) {
      groups.set(key, []);
    }
    groups.get(key).push(record);
  });

  return Array.from(groups.values()).flatMap(group => {
    if (group.some(record => hasResolvedGraphicsQcDecision(record))) {
      return [];
    }

    return [group.slice().sort((left, right) => {
      const leftTime = Date.parse(left.completedAt || left.graphicsQcUpdatedAt || "") || 0;
      const rightTime = Date.parse(right.completedAt || right.graphicsQcUpdatedAt || "") || 0;
      if (leftTime !== rightTime) {
        return rightTime - leftTime;
      }
      return Number(right.sheetRow || 0) - Number(left.sheetRow || 0);
    })[0]];
  });
}

let canonicalGraphicsBookAuthorMapPromise = null;

async function getCanonicalGraphicsBookAuthorMap() {
  if (!canonicalGraphicsBookAuthorMapPromise) {
    canonicalGraphicsBookAuthorMapPromise = (async () => {
      const byBookKey = new Map();
      const register = (bookTitle, author) => {
        const key = normalizeBookKey(bookTitle);
        const cleanedAuthor = cleanSheetWhitespace(author);
        if (!key || !cleanedAuthor || byBookKey.has(key)) return;
        byBookKey.set(key, cleanedAuthor);
      };

      const catalogResult = await runIntakeCatalogLookup({ action: "books" }).catch(() => ({ books: [] }));
      const catalogBooks = Array.isArray(catalogResult?.books) ? catalogResult.books : [];
      catalogBooks.forEach(book => register(book.title, book.author));

      const publishingBooks = await getPublishingOrderBooks().catch(() => []);
      publishingBooks.forEach(book => register(book.title, book.author));

      return byBookKey;
    })();
  }

  return canonicalGraphicsBookAuthorMapPromise;
}

function resolveGraphicsAuthor(rawAuthor, bookTitle, canonicalBookAuthorMap = null) {
  const explicitAuthor = canonicalizeKnownAuthorName(rawAuthor || "", { bookTitle });
  if (explicitAuthor) return explicitAuthor;
  const fallbackAuthor = canonicalBookAuthorMap?.get(normalizeBookKey(bookTitle)) || "";
  return canonicalizeKnownAuthorName(fallbackAuthor, { bookTitle });
}

function buildGraphicsRequestRecordFromQueueRow(row, index, canonicalBookAuthorMap = null) {
  const bookTitle = cleanSheetWhitespace(row[2]);
  const author = resolveGraphicsAuthor(row[0] || "", bookTitle, canonicalBookAuthorMap);
  const poemTitle = String(row[1] || "");
  const quoteText = String(row[3] || "");
  const notes = String(row[4] || "");
  const noteMeta = parseIntakeMetadataFromNotes(notes);
  const approved = cleanSheetWhitespace(row[5]);
  const created = cleanSheetWhitespace(row[6]);
  const workflowStatus = cleanSheetWhitespace(row[7]);
  const recordId = String(row[8] || "");

  if (
    !bookTitle ||
    !cleanSheetWhitespace(quoteText) ||
    workflowStatus.toLowerCase() === "duplicate_suppressed"
  ) {
    return null;
  }

  return {
    queueSheetRow: index + 2,
    bookTitle,
    poemTitle,
    author,
    quoteText,
    notes,
    socialMediaHandle: noteMeta.socialMediaHandle || "",
    sourceEvent: cleanSheetWhitespace(row[17]) || noteMeta.sourceEvent || "",
    sourceVideoUrl: noteMeta.sourceVideoUrl || "",
    curationRating: noteMeta.curationRating || "",
    curationLegacyScore: noteMeta.curationLegacyScore ?? null,
    curationNotes: noteMeta.curationNotes || "",
    instagramHandle: noteMeta.socialMediaHandle || "",
    igHandle: noteMeta.socialMediaHandle || "",
    approved,
    created,
    workflowStatus,
    recordId,
    graphicsRequestId: buildWeaverGraphicsRequestId({
      recordId,
      author,
      poemTitle,
      bookTitle,
      quoteText
    }),
    source: "weaver_graphics_queue"
  };
}

function buildGraphicsHandoffLedgerRequest(record) {
  const socialMediaHandle = cleanSheetWhitespace(
    record?.socialMediaHandle || record?.instagramHandle || record?.igHandle
  );
  const source = cleanSheetWhitespace(record?.source);
  const isRework = source === "weaver_qc_rework" || cleanSheetWhitespace(record?.queueView) === "rework";
  const contentType = normalizePoetryPleaseContentType(
    record?.contentType || record?.imageType,
    "QI"
  );
  const reworkReason = cleanSheetWhitespace(record?.reworkReason || record?.rejectReason || record?.rejectedReason);
  const requestedChanges = String(record?.requestedChanges || record?.qcNote || record?.graphicsQcNote || "");
  const bookKey = cleanSheetWhitespace(record?.bookKey) || normalizeBookKey(record?.bookTitle);
  return {
    graphicsRequestId: cleanSheetWhitespace(record?.graphicsRequestId),
    sourceSystem: isRework ? "weaver_qc_rework" : "weaver",
    sourceStatus: cleanSheetWhitespace(record?.requestStatus || (isRework ? "rework_requested" : "open")),
    contentType,
    imageType: contentType,
    bookKey,
    pigProjectId: cleanSheetWhitespace(record?.pigProjectId),
    editableProjectFileId: cleanSheetWhitespace(record?.editableProjectFileId || record?.projectFileId),
    editableProjectUrl: cleanSheetWhitespace(record?.editableProjectUrl),
    originalGraphicsRequestId: cleanSheetWhitespace(record?.originalGraphicsRequestId),
    revisionOf: cleanSheetWhitespace(record?.revisionOf),
    version: record?.version || "",
    reworkReason,
    metadataIssue: cleanSheetWhitespace(record?.metadataIssue),
    aestheticIssue: cleanSheetWhitespace(record?.aestheticIssue),
    qcNote: String(record?.qcNote || record?.graphicsQcNote || ""),
    requestedChanges,
    sourcePayload: {
      graphicsRequestId: cleanSheetWhitespace(record?.graphicsRequestId),
      originalGraphicsRequestId: cleanSheetWhitespace(record?.originalGraphicsRequestId),
      sourceCompletionId: cleanSheetWhitespace(record?.sourceCompletionId),
      revisionOf: cleanSheetWhitespace(record?.revisionOf),
      queueSheetRow: record?.queueSheetRow || "",
      recordId: cleanSheetWhitespace(record?.recordId),
      author: String(record?.author || ""),
      poemTitle: String(record?.poemTitle || ""),
      bookTitle: String(record?.bookTitle || ""),
      bookKey,
      quoteText: String(record?.quoteText || ""),
      contentType,
      imageType: contentType,
      pigProjectId: cleanSheetWhitespace(record?.pigProjectId),
      editableProjectFileId: cleanSheetWhitespace(record?.editableProjectFileId || record?.projectFileId),
      editableProjectUrl: cleanSheetWhitespace(record?.editableProjectUrl),
      version: record?.version || "",
      reworkReason,
      metadataIssue: cleanSheetWhitespace(record?.metadataIssue),
      aestheticIssue: cleanSheetWhitespace(record?.aestheticIssue),
      qcNote: String(record?.qcNote || record?.graphicsQcNote || ""),
      requestedChanges,
      previousAssetUrl: cleanSheetWhitespace(record?.previousAssetUrl || record?.assetUrl),
      previousAssetPreviewUrl: cleanSheetWhitespace(record?.previousAssetPreviewUrl || record?.assetPreviewUrl),
      socialMediaHandle,
      instagramHandle: socialMediaHandle,
      igHandle: socialMediaHandle
    }
  };
}

function sendJson(res, statusCode, body) {
  res.writeHead(statusCode, { "Content-Type": "application/json; charset=utf-8" });
  res.end(JSON.stringify(body, null, 2));
}

function getRequestCorrelationId(req) {
  const headerValue = cleanSheetWhitespace(req?.headers?.["x-request-id"]);
  return headerValue || `weaver-${randomUUID()}`;
}

function sendBookIntakeError(req, res, operation, error, statusCode = 500) {
  const requestId = getRequestCorrelationId(req);
  console.error(JSON.stringify({
    event: "book_intake_error", requestId, operation,
    message: String(error?.message || error).slice(0, 500)
  }));
  return sendJson(res, statusCode, {
    ok: false,
    error: `${error?.message || "Book intake is temporarily unavailable."} Reference: ${requestId}`,
    requestId
  });
}

function escapeHtml(text) {
  return String(text || "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

function getLibraryStatusLabel(status) {
  if (!status) {
    return "";
  }
  if (status.made) {
    return "Graphic appears to have already been made.";
  }
  if (status.approvedForQi) {
    return "Approved for quote image, but not confirmed made.";
  }
  if (status.hasQiAsset) {
    return "QI asset exists, but no approval or made status was found.";
  }
  return "In excerpt library only; no quote-image status found.";
}

function readRequestBody(req) {
  return new Promise((resolve, reject) => {
    let body = "";
    req.on("data", chunk => {
      body += chunk.toString();
    });
    req.on("end", () => resolve(body));
    req.on("error", reject);
  });
}

async function getServiceAccountAccessToken() {
  if (!process.env.K_SERVICE) {
    throw new Error("Service-account Sheets read is only available from the deployed Cloud Run service.");
  }

  const response = await fetch("http://metadata.google.internal/computeMetadata/v1/instance/service-accounts/default/token", {
    headers: {
      "Metadata-Flavor": "Google"
    }
  });

  if (!response.ok) {
    throw new Error(`Metadata token request failed with status ${response.status}.`);
  }

  const data = await response.json();
  if (!data?.access_token) {
    throw new Error("Metadata token response did not include an access token.");
  }

  return data.access_token;
}

async function fetchSheetValuesServer(
  range,
  { valueRenderOption = "FORMATTED_VALUE", targetSpreadsheetId = spreadsheetId } = {}
) {
  const token = await getServiceAccountAccessToken();
  const url = new URL(`https://sheets.googleapis.com/v4/spreadsheets/${targetSpreadsheetId}/values/${encodeURIComponent(range)}`);
  url.searchParams.set("valueRenderOption", valueRenderOption);

  const response = await fetch(url, {
    headers: {
      Authorization: `Bearer ${token}`
    }
  });

  const text = await response.text();
  if (!response.ok) {
    throw new Error(`Sheets read failed for ${range}: ${response.status} ${text.slice(0, 240)}`);
  }

  const data = JSON.parse(text || "{}");
  return Array.isArray(data.values) ? data.values : [];
}

async function batchUpdateSheetValuesServer(data) {
  const token = await getServiceAccountAccessToken();
  const response = await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values:batchUpdate`, {
    method: "POST",
    headers: {
      Authorization: `Bearer ${token}`,
      "Content-Type": "application/json"
    },
    body: JSON.stringify({
      valueInputOption: "RAW",
      data
    })
  });

  const text = await response.text();
  if (!response.ok) {
    throw new Error(`Sheets batch update failed: ${response.status} ${text.slice(0, 240)}`);
  }

  return JSON.parse(text || "{}");
}

async function appendSheetValuesServer(range, values, { timeoutMs = 0 } = {}) {
  const token = await getServiceAccountAccessToken();
  const url = new URL(`https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${encodeURIComponent(range)}:append`);
  url.searchParams.set("valueInputOption", "RAW");
  url.searchParams.set("insertDataOption", "INSERT_ROWS");

  const response = await fetch(url, {
    method: "POST",
    ...(timeoutMs ? { signal: AbortSignal.timeout(timeoutMs) } : {}),
    headers: {
      Authorization: `Bearer ${token}`,
      "Content-Type": "application/json"
    },
    body: JSON.stringify({ values })
  });

  const text = await response.text();
  if (!response.ok) {
    throw new Error(`Sheets append failed: ${response.status} ${text.slice(0, 240)}`);
  }

  return JSON.parse(text || "{}");
}

async function fetchSpreadsheetMetadataServer() {
  const token = await getServiceAccountAccessToken();
  const url = new URL(`https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}`);
  url.searchParams.set("fields", "sheets(properties(sheetId,title,gridProperties(columnCount)))");

  const response = await fetch(url, {
    headers: {
      Authorization: `Bearer ${token}`
    }
  });

  const text = await response.text();
  if (!response.ok) {
    throw new Error(`Sheets metadata read failed: ${response.status} ${text.slice(0, 240)}`);
  }

  return JSON.parse(text || "{}");
}

async function sheetBatchUpdateServer(requests) {
  const token = await getServiceAccountAccessToken();
  const response = await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}:batchUpdate`, {
    method: "POST",
    headers: {
      Authorization: `Bearer ${token}`,
      "Content-Type": "application/json"
    },
    body: JSON.stringify({ requests })
  });

  const text = await response.text();
  if (!response.ok) {
    throw new Error(`Sheets structural update failed: ${response.status} ${text.slice(0, 240)}`);
  }

  return JSON.parse(text || "{}");
}

async function ensureCleanupQcColumnsServer() {
  const metadata = await fetchSpreadsheetMetadataServer();
  const targetSheet = (metadata.sheets || []).find(sheet => {
    return cleanSheetWhitespace(sheet?.properties?.title) === cleanSheetWhitespace(graphicsCleanupSheetName);
  });

  if (!targetSheet?.properties?.sheetId) {
    throw new Error(`Cleanup sheet "${graphicsCleanupSheetName}" not found.`);
  }

  const sheetId = targetSheet.properties.sheetId;
  const currentColumnCount = Number(targetSheet.properties.gridProperties?.columnCount || 0);
  const requests = [];

  if (currentColumnCount < 12) {
    requests.push({
      appendDimension: {
        sheetId,
        dimension: "COLUMNS",
        length: 12 - currentColumnCount
      }
    });
  }

  if (requests.length) {
    await sheetBatchUpdateServer(requests);
  }

  await batchUpdateSheetValuesServer([
    {
      range: `'${graphicsCleanupSheetName.replace(/'/g, "''")}'!J1:L1`,
      values: [["graphic_qc_decision", "graphic_qc_note", "graphic_qc_updated_at"]]
    }
  ]);
}

async function ensurePigCompletedGraphicsSheetServer() {
  const metadata = await fetchSpreadsheetMetadataServer();
  let targetSheet = (metadata.sheets || []).find(sheet => {
    return cleanSheetWhitespace(sheet?.properties?.title) === cleanSheetWhitespace(pigCompletedGraphicsSheetName);
  });

  if (!targetSheet) {
    const created = await sheetBatchUpdateServer([
      {
        addSheet: {
          properties: {
            title: pigCompletedGraphicsSheetName,
            gridProperties: {
              rowCount: 1000,
            columnCount: 19
            }
          }
        }
      }
    ]);
    targetSheet = created?.replies?.[0]?.addSheet || null;
  }

  const sheetId = Number(targetSheet?.properties?.sheetId || targetSheet?.properties?.sheetProperties?.sheetId || 0);
  if (!sheetId) {
    throw new Error(`P.I.G. sheet "${pigCompletedGraphicsSheetName}" could not be created or found.`);
  }

  const currentColumnCount = Number(
    targetSheet?.properties?.gridProperties?.columnCount ||
    targetSheet?.properties?.sheetProperties?.gridProperties?.columnCount ||
    0
  );
  if (currentColumnCount < PIG_COMPLETION_HEADERS[0].length) {
    await sheetBatchUpdateServer([
      {
        appendDimension: {
          sheetId,
          dimension: "COLUMNS",
          length: PIG_COMPLETION_HEADERS[0].length - currentColumnCount
        }
      }
    ]);
  }

  await batchUpdateSheetValuesServer([
    {
      range: `'${pigCompletedGraphicsSheetName.replace(/'/g, "''")}'!A1:U1`,
      values: PIG_COMPLETION_HEADERS
    }
  ]);
}

async function ensureExcerptPoetryPleaseColumnsServer() {
  const metadata = await fetchSpreadsheetMetadataServer();
  const targetSheet = (metadata.sheets || []).find(sheet => {
    return cleanSheetWhitespace(sheet?.properties?.title) === cleanSheetWhitespace(sourceSheetName);
  });

  if (!targetSheet?.properties?.sheetId) {
    throw new Error(`Source sheet "${sourceSheetName}" not found.`);
  }

  const sheetId = targetSheet.properties.sheetId;
  const currentColumnCount = Number(targetSheet.properties.gridProperties?.columnCount || 0);
  if (currentColumnCount < SHEET_SOURCE_CONFIG.columnMap.poemKey) {
    await sheetBatchUpdateServer([
      {
        appendDimension: {
          sheetId,
          dimension: "COLUMNS",
          length: SHEET_SOURCE_CONFIG.columnMap.poemKey - currentColumnCount
        }
      }
    ]);
  }

  await batchUpdateSheetValuesServer([
    {
      range: `'${sourceSheetName.replace(/'/g, "''")}'!BJ1:BM1`,
      values: [["excerpt_poetry_please_status", "excerpt_poetry_please_updated_at", "excerpt_poetry_please_note", "catalog_poem_key"]]
    }
  ]);
}

function isDriveFolderAssetUrl(value) {
  const text = cleanSheetWhitespace(value);
  return /drive\.google\.com\/drive\/folders\//i.test(text) || /\/folders\//i.test(text);
}

function assertPigCompletionFileAsset(completion) {
  const assetUrl = cleanSheetWhitespace(completion.assetUrl || completion.assetLinkUrl || completion.driveUrl);
  const assetPreviewUrl = cleanSheetWhitespace(completion.assetPreviewUrl || completion.previewUrl || completion.thumbnailUrl || assetUrl);
  if (!assetUrl) {
    throw new Error('P.I.G. completion must include a row-level assetUrl.');
  }
  if (!assetPreviewUrl) {
    throw new Error('P.I.G. completion must include a row-level assetPreviewUrl.');
  }
  if (isDriveFolderAssetUrl(assetUrl) || isDriveFolderAssetUrl(assetPreviewUrl)) {
    throw new Error('P.I.G. completion assetUrl/assetPreviewUrl must point to the specific image file, not a Drive folder.');
  }
  if (completion.assetSet !== undefined) {
    const assets = completion.assetSet;
    if (!Array.isArray(assets) || assets.length < 2 || assets.length > 20) {
      throw new Error('P.I.G. assetSet must contain 2–20 ordered image files.');
    }
    assets.forEach((asset, index) => {
      if (Number(asset?.index) !== index + 1 || !cleanSheetWhitespace(asset?.assetFileId)
        || !cleanSheetWhitespace(asset?.assetUrl) || !cleanSheetWhitespace(asset?.assetPreviewUrl)
        || isDriveFolderAssetUrl(asset.assetUrl) || isDriveFolderAssetUrl(asset.assetPreviewUrl)) {
        throw new Error(`P.I.G. card ${index + 1} must have an ordered file-level asset and preview.`);
      }
    });
    if (assetUrl !== cleanSheetWhitespace(assets[0].assetUrl)) {
      throw new Error('P.I.G. primary asset must be card 1 of the assetSet.');
    }
  }
}

function buildPigCompletionRowValues(completion, existingRow = []) {
  assertPigCompletionFileAsset(completion);
  const completionId = buildPigCompletionId(completion);
  const requestId = cleanSheetWhitespace(completion.requestId || completion.graphicsRequestId);
  const sourceRecordId = cleanSheetWhitespace(completion.sourceRecordId || completion.recordId);
  const sourceSheetRow = parseInt(completion.sourceSheetRow || completion.sheetRow, 10) || "";
  const assetUrl = cleanSheetWhitespace(completion.assetUrl || completion.assetLinkUrl || completion.driveUrl);
  const assetPreviewUrl = cleanSheetWhitespace(completion.assetPreviewUrl || completion.previewUrl || completion.thumbnailUrl || assetUrl);
  const completedAt = cleanSheetWhitespace(completion.completedAt || new Date().toISOString());
  const sourceTool = cleanSheetWhitespace(completion.sourceTool || "P.I.G.");
  const contentType = normalizePoetryPleaseContentType(completion.contentType || completion.imageType || "", "");
  let productionNotes = String(completion.productionNotes || completion.notes || "");
  if (contentType && !/^\s*(content type|image type)\s*:/im.test(productionNotes)) {
    productionNotes = `${productionNotes}${productionNotes.trim() ? "\n" : ""}Content Type: ${contentType}`;
  }
  if (Array.isArray(completion.assetSet)) {
    productionNotes = `${productionNotes}${productionNotes.trim() ? "\n" : ""}Card set JSON: ${JSON.stringify(completion.assetSet)}`;
  }

  return [
    completionId,
    requestId,
    String(completion.author || ""),
    String(completion.poemTitle || ""),
    String(completion.bookTitle || ""),
    String(completion.quoteText || ""),
    assetUrl,
    assetPreviewUrl,
    sourceRecordId,
    sourceSheetRow,
    productionNotes,
    completedAt,
    existingRow[PIG_COMPLETION_COLUMNS.qcDecision - 1] || "",
    existingRow[PIG_COMPLETION_COLUMNS.qcNote - 1] || "",
    existingRow[PIG_COMPLETION_COLUMNS.qcUpdatedAt - 1] || "",
    sourceTool,
    existingRow[PIG_COMPLETION_COLUMNS.poetryPleaseStatus - 1] || "",
    existingRow[PIG_COMPLETION_COLUMNS.poetryPleaseUpdatedAt - 1] || "",
    existingRow[PIG_COMPLETION_COLUMNS.poetryPleaseNote - 1] || "",
    pigCompletionExcerptEntryId(completion) || existingRow[PIG_COMPLETION_COLUMNS.excerptEntryId - 1] || "",
    pigCompletionPoemKey(completion) || existingRow[PIG_COMPLETION_COLUMNS.poemKey - 1] || ""
  ];
}

// Catalog keys carried from the Weaver request through P.I.G. (P.I.G. PR #9).
// Only well-formed values are written so a bad payload never overwrites a backfilled key.
function pigCompletionExcerptEntryId(completion) {
  const value = cleanSheetWhitespace(completion.excerptEntryId || completion.excerpt_entry_id);
  return /^\d+$/.test(value) ? value : "";
}

function pigCompletionPoemKey(completion) {
  const value = cleanSheetWhitespace(completion.poemKey || completion.poem_key).toUpperCase();
  return /^BPP-\d{5}$/.test(value) ? value : "";
}

function buildPigQcRecordFromSheetRow(row, index, canonicalBookAuthorMap = null) {
  const completionId = cleanSheetWhitespace(row[PIG_COMPLETION_COLUMNS.completionId - 1]);
  if (!completionId) return null;

  const requestId = cleanSheetWhitespace(row[PIG_COMPLETION_COLUMNS.requestId - 1]);
  const isReworkCompletion = requestId.toLowerCase().startsWith("rework:");
  const poemTitle = String(row[PIG_COMPLETION_COLUMNS.poemTitle - 1] || "");
  const bookTitle = String(row[PIG_COMPLETION_COLUMNS.bookTitle - 1] || "");
  const author = resolveGraphicsAuthor(row[PIG_COMPLETION_COLUMNS.author - 1] || "", bookTitle, canonicalBookAuthorMap);
  const quoteText = String(row[PIG_COMPLETION_COLUMNS.quoteText - 1] || "");
  const assetUrl = cleanSheetWhitespace(row[PIG_COMPLETION_COLUMNS.assetUrl - 1]);
  const assetPreviewUrl = cleanSheetWhitespace(row[PIG_COMPLETION_COLUMNS.assetPreviewUrl - 1]) || assetUrl;
  const sourceRecordId = cleanSheetWhitespace(row[PIG_COMPLETION_COLUMNS.sourceRecordId - 1]);
  const sourceSheetRow = parseInt(row[PIG_COMPLETION_COLUMNS.sourceSheetRow - 1], 10) || "";
  const productionNotes = String(row[PIG_COMPLETION_COLUMNS.productionNotes - 1] || "");
  const assetSetMatch = productionNotes.match(/(?:^|\n)Card set JSON: (\[[^\n]*\])/);
  let assetSet = [];
  if (assetSetMatch) {
    try { assetSet = JSON.parse(assetSetMatch[1]); } catch { assetSet = []; }
  }
  const displayNotes = productionNotes.replace(/(?:^|\n)Card set JSON: \[[^\n]*\]/, "").trim();
  const noteMeta = parseIntakeMetadataFromNotes(productionNotes);
  const completedAt = cleanSheetWhitespace(row[PIG_COMPLETION_COLUMNS.completedAt - 1]);
  const sourceTool = cleanSheetWhitespace(row[PIG_COMPLETION_COLUMNS.sourceTool - 1]) || "P.I.G.";
  const qcDecision = cleanSheetWhitespace(row[PIG_COMPLETION_COLUMNS.qcDecision - 1]);
  const qcNote = String(row[PIG_COMPLETION_COLUMNS.qcNote - 1] || "");
  const qcUpdatedAt = cleanSheetWhitespace(row[PIG_COMPLETION_COLUMNS.qcUpdatedAt - 1]);
  const poetryPleaseStatus = cleanSheetWhitespace(row[PIG_COMPLETION_COLUMNS.poetryPleaseStatus - 1]);
  const poetryPleaseUpdatedAt = cleanSheetWhitespace(row[PIG_COMPLETION_COLUMNS.poetryPleaseUpdatedAt - 1]);
  const poetryPleaseNote = String(row[PIG_COMPLETION_COLUMNS.poetryPleaseNote - 1] || "");

  return {
    storageTarget: "pig_sheet",
    pigCompletionId: completionId,
    pigRequestId: requestId,
    isReworkCompletion,
    requestKind: isReworkCompletion ? "rework_completion" : "completion",
    sheetRow: index + 2,
    author,
    poemTitle,
    bookTitle,
    quoteText,
    notes: displayNotes ? `${sourceTool}: ${displayNotes}` : `Returned by ${sourceTool}`,
    assetSet,
    approved: "Y",
    created: "Y",
    workflowStatus: isReworkCompletion ? "Rework returned by P.I.G." : "Returned by P.I.G.",
    recordId: `pig:${completionId}`,
    graphicsRequestId: requestId || buildWeaverGraphicsRequestId({ recordId: sourceRecordId, author, poemTitle, bookTitle, quoteText }),
    assetLinkUrl: assetUrl,
    assetPreviewUrl,
    sourceRecordId,
    sourceSheetRow,
    completedAt,
    graphicsQcDecision: qcDecision,
    graphicsQcNote: qcNote,
    graphicsQcUpdatedAt: qcUpdatedAt,
    rejectReason: "",
    metadataIssue: "",
    aestheticIssue: "",
    sourceTool,
    contentType: normalizePoetryPleaseContentType(noteMeta.contentType, "QI"),
    imageType: normalizePoetryPleaseContentType(noteMeta.contentType, "QI"),
    poetryPleaseStatus,
    poetryPleaseUpdatedAt,
    poetryPleaseNote
  };
}

function overlayRuntimeGraphicsState(record, runtimeState = null) {
  if (!record || !runtimeState) return record;
  const completionId = cleanSheetWhitespace(record.pigCompletionId);
  if (!completionId) return record;

  const qc = runtimeState.qc_reviews?.[completionId] || null;
  const handoff = runtimeState.handoffs?.[completionId] || null;
  const parsedNote = parseGraphicsQcStructuredNoteServer(qc?.note ?? record.graphicsQcNote);

  return {
    ...record,
    graphicsQcDecision: cleanSheetWhitespace(qc?.decision) || record.graphicsQcDecision,
    graphicsQcNote: qc?.note ?? record.graphicsQcNote,
    graphicsQcUpdatedAt: cleanSheetWhitespace(qc?.reviewed_at) || record.graphicsQcUpdatedAt,
    rejectReason: parsedNote.rejectReason || record.rejectReason || "",
    metadataIssue: cleanSheetWhitespace(qc?.metadata_issue) || parsedNote.metadataIssue || record.metadataIssue || "",
    aestheticIssue: cleanSheetWhitespace(qc?.aesthetic_issue) || parsedNote.aestheticIssue || record.aestheticIssue || "",
    poetryPleaseStatus: cleanSheetWhitespace(handoff?.handoff_status) || record.poetryPleaseStatus,
    poetryPleaseUpdatedAt: cleanSheetWhitespace(handoff?.handed_off_at) || record.poetryPleaseUpdatedAt,
    poetryPleaseNote: cleanSheetWhitespace(handoff?.poetry_please_item_id)
      ? `item=${cleanSheetWhitespace(handoff.poetry_please_item_id)}`
      : record.poetryPleaseNote
  };
}

async function readPigCompletedGraphicsRows() {
  await ensurePigCompletedGraphicsSheetServer();
  const range = `'${pigCompletedGraphicsSheetName.replace(/'/g, "''")}'!A2:U`;
  return fetchSheetValuesServer(range);
}

async function getRuntimeGraphicsState(completionIds = [], { required = false } = {}) {
  const ids = Array.isArray(completionIds)
    ? completionIds.map(value => cleanSheetWhitespace(value)).filter(Boolean)
    : [];
  if (!ids.length) {
    return { qc_reviews: {}, handoffs: {} };
  }
  try {
    const result = await syncWeaverRuntimeDb("get_graphics_state", { completionIds: ids });
    if (required && !result?.ok) throw new Error(result?.error || "Current graphics state could not be verified");
    return {
      qc_reviews: result?.qc_reviews || {},
      handoffs: result?.handoffs || {}
    };
  } catch (error) {
    if (required) throw error;
    return { qc_reviews: {}, handoffs: {} };
  }
}

async function getRuntimeGraphicsHandoffState(graphicsRequestIds = []) {
  const ids = Array.isArray(graphicsRequestIds)
    ? graphicsRequestIds.map(value => cleanSheetWhitespace(value)).filter(Boolean)
    : [];
  if (!ids.length) {
    return {};
  }
  try {
    const result = await syncWeaverRuntimeDb("get_handoff_requests", { graphicsRequestIds: ids });
    return Object.fromEntries(
      (Array.isArray(result?.records) ? result.records : [])
        .map(record => [cleanSheetWhitespace(record.graphicsRequestId), record])
        .filter(([requestId]) => requestId)
    );
  } catch {
    return {};
  }
}

function overlayRuntimeHandoffState(record, handoffStateByRequestId = null) {
  if (!record || !handoffStateByRequestId) return record;
  const requestId = cleanSheetWhitespace(record.graphicsRequestId);
  if (!requestId) return record;
  const handoff = handoffStateByRequestId[requestId];
  if (!handoff) return record;

  const qcStatus = cleanSheetWhitespace(handoff.qcStatus).toLowerCase();
  const qcPayload = handoff.qcPayload && typeof handoff.qcPayload === "object" ? handoff.qcPayload : {};
  const pigPayload = handoff.pigPayload && typeof handoff.pigPayload === "object" ? handoff.pigPayload : {};

  return {
    ...record,
    contentType: normalizePoetryPleaseContentType(handoff.contentType || handoff.imageType || record.contentType || record.imageType, record.contentType || "QI"),
    imageType: normalizePoetryPleaseContentType(handoff.imageType || handoff.contentType || record.imageType || record.contentType, record.imageType || "QI"),
    graphicsQcDecision: (
      qcStatus === "approved"
        ? "APPROVE"
        : (qcStatus === "rejected" || qcStatus === "needs_revision" ? "REJECT" : cleanSheetWhitespace(record.graphicsQcDecision))
    ) || record.graphicsQcDecision,
    graphicsQcNote: String(qcPayload.qcNote || qcPayload.note || record.graphicsQcNote || ""),
    rejectReason: cleanSheetWhitespace(qcPayload.rejectReason || qcPayload.qcRejectReason || record.rejectReason),
    metadataIssue: cleanSheetWhitespace(qcPayload.metadataIssue || record.metadataIssue),
    aestheticIssue: cleanSheetWhitespace(qcPayload.aestheticIssue || record.aestheticIssue),
    assetLinkUrl: cleanSheetWhitespace(handoff.assetUrl) || record.assetLinkUrl,
    assetPreviewUrl: cleanSheetWhitespace(handoff.assetPreviewUrl) || record.assetPreviewUrl,
    assetSet: handoff.assetSet?.length ? handoff.assetSet : (pigPayload.assetSet || record.assetSet || []),
    syntheticTest: handoff.sourcePayload?.syntheticTest === true || pigPayload.syntheticTest === true || record.syntheticTest === true,
    affectedCardIndex: handoff.affectedCardIndex || record.affectedCardIndex,
    pigProjectId: cleanSheetWhitespace(
      handoff.pigProjectId || pigPayload.pigProjectId || record.pigProjectId,
    ),
    editableProjectFileId: cleanSheetWhitespace(
      handoff.editableProjectFileId
        || handoff.projectFileId
        || pigPayload.editableProjectFileId
        || pigPayload.projectFileId
        || record.editableProjectFileId,
    ),
    editableProjectUrl: cleanSheetWhitespace(
      handoff.editableProjectUrl || pigPayload.editableProjectUrl || record.editableProjectUrl,
    ),
    ledgerHandoffStatus: cleanSheetWhitespace(handoff.handoffStatus),
    ledgerPigStatus: cleanSheetWhitespace(handoff.pigStatus),
    ledgerQcStatus: cleanSheetWhitespace(handoff.qcStatus)
  };
}

async function fetchDriveJson(url) {
  const token = await getServiceAccountAccessToken();
  const response = await fetch(url, {
    signal: AbortSignal.timeout(20000),
    headers: {
      Authorization: `Bearer ${token}`
    }
  });
  const text = await response.text();
  if (!response.ok) {
    throw new Error(`Drive API request failed: ${response.status} ${text.slice(0, 240)}`);
  }
  return JSON.parse(text || "{}");
}

async function updateDriveFileName(fileId, fileName) {
  const token = await getServiceAccountAccessToken();
  const response = await fetch(`https://www.googleapis.com/drive/v3/files/${encodeURIComponent(fileId)}?supportsAllDrives=true`, {
    method: "PATCH",
    headers: {
      Authorization: `Bearer ${token}`,
      "Content-Type": "application/json; charset=utf-8"
    },
    body: JSON.stringify({ name: fileName })
  });
  const text = await response.text();
  if (!response.ok) {
    throw new Error(`Drive rename failed: ${response.status} ${text.slice(0, 240)}`);
  }
  return JSON.parse(text || "{}");
}

async function fetchDriveFileResponse(fileId) {
  const token = await getServiceAccountAccessToken();
  const url = new URL(`https://www.googleapis.com/drive/v3/files/${encodeURIComponent(fileId)}`);
  url.searchParams.set("alt", "media");
  url.searchParams.set("supportsAllDrives", "true");
  return fetch(url, {
    headers: {
      Authorization: `Bearer ${token}`
    }
  });
}

async function fetchDriveThumbnailResponse(fileId) {
  const url = new URL("https://drive.google.com/thumbnail");
  url.searchParams.set("id", fileId);
  url.searchParams.set("sz", "w1600");
  return fetch(url);
}

async function getDriveFolderMetadata(folderId) {
  const url = new URL(`https://www.googleapis.com/drive/v3/files/${encodeURIComponent(folderId)}`);
  url.searchParams.set("fields", "id,name,webViewLink");
  url.searchParams.set("supportsAllDrives", "true");
  return fetchDriveJson(url);
}

async function getDriveFileMetadata(fileId) {
  const url = new URL(`https://www.googleapis.com/drive/v3/files/${encodeURIComponent(fileId)}`);
  url.searchParams.set("fields", "id,name,mimeType,trashed,parents,thumbnailLink,webViewLink,createdTime,size,md5Checksum,videoMediaMetadata");
  url.searchParams.set("supportsAllDrives", "true");
  return fetchDriveJson(url);
}

const videoFolderTypeCache = new Map();
async function getVideoFolderMediaType(folderId) {
  const cached = videoFolderTypeCache.get(folderId);
  if (cached && cached.expiresAt > Date.now()) return cached.value;
  const value = (async () => {
    const observed = await traceVideoFolderMediaType(folderId, getDriveFileMetadata);
    if (observed.sourceMediaType !== 'unknown') return observed;
    try {
      const saved = await syncWeaverRuntimeDb('get_video_media_classification', {sourceFolderId:folderId});
      if (!saved?.ok) throw new Error('Classification evidence unavailable');
      return recordedFolderMediaType(observed, saved.records?.[0], folderId);
    } catch {
      return {...observed,sourceMediaTypeRecordStatus:'unavailable'};
    }
  })();
  videoFolderTypeCache.set(folderId, { value, expiresAt: Date.now() + 5 * 60_000 });
  return value;
}

async function getVideoAssetMediaType(url) {
  const fileId = driveFileId(url);
  if (!fileId) return "unknown";
  const file = await getDriveFileMetadata(fileId);
  if (!Array.isArray(file.parents) || file.parents.length !== 1) return "unknown";
  return (await getVideoFolderMediaType(file.parents[0])).sourceMediaType;
}

async function listDriveFolderImageFiles(folderId) {
  let pageToken = "";
  const files = [];

  do {
    const url = new URL("https://www.googleapis.com/drive/v3/files");
    url.searchParams.set("q", `'${folderId}' in parents and trashed=false and mimeType contains 'image/'`);
    url.searchParams.set("fields", "nextPageToken,files(id,name,mimeType,thumbnailLink,webViewLink,createdTime)");
    url.searchParams.set("orderBy", "name_natural");
    url.searchParams.set("pageSize", "1000");
    url.searchParams.set("supportsAllDrives", "true");
    url.searchParams.set("includeItemsFromAllDrives", "true");
    if (pageToken) {
      url.searchParams.set("pageToken", pageToken);
    }

    const data = await fetchDriveJson(url);
    files.push(...(Array.isArray(data.files) ? data.files : []));
    pageToken = cleanSheetWhitespace(data.nextPageToken);
  } while (pageToken);

  return files;
}

async function listDriveFolderVideoFiles(folderId) {
  let pageToken = "";
  const files = [];
  do {
    const url = new URL("https://www.googleapis.com/drive/v3/files");
    url.searchParams.set("q", `'${folderId}' in parents and trashed=false and mimeType contains 'video/'`);
    url.searchParams.set("fields", "nextPageToken,files(id,name,mimeType,parents,webViewLink,createdTime,videoMediaMetadata)");
    url.searchParams.set("orderBy", "name_natural");
    url.searchParams.set("pageSize", "1000");
    url.searchParams.set("supportsAllDrives", "true");
    url.searchParams.set("includeItemsFromAllDrives", "true");
    if (pageToken) url.searchParams.set("pageToken", pageToken);
    const data = await fetchDriveJson(url);
    files.push(...(Array.isArray(data.files) ? data.files : []));
    pageToken = cleanSheetWhitespace(data.nextPageToken);
  } while (pageToken);
  return files;
}

function parsePriorityVideoFileName(fileName) {
  const rawName = cleanSheetWhitespace(fileName);
  const embeddedExtensionMatch = rawName.match(/^[^\s]+\.(?:mp4|mov|m4v)\s+(.+)$/i);
  const baseName = cleanSheetWhitespace(
    embeddedExtensionMatch?.[1] || rawName.replace(/\.[^.]+$/, "")
  );
  const label = cleanSheetWhitespace(
    baseName
      .replace(/^\[Vertical Version(?:\s+[A-Z])?\]\s*/i, "")
      .replace(/\s*\[(?:no\s+video\s+release|opt\s*out)\]\s*$/i, "")
  );
  const separatorIndex = label.indexOf(" - ");
  if (separatorIndex < 0) {
    return PRIORITY_VIDEO_RELEASE_MARKER_PATTERN.test(rawName)
      ? { author: label, poemTitle: "" }
      : { author: "", poemTitle: label };
  }
  return {
    author: cleanSheetWhitespace(label.slice(0, separatorIndex)),
    poemTitle: cleanSheetWhitespace(label.slice(separatorIndex + 3))
  };
}

function isPriorityVideoFileIncluded(file, set) {
  const fileId = cleanSheetWhitespace(file?.id);
  if (Array.isArray(set?.includeFileIds) && !set.includeFileIds.includes(fileId)) return false;
  return !set?.excludeNoPoem || !PRIORITY_VIDEO_NO_POEM_PATTERN.test(cleanSheetWhitespace(file?.name));
}

async function listVideoSetFiles(set) {
  return set.inventoryEvent ? set.inventoryFiles : listVideoVersionSetFiles(set,listDriveFolderVideoFiles);
}
async function getVideoSetMediaType(set) {
  return set.inventoryEvent
    ? {sourceMediaType: ["OM","FV"].includes(set.sourceMediaType) ? set.sourceMediaType : "unknown", sourceMediaLabel: "Inventory-linked video"}
    : getVideoFolderMediaType(set.folderId);
}
async function refreshFootageEventSets() {
  // Disabled installations retain the existing queues and need no new ledger access.
  if (process.env.WEAVER_FOOTAGE_BRIDGE_ENABLED !== "true") return;
  const result = await syncWeaverRuntimeDb("get_footage_events", {});
  if (!result?.ok) throw new Error(result?.error || "Footage event ledger unavailable.");
  for (const [id, set] of PRIORITY_VIDEO_SETS) {
    if (set.inventoryEvent) PRIORITY_VIDEO_SETS.delete(id);
  }
  for (const record of result.records || []) {
    const set = footageEventAsSet(record, PRIORITY_VIDEO_SETS.get(record.eventId));
    if (record.acceptedCount > 0 && set) PRIORITY_VIDEO_SETS.set(record.eventId, set);
  }
}

async function verifyFootageReceiptQueue(record) {
  const set = PRIORITY_VIDEO_SETS.get(record.prioritySetId);
  if (!set || set.inventoryEvent) return false;
  const ids = new Set((await listVideoSetFiles(set)).filter(f => isPriorityVideoFileIncluded(f,set)).map(f=>f.id));
  return (record.accepted || []).every(t => ids.has(t.sourceFileId));
}
async function getFootageAssetConnections(prioritySetId) {
  if (process.env.WEAVER_FOOTAGE_BRIDGE_ENABLED !== "true") return [];
  const result = await syncWeaverRuntimeDb("get_footage_events", {});
  if (!result?.ok) throw new Error(result?.error || "Inventory asset connections unavailable.");
  return (result.records || []).filter(r => r.prioritySetId === prioritySetId)
    .flatMap(r => (r.accepted || []).map(t => ({...t,inventoryEventName:r.eventName,inventoryEventId:r.eventId,sourceSpreadsheetId:r.manifest?.sourceSpreadsheetId})));
}

async function getFootageEventProgress(record) {
  const [reviews,gates] = await Promise.all([
    syncWeaverRuntimeDb('get_curation_reviews', {prioritySetId:record.prioritySetId}),
    syncWeaverRuntimeDb('get_video_curation_gates', {})
  ]);
  if (!reviews?.ok || !gates?.ok) throw new Error('Current video progress is unavailable.');
  return buildFootageProgress(record,reviews.records || [],gates.records || []);
}

async function loadVideoReviewLibrary(reviewerEmail = "", prioritySetId = "") {
  const selected = cleanSheetWhitespace(prioritySetId);
  if (selected && !PRIORITY_VIDEO_SETS.has(selected)) throw new Error("Unknown priority video set.");
  const sets = selected ? [PRIORITY_VIDEO_SETS.get(selected)] : Array.from(PRIORITY_VIDEO_SETS.values());
  const email = cleanSheetWhitespace(reviewerEmail).toLowerCase();
  const [reviewResult, gateResult, pipelineResult, mediaResult] = await Promise.all([
    syncWeaverRuntimeDb("get_curation_reviews", {}),
    syncWeaverRuntimeDb("get_video_curation_gates", {}),
    syncWeaverRuntimeDb("get_video_pipeline", {}),
    syncWeaverRuntimeDb("get_video_media_resolutions", {})
  ]);
  if (!reviewResult.ok || !gateResult.ok) throw new Error("Current video reviews or handoff statuses could not be read.");
  if (!mediaResult?.ok) throw new Error("Durable video media resolutions could not be read.");
  const mediaRecords = mediaResult.records || [];
  const gates = new Map((gateResult.records || []).map(g => [g.candidateId, g]));
  const pipelineStates = new Map((pipelineResult?.records || []).map(state=>[state.pipelineId,state]));
  const results = await Promise.all(sets.map(async set => {
    const [setSourceMedia, folderFiles, connections] = await Promise.all([
      getVideoSetMediaType(set), listVideoSetFiles(set), getFootageAssetConnections(set.id)
    ]);
    const files = groupVideoVersionFiles(folderFiles.filter(file => isPriorityVideoFileIncluded(file, set)), set.id);
    const reviews = reconcileVideoReviews(files, (reviewResult.records || []).filter(r => r.prioritySetId === set.id));
    return files.map(file => {
      const sourceMedia = videoFileMediaType(set, file, setSourceMedia);
      const fileReviews = reviews.filter(r => r.sourceFileId === file.id);
      const own = email ? fileReviews.find(r => cleanSheetWhitespace(r.reviewerEmail).toLowerCase() === email) : null;
      const progress = videoReviewProgress(fileReviews);
      const videoReleaseStatus = getPriorityVideoReleaseStatus(file.name, set, file.id, connections);
      const currentGate = gates.get(buildVideoCurationCandidateId(set.id, file.id));
      const historicalIds=[...new Set(fileReviews.flatMap(r=>r.originalSourceFileIds||[]).filter(id=>id!==file.id))];
      const reviewRoot=file.videoVersionFamily?.reviewSourceFileId || resolveVideoReviewSourceFileId(file.id,historicalIds,gateResult.records,{...(currentGate||{}),prioritySetId:set.id});
      const canonicalId=reviewRoot?poetryPleaseVideoIdForSourceFile(reviewRoot,gateResult.records):'';
      const acceptedPrior=canonicalId?(gateResult.records||[]).find(g=>g.prioritySetId===set.id
        && (g.sourceReviewFileId||g.sourceFileId)===reviewRoot
        && g.poetryPleaseHandoff?.status==='sent_to_poetry_please'
        && g.poetryPleaseHandoff?.sourceRecordId==='weaver:video:'+reviewRoot
        && g.poetryPleaseHandoff?.canonicalVideoId===canonicalId):null;
      const gate=currentGate?.poetryPleaseHandoff?.status==='sent_to_poetry_please'?currentGate:acceptedPrior||currentGate;
      const identityConfirmed=!requiresManualVideoIdentityReview({sourceMediaType:sourceMedia.sourceMediaType,sourceFileId:file.id,sourceReviewFileId:reviewRoot},file.webViewLink||`https://drive.google.com/file/d/${file.id}/view`,gate||{});
      const status = videoLibraryStatus(progress, sourceMedia.sourceMediaType, videoReleaseStatus, gate,identityConfirmed,mediaRecords.find(r=>r.type==='recording'&&r.prioritySetId===set.id&&r.sourceFileId===file.id));
      return {
        ...(file.videoVersionFamily ? {author:file.videoVersionFamily.author,poemTitle:file.videoVersionFamily.title} : set.inventoryTitles?.[file.id] ? {author:set.inventoryTitles[file.id].performer,poemTitle:set.inventoryTitles[file.id].title} : parsePriorityVideoFileName(file.name)),
        bookTitle:cleanSheetWhitespace(set.bookTitle),releaseCatalog:cleanSheetWhitespace(set.releaseCatalog),
        videoUrl:cleanSheetWhitespace(file.webViewLink)||`https://drive.google.com/file/d/${encodeURIComponent(file.id)}/view`,
        eventName:set.eventName||set.label,prioritySetId:set.id,sourceFolderId:set.folderId,...sourceMedia,
        sourceFileId:file.id,sourceFileName:file.name,
        performanceContext:videoPerformanceContext(file,fileReviews.flatMap(r=>r.excerptRecordIds||[])),
        versionSourceFileIds:file.reviewSourceFileIds || [file.id],
        relatedVideoAssets:[...connections.filter(c=>c.sourceFileId===file.id).flatMap(c=>c.assets||[]),
          ...(file.videoVariants || []).map(v=>({driveFileId:v.id,url:v.webViewLink||`https://drive.google.com/file/d/${v.id}/view`,fileName:v.name,role:"format_variant",mediaType:sourceMedia.sourceMediaType,
            format:v.videoMediaMetadata?.width&&v.videoMediaMetadata?.height
              ? (v.videoMediaMetadata.width>v.videoMediaMetadata.height?"HV":v.videoMediaMetadata.height>v.videoMediaMetadata.width?"VV":"Square") : "Format not reported"}))],
        footageConnections:footageProvenanceForFile(connections,file.id),
        inventoryEventNames:[...new Set(connections.filter(c=>c.sourceFileId===file.id).map(c=>c.inventoryEventName))],
        mediaResolution:mediaResolutionPublic(mediaRecords.find(r=>r.type==='recording'&&r.prioritySetId===set.id&&r.sourceFileId===file.id)),
        canonicalTextLinkStatus:"not_linked",weaverExcerptCount:progress.excerptCount,
        videoReleaseStatus,publicationRestricted:Boolean(videoReleaseStatus),reviewProgress:progress,
        pipeline:publicVideoPipelineState(pipelineStates.get(videoPipelineKey({prioritySetId:set.id,sourceFileId:file.id}))),
        libraryStatus:status,needsPriorityReview:!progress.reviewComplete && status !== 'sent',
        review:own ? {rating:own.rating,ratingSource:own.ratingSource,numericScore:own.numericScore??null,notes:own.notes||'',status:own.status,updatedAt:own.updatedAt,excerptRecordIds:own.excerptRecordIds||[]} : null
      };
    });
  }));
  const milestones = results.map(items => videoEventCurationMilestone(items));
  const items = results.flatMap((group,i) => group.map(item => ({...item,eventCurationComplete:milestones[i].curationComplete})));
  return {ok:true,policy:VIDEO_AUTO_POLICY,prioritySetId:selected,items,count:items.length,
    sets:sets.map((set,i)=>({id:set.id,label:set.label,totalCount:results[i].length,...milestones[i],
      remainingCount:results[i].filter(item=>item.needsPriorityReview&&!item.review?.rating).length,
      reviewedCount:results[i].filter(item=>item.review?.rating).length}))};
}

// Assignments steer existing review work; they never save ratings or change release policy.
async function assignmentItems(eventId) {
  const [library, saved] = await Promise.all([loadVideoReviewLibrary('', eventId), syncWeaverRuntimeDb('get_curation_reviews', {})]);
  if (!library.ok || !saved.ok || !Array.isArray(saved.records)) throw Error('Current review evidence is unavailable. Nothing was assigned.');
  const files = library.items.map(item => ({id:item.sourceFileId,name:item.sourceFileName,reviewSourceFileIds:item.versionSourceFileIds || [item.sourceFileId]}));
  const reviews = reconcileVideoReviews(files, saved.records.filter(r=>r.prioritySetId===eventId));
  return library.items.map(item => {
    const voters = [...new Set(reviews.filter(r=>r.sourceFileId===item.sourceFileId && ['dislike','meh','like','moved_me'].includes(r.rating)).map(r=>cleanSheetWhitespace(r.reviewerEmail).toLowerCase()).filter(Boolean))].sort();
    if(voters.length!==Number(item.reviewProgress.reviewerCount)) throw Error('Independent review evidence differs from the current library. Resolve the source identities before assigning.');
    return {id:item.sourceFileId,title:item.poemTitle,author:item.author,voters,restricted:item.publicationRestricted,sent:item.libraryStatus==='sent'||Boolean(item.pipeline?.canonicalVideoId)};
  });
}
const reviewAssignmentService = createAssignmentService({
  store:createAssignmentStore({getToken:getServiceAccountAccessToken}),
  getItems:assignmentItems,getEvent:id=>PRIORITY_VIDEO_SETS.get(id),baseUrl:weaverPublicBaseUrl,
  allowedDomains:String(process.env.WEAVER_ASSIGNMENT_EMAIL_DOMAINS||'buttonpoetry.com').split(',').map(v=>v.trim().toLowerCase()).filter(Boolean),
  mailConfigured:()=>Boolean(String(process.env.MANDRILL_AUTHOR_INVITE_API_KEY||'').trim()),
  mail:args=>sendAssignmentMail({...args,apiKey:String(process.env.MANDRILL_AUTHOR_INVITE_API_KEY||'').trim()})
});

const curationStore=createCurationStore({getToken:getServiceAccountAccessToken});
// The receiver contract is not published yet. Both explicit flags and the
// authenticated receiver capabilities are required; deployment alone sends none.
const catalogIntakeEnabled=process.env.WEAVER_CATALOG_INTAKE_ENABLED==='true'
  &&process.env.WEAVER_CATALOG_INTAKE_CONTRACT===CATALOG_INTAKE_PROTOCOL;
const catalogIntakeStore=createCatalogIntakeStore({getToken:getServiceAccountAccessToken});
const catalogIntakeClient=createCatalogIntakeClient({getIdToken:async()=>{
  if(!process.env.K_SERVICE)throw Error('Catalog delivery requires the hosted Weaver runtime identity');
  const u=new URL('http://metadata.google.internal/computeMetadata/v1/instance/service-accounts/default/identity');
  u.searchParams.set('audience',CATALOG_INTAKE_AUDIENCE);u.searchParams.set('format','full');
  const r=await fetch(u,{headers:{'Metadata-Flavor':'Google'},redirect:'error',signal:AbortSignal.timeout(10000)});
  if(!r.ok)throw Error('Catalog runtime identity unavailable');return (await r.text()).trim();
}});

const verifyVolunteerCaller=createVolunteerVerifier({getRoster:async email=>(await curationStore.read('curators',curatorKey(email)))?.value});
async function verifyVideoReviewer(req) {
  return req.headers['x-weaver-session']==='curator'?verifyVolunteerCaller(req):verifyAdministrativeCaller(req);
}
const volunteerCuration=createVolunteerCuration({
  store:curationStore,loadLibrary:loadVideoReviewLibrary,getEvent:id=>PRIORITY_VIDEO_SETS.get(id),saveReview:savePriorityVideoReview,
  saveExcerpt:item=>appendExcerptGatheringRow({mode:'video',recordId:item.recordId,email:item.email,author:item.author,title:item.poemTitle,
    quote:item.quote,sourceVideoUrl:item.videoUrl,eventName:item.eventName,bookTitle:item.bookTitle||''}),
  baseUrl:weaverPublicBaseUrl,emailEnabled:()=>process.env.WEAVER_CURATOR_EMAIL_ENABLED==='true',
  mail:args=>sendAssignmentMail({...args,tag:'weaver-volunteer-curation',apiKey:String(process.env.MANDRILL_AUTHOR_INVITE_API_KEY||'').trim()})
});

async function loadPriorityVideoSet(prioritySetId, reviewerEmail = "") {
  const set = PRIORITY_VIDEO_SETS.get(cleanSheetWhitespace(prioritySetId));
  if (!set) throw new Error("Unknown priority video set.");
  const result = await loadVideoReviewLibrary(reviewerEmail, set.id);
  return {...result,formTitle:set.label,eventName:set.eventName||set.label,sourceFolderId:set.folderId,
    reviewedCount:result.items.filter(item=>item.review?.rating).length};
}

async function getPriorityVideoSetAvailability(reviewerEmail = "") {
  const result = await loadVideoReviewLibrary(reviewerEmail);
  return {ok:true,sets:result.sets.map(set=>{
    const items=result.items.filter(item=>item.prioritySetId===set.id);
    const readyVideos=items.filter(item=>item.reviewProgress.reviewComplete).length;
    return {...set,readyVideos,lane:readyVideos===items.length&&items.length?'video':'priority_video',
      completed:Boolean(cleanSheetWhitespace(reviewerEmail))&&items.length>0&&items.every(item=>item.review?.rating)};
  })};
}

function summarizeVideoEventWork(library, excerptProgress, pending, baseUrl, checkedAt) {
  if (!library?.ok || !Array.isArray(library.sets) || !Array.isArray(library.items)
      || !excerptProgress?.ok || !Array.isArray(excerptProgress.videos)
      || !pending?.ok || !Array.isArray(pending.records)) {
    throw new Error("Current video work sources are unavailable; counts are not verified.");
  }
  const base = new URL(baseUrl).origin;
  const progress = new Map(excerptProgress.videos.map(row => [row.sourceVideoFileId, row]));
  const groups = library.items.map(item => ({item, aliases:new Set([
    item.sourceFileId, ...(item.versionSourceFileIds || []),
    ...(videoFamilyForFile(item.sourceFileId,item.prioritySetId)?.fileIds || [])
  ].filter(Boolean)), pending:[]}));
  const owners = new Map();
  for (const group of groups) for (const id of group.aliases) {
    const matches=owners.get(id)||[];matches.push(group);owners.set(id,matches);
  }
  let unassignedPendingExcerptCount=0;
  const seen = new Set();
  for (const row of pending.records.filter(row=>row.intakeMode==='video')) {
    const key=row.recordId||`row:${row.sourceRow}`;
    if(seen.has(key))continue;seen.add(key);
    const id=row.sourceVideoFileId||extractGoogleDriveFileId(row.sourceVideoUrl);
    const matches=owners.get(id)||[];
    if(matches.length!==1){unassignedPendingExcerptCount++;continue;}
    matches[0].pending.push(row);
  }
  const approvalUrl = ids => {
    const url=new URL('/',base);url.searchParams.set('task','approve-video-excerpts');
    url.searchParams.set('videoFiles',[...new Set(ids)].sort().join(','));return url.href;
  };
  const tasks=[];
  const events=library.sets.map(set=>{
    const items=groups.filter(group=>group.item.prioritySetId===set.id);
    const curation=items.filter(group=>group.item.needsPriorityReview===true);
    const withoutReviews=curation.filter(group=>Number(group.item.reviewProgress?.reviewerCount||0)<VIDEO_AUTO_POLICY.minReviewers);
    const missingExcerpts=curation.filter(group=>!Number(group.item.reviewProgress?.excerptCount));
    const hasApproval=group=>[...group.aliases].some(id=>Number(progress.get(id)?.approvedCount)>0);
    const required=items.filter(group=>group.pending.length&&!hasApproval(group));
    const optional=items.filter(group=>group.pending.length&&hasApproval(group));
    const sourceFiles=required.flatMap(group=>group.pending.map(row=>row.sourceVideoFileId||extractGoogleDriveFileId(row.sourceVideoUrl)));
    const reviewUrl=new URL('/',base);reviewUrl.searchParams.set('videoSet',set.id);
    const approvalLinks=[];
    const uniqueFiles=[...new Set(sourceFiles)].sort();
    for(let i=0;i<uniqueFiles.length;i+=50)approvalLinks.push(approvalUrl(uniqueFiles.slice(i,i+50)));
    const event={eventId:set.id,eventName:set.label,videoCount:items.length,
      collectedExcerptCount:items.reduce((n,g)=>n+Number(g.item.reviewProgress?.excerptCount||0),0),
      videosNeedingCuration:curation.length,videosNeedingReviews:withoutReviews.length,
      reviewSlotsNeeded:withoutReviews.reduce((n,g)=>n+Math.max(0,VIDEO_AUTO_POLICY.minReviewers-Number(g.item.reviewProgress?.reviewerCount||0)),0),
      videosMissingExcerpts:missingExcerpts.length,videosWithApprovedExcerpts:items.filter(hasApproval).length,
      pendingExcerptCount:items.reduce((n,g)=>n+g.pending.length,0),
      videosNeedingExcerptApproval:required.length,
      requiredApprovalCandidateCount:required.reduce((n,g)=>n+g.pending.length,0),
      additionalPendingExcerptCount:optional.reduce((n,g)=>n+g.pending.length,0),
      publicationRestrictedVideoCount:items.filter(g=>g.item.publicationRestricted).length,
      pipelineStages:items.reduce((counts,g)=>{
        const stage=g.item.pipeline?.stage||'not_in_release_pipeline';counts[stage]=(counts[stage]||0)+1;return counts;
      },{}),
      curationComplete:items.length>0&&set.curationComplete===true,curationUrl:reviewUrl.href,excerptApprovalUrls:approvalLinks};
    if(curation.length)tasks.push({taskId:set.id+':curation',eventId:set.id,eventName:set.label,
      kind:'video_curation',videoCount:curation.length,reviewSlotsNeeded:event.reviewSlotsNeeded,
      videosMissingExcerpts:missingExcerpts.length,workUrls:[reviewUrl.href]});
    if(required.length)tasks.push({taskId:set.id+':excerpt-approval',eventId:set.id,eventName:set.label,
      kind:'excerpt_approval',videoCount:required.length,candidateExcerptCount:event.requiredApprovalCandidateCount,
      workUrls:approvalLinks});
    return event;
  });
  tasks.sort((a,b)=>b.videoCount-a.videoCount||a.taskId.localeCompare(b.taskId));
  return {ok:true,schemaVersion:'1',checkedAt,readOnly:true,policy:VIDEO_AUTO_POLICY,
    countSemantics:{videos:'Included performance groups, not physical format variants',
      collectedExcerpts:'Saved source excerpt IDs attached to current grouped reviews',
      pendingExcerpts:'Exact pending source records in the release-eligible review queue',
      requiredApprovals:'At least one approved excerpt is still needed; additional candidates on covered videos are optional'},
    events,tasks,largestTask:tasks[0]||null,unassignedPendingExcerptCount,
    notice:'Links grant no write permission. Existing save controls and release/publication gates still apply.'};
}

async function getVideoEventWork() {
  const [library,progress,pending]=await Promise.all([
    loadVideoReviewLibrary(),getVideoExcerptApprovalProgressFromSheets(),getPendingRecordsFromSheets()
  ]);
  return {...summarizeVideoEventWork(library,progress,pending,'https://weaver.buttonpoetry.com',new Date().toISOString()),revision:appVersion};
}

async function loadPriorityVideoProgress() {
  const sets = Array.from(PRIORITY_VIDEO_SETS.values());
  const [reviewResult, fileResults] = await Promise.all([
    syncWeaverRuntimeDb("get_curation_reviews", {}),
    Promise.all(sets.map(async set => ({
      set,
      files: groupVideoVersionFiles((await listVideoSetFiles(set)).filter(file => isPriorityVideoFileIncluded(file, set)), set.id)
    })))
  ]);
  const reviews = Array.isArray(reviewResult?.records) ? reviewResult.records : [];

  const progressSets = fileResults.map(({ set, files }) => {
    const setReviews = reconcileVideoReviews(files, reviews.filter(review => (
      cleanSheetWhitespace(review.prioritySetId) === set.id
    )));
    const setExcerptIds = new Set(setReviews.flatMap(review => (
      Array.isArray(review.excerptRecordIds) ? review.excerptRecordIds : []
    )).map(cleanSheetWhitespace).filter(Boolean));
    const reviewedFileIds = new Set(setReviews.map(review => cleanSheetWhitespace(review.sourceFileId)).filter(Boolean));
    const reviewerEmails = Array.from(new Set(
      setReviews.map(review => cleanSheetWhitespace(review.reviewerEmail).toLowerCase()).filter(Boolean)
    )).sort();
    const reviewerRows = reviewerEmails.map(reviewerEmail => {
      const reviewerReviews = setReviews.filter(review => (
        cleanSheetWhitespace(review.reviewerEmail).toLowerCase() === reviewerEmail
      ));
      const reviewerFileIds = new Set(
        reviewerReviews.map(review => cleanSheetWhitespace(review.sourceFileId)).filter(Boolean)
      );
      const reviewerExcerptIds = new Set(
        reviewerReviews.flatMap(review => Array.isArray(review.excerptRecordIds) ? review.excerptRecordIds : [])
          .map(cleanSheetWhitespace)
          .filter(Boolean)
      );
      const ratingCounts = reviewerReviews.reduce((counts, review) => {
        const rating = cleanSheetWhitespace(review.rating).toLowerCase();
        if (rating) counts[rating] = (counts[rating] || 0) + 1;
        return counts;
      }, {});
      const reviewedCount = reviewerFileIds.size;
      const remainingCount = Math.max(0, files.length - reviewedCount);
      return {
        reviewerEmail,
        reviewedCount,
        remainingCount,
        totalVideos: files.length,
        progressPercent: files.length ? Math.round((reviewedCount / files.length) * 100) : 0,
        excerptCount: reviewerExcerptIds.size,
        ratingCounts,
        status: remainingCount === 0 ? "complete" : "in_progress",
        lastReviewedAt: reviewerReviews.map(review => cleanSheetWhitespace(review.updatedAt)).sort().at(-1) || ""
      };
    });
    const completedReviewSlots = reviewerRows.reduce((total, reviewer) => total + reviewer.reviewedCount, 0);
    const totalReviewSlots = files.length * reviewerRows.length;
    return {
      prioritySetId: set.id,
      label: set.label,
      eventName: set.eventName || set.label,
      totalVideos: files.length,
      reviewedVideos: reviewedFileIds.size,
      untouchedVideos: Math.max(0, files.length - reviewedFileIds.size),
      reviewerCount: reviewerRows.length,
      completeReviewerCount: reviewerRows.filter(reviewer => reviewer.status === "complete").length,
      completedReviewSlots,
      totalReviewSlots,
      progressPercent: totalReviewSlots ? Math.round((completedReviewSlots / totalReviewSlots) * 100) : 0,
      excerptCount: setExcerptIds.size,
      lastActivityAt: setReviews.map(review => cleanSheetWhitespace(review.updatedAt)).filter(Boolean).sort().at(-1) || "",
      reviewers: reviewerRows
    };
  });

  return {
    ok: true,
    generatedAt: new Date().toISOString(),
    totals: {
      prioritySets: progressSets.length,
      videos: progressSets.reduce((total, set) => total + set.totalVideos, 0),
      reviewRecords: progressSets.reduce((total, set) => total + set.completedReviewSlots, 0),
      excerpts: progressSets.reduce((total, set) => total + set.excerptCount, 0)
    },
    sets: progressSets
  };
}

async function loadPriorityVideoAssignmentExport(reviewerEmail, prioritySetId = "") {
  const sets = prioritySetId
    ? [PRIORITY_VIDEO_SETS.get(prioritySetId)].filter(Boolean)
    : Array.from(PRIORITY_VIDEO_SETS.values());
  const [reviewResult, setResults] = await Promise.all([
    syncWeaverRuntimeDb("get_curation_reviews", {}),
    Promise.all(sets.map(async set => ({
      set,
      files: groupVideoVersionFiles((await listVideoSetFiles(set)).filter(file => isPriorityVideoFileIncluded(file, set)), set.id)
    })))
  ]);
  const reviews = Array.isArray(reviewResult?.records) ? reviewResult.records : [];
  return buildReviewerProgressExport(reviewerEmail, setResults.map(result => ({ ...result, reviews })));
}

function buildVideoCurationCandidateId(prioritySetId, sourceFileId) {
  return `weaver:video:${prioritySetId}:${sourceFileId}`;
}

async function listVideoResolutionFolderEntries(folderId) {
  if (!/^[-\w]{15,}$/.test(folderId)) throw new Error("Exact folder ID required");
  const files = []; let pageToken = "";
  do {
    const url = new URL("https://www.googleapis.com/drive/v3/files");
    url.searchParams.set("q", `'${folderId}' in parents and trashed=false and (mimeType contains 'video/' or mimeType='application/vnd.google-apps.folder')`);
    url.searchParams.set("fields", "nextPageToken,incompleteSearch,files(id,name,mimeType,parents,webViewLink,size,md5Checksum,videoMediaMetadata)");
    url.searchParams.set("pageSize", "1000"); url.searchParams.set("supportsAllDrives", "true"); url.searchParams.set("includeItemsFromAllDrives", "true");
    if (pageToken) url.searchParams.set("pageToken", pageToken);
    const result = await fetchDriveJson(url);
    if (result.incompleteSearch) throw new Error("Drive reported an incomplete finished-folder search");
    files.push(...(result.files || [])); pageToken = result.nextPageToken || "";
    if (files.length > 1000) throw new Error("Finished-folder search exceeds event bounds");
  } while (pageToken);
  return files;
}

const videoResolutionService = createVideoResolutionService({
  db:(action,payload)=>syncWeaverRuntimeDb(action,payload),getFile:id=>getDriveFileMetadata(id),
  fileRole:url=>getVideoAssetMediaType(url),folderRole:id=>getVideoFolderMediaType(id),
  listEntries:id=>listVideoResolutionFolderEntries(id),getSet:id=>PRIORITY_VIDEO_SETS.get(id),
  getCandidates:id=>getVideoCurationCandidates(id),enqueue:(set,id,trigger)=>enqueueVideoPipeline(set,id,trigger)
});

async function attachVideoMediaResolutions(candidates) {
  return videoResolutionService.attach(candidates);
}

async function getVideoCurationCandidates(prioritySetId = "") {
  const gateResult = await syncWeaverRuntimeDb("get_video_curation_gates", {});
  const pipelineResult = await syncWeaverRuntimeDb("get_video_pipeline", {}).catch(() => ({ok:false,records:[]}));
  const pipelineStates = new Map((pipelineResult.records || []).map(state => [state.pipelineId,state]));
  const gatesByCandidateId = new Map(
    (Array.isArray(gateResult?.records) ? gateResult.records : [])
      .map(record => [cleanSheetWhitespace(record.candidateId), record])
      .filter(([candidateId]) => candidateId)
  );
  const sets = prioritySetId
    ? [PRIORITY_VIDEO_SETS.get(prioritySetId)].filter(Boolean)
    : Array.from(PRIORITY_VIDEO_SETS.values());
  const candidatesBySet = await Promise.all(sets.map(async set => {
    const setSourceMedia = await getVideoSetMediaType(set);
    const footageConnections = await getFootageAssetConnections(set.id);
    const files = groupVideoVersionFiles((await listVideoSetFiles(set)).filter(file => isPriorityVideoFileIncluded(file, set)), set.id);
    const reviewsResult = await syncWeaverRuntimeDb("get_curation_reviews", {
      prioritySetId: set.id
    });
    const reviewsByFileId = new Map();
    for (const review of reconcileVideoReviews(files, Array.isArray(reviewsResult?.records) ? reviewsResult.records : [])) {
      const sourceFileId = cleanSheetWhitespace(review.sourceFileId);
      if (!sourceFileId || !cleanSheetWhitespace(review.rating)) continue;
      const reviews = reviewsByFileId.get(sourceFileId) || [];
      reviews.push(review);
      reviewsByFileId.set(sourceFileId, reviews);
    }

    return files.map(file => {
      const sourceMedia = videoFileMediaType(set, file, setSourceMedia);
      const sourceFileId = cleanSheetWhitespace(file.id);
      const reviews = reviewsByFileId.get(sourceFileId) || [];
      const candidateId = buildVideoCurationCandidateId(set.id, sourceFileId);
      const existingGate = gatesByCandidateId.get(candidateId) || (file.videoVersionFamily
        ? (gateResult.records || []).find(g => g.prioritySetId === set.id
          && g.sourceReviewFileId === file.videoVersionFamily.reviewSourceFileId
          && g.poetryPleaseHandoff?.status === "sent_to_poetry_please") : null) || null;
      if (!reviews.length && !existingGate) return null;
      const quality = videoReviewProgress(reviews,{includeRatingSources:true});
      const baseScore = quality.candidateScore;
      const excerptRecordIds = Array.from(new Set(reviews.flatMap(review => (
        Array.isArray(review.excerptRecordIds) ? review.excerptRecordIds : []
      )).map(cleanSheetWhitespace).filter(Boolean))).sort();
      // Excerpt collection is context, not a separate quality endorsement.
      const excerptBonus = 0; // Retained for API compatibility.
      const candidateScore = Number(baseScore.toFixed(2));
      const releaseStatus = getPriorityVideoReleaseStatus(file.name, set, sourceFileId, footageConnections);
      const firstReview = reviews[0] || {};
      const historicalSourceIds = [...new Set(reviews
        .flatMap(review => review.originalSourceFileIds || [])
        .map(cleanSheetWhitespace)
        .filter(id => id && id !== sourceFileId))];
      const sourceReviewFileId = file.videoVersionFamily?.reviewSourceFileId || resolveVideoReviewSourceFileId(sourceFileId, historicalSourceIds,
        Array.isArray(gateResult?.records) ? gateResult.records : [],
        { ...(existingGate || {}), prioritySetId: set.id });
      const existingCanonicalVideoId = sourceReviewFileId
        ? poetryPleaseVideoIdForSourceFile(sourceReviewFileId, Array.isArray(gateResult?.records) ? gateResult.records : [])
        : "";
      const knownAssets = listKnownVideoAssets(file, historicalSourceIds,
        Array.isArray(gateResult?.records) ? gateResult.records : [], sourceReviewFileId);
      const bookMeta = resolvePublishingBookMeta(firstReview.bookTitle, firstReview.bookTitle);
      const candidate = {
        candidateId,
        pipeline: publicVideoPipelineState(pipelineStates.get(videoPipelineKey({prioritySetId:set.id,sourceFileId}))),
        videoRecordId: `weaver:video:${sourceReviewFileId || sourceFileId}`,
        prioritySetId: set.id,
        prioritySetLabel: set.label,
        sourceFileId,
        ...sourceMedia,
        sourceReviewFileId,
        versionSourceFileIds:file.reviewSourceFileIds || [file.id],
        performanceContext:videoPerformanceContext(file,excerptRecordIds),
        existingCanonicalVideoId,
        knownAssets,
        footageConnections:footageProvenanceForFile(footageConnections,sourceFileId),
        requiresManualIdentityReview: requiresManualVideoIdentityReview(
          { ...sourceMedia, sourceFileId, sourceReviewFileId }, existingGate?.publishableAssetUrl || file.webViewLink || `https://drive.google.com/file/d/${sourceFileId}/view`, existingGate || {}),
        sourceFileName: cleanSheetWhitespace(file.name),
        sourceVideoUrl: cleanSheetWhitespace(file.webViewLink)
          || `https://drive.google.com/file/d/${encodeURIComponent(sourceFileId)}/view`,
        eventName: cleanSheetWhitespace(firstReview.eventName) || set.eventName || set.label,
        sourceEvent: cleanSheetWhitespace(firstReview.sourceEvent) || set.eventName || set.label,
        sourceEventLabel: cleanSheetWhitespace(set.sourceEventLabel) || cleanSheetWhitespace(firstReview.sourceEventLabel) || set.label,
        eventReleaseCatalog: cleanSheetWhitespace(firstReview.eventReleaseCatalog) || cleanSheetWhitespace(set.eventReleaseCatalog),
        author: file.videoVersionFamily?.author || cleanSheetWhitespace(firstReview.author),
        poemTitle: file.videoVersionFamily?.title || cleanSheetWhitespace(firstReview.poemTitle),
        bookTitle: cleanSheetWhitespace(firstReview.bookTitle) || cleanSheetWhitespace(set.bookTitle),
        releaseCatalog: cleanSheetWhitespace(firstReview.releaseCatalog) || cleanSheetWhitespace(set.releaseCatalog) || cleanSheetWhitespace(bookMeta?.releaseCatalog),
        releaseStatus,
        publicationRestricted: Boolean(releaseStatus),
        baseScore: Number(baseScore.toFixed(2)),
        excerptBonus,
        candidateScore,
        threshold: VIDEO_CURATION_CANDIDATE_THRESHOLD,
        isEligible: !releaseStatus && candidateScore >= VIDEO_CURATION_CANDIDATE_THRESHOLD,
        excerptRecordIds,
        reviewCount: quality.reviewerCount,
        ratingSourceCounts:quality.ratingSourceCounts,
        reviewEvidence: buildVideoReviewEvidence(files, Array.isArray(reviewsResult?.records) ? reviewsResult.records : [], sourceFileId),
        ratings: reviews.map(review => ({
          reviewId: cleanSheetWhitespace(review.reviewId),
          reviewerEmail: cleanSheetWhitespace(review.reviewerEmail),
          rating: cleanSheetWhitespace(review.rating),
          ratingSource: cleanSheetWhitespace(review.ratingSource),
          legacyScore: review.legacyScore ?? null,
          numericScore: review.numericScore ?? null,
          notes: String(review.notes || ""),
          excerptRecordIds: Array.isArray(review.excerptRecordIds) ? review.excerptRecordIds : [],
          excerptCount: Array.isArray(review.excerptRecordIds) ? review.excerptRecordIds.length : 0,
          updatedAt: cleanSheetWhitespace(review.updatedAt)
        })),
        gate: existingGate
      };
      return candidate;
    }).filter(Boolean);
  }));
  const rankedCandidates = await attachVideoMediaResolutions(candidatesBySet.flat());
  return {
    ok: true,
    threshold: VIDEO_CURATION_CANDIDATE_THRESHOLD,
    candidates: rankedCandidates.sort((left, right) => (
      right.candidateScore - left.candidateScore
        || left.prioritySetLabel.localeCompare(right.prioritySetLabel)
        || left.sourceFileName.localeCompare(right.sourceFileName)
    ))
  };
}

async function saveVideoCurationGate(payload = {}, decidedBy = "") {
  const prioritySetId = cleanSheetWhitespace(payload.prioritySetId);
  const sourceFileId = cleanSheetWhitespace(payload.sourceFileId);
  const candidatesResult = await getVideoCurationCandidates();
  const candidate = candidatesResult.candidates.find(record => (
    record.prioritySetId === prioritySetId && record.sourceFileId === sourceFileId
  ));
  if (!candidate || (!candidate.isEligible && !candidate.gate)) {
    throw new Error("Video is not an eligible curation candidate.");
  }
  if (candidate.publicationRestricted && payload.decision === "ready_for_poetry_please") {
    throw new Error("A publication-restricted source cannot be prepared for Poetry Please.");
  }
  if (payload.decision === "ready_for_poetry_please" && !candidate.excerptRecordIds.length) {
    throw new Error("At least one excerpt must be pulled before sending this video to Poetry Please.");
  }
  if (payload.publishableAssetUrl && cleanSheetWhitespace(payload.publishableAssetUrl) !== cleanSheetWhitespace(candidate.gate?.publishableAssetUrl)) {
    throw new Error("Save video file links separately before changing the release decision.");
  }
  if (payload.decision === "ready_for_poetry_please") {
    const primary = candidate.mediaResolution?.assets?.find(a=>a.fileId===candidate.mediaResolution.primaryFileId);
    assertResolvedVideoMedia({...candidate,gate:{...candidate.gate,publishableAssetUrl:primary?.url}});
  }
  const result = await syncWeaverRuntimeDb("upsert_video_curation_gate", {
    gate: {
      ...candidate,
      decision: cleanSheetWhitespace(payload.decision),
      selectedExcerptRecordIds: candidate.gate?.selectedExcerptRecordIds?.length ? candidate.gate.selectedExcerptRecordIds : (payload.decision === "ready_for_poetry_please" ? candidate.excerptRecordIds : []),
      editingInstructions: String(payload.editingInstructions || ""),
      publishableAssetUrl: payload.decision === "ready_for_poetry_please"
        ? candidate.mediaResolution.assets.find(a=>a.fileId===candidate.mediaResolution.primaryFileId).url
        : candidate.gate?.publishableAssetUrl || "",
      note: String(payload.note || ""),
      decidedBy
    }
  });
  invalidateQueueSnapshots();
  await enqueueVideoPipeline(prioritySetId, sourceFileId, "gate_saved");
  return result;
}

async function resolveVideoCurationIdentity(payload, actor) {
  const prioritySetId = cleanSheetWhitespace(payload.prioritySetId);
  const sourceFileId = cleanSheetWhitespace(payload.sourceFileId);
  const candidates = await getVideoCurationCandidates(prioritySetId);
  const candidate = candidates.candidates.find(row => row.prioritySetId === prioritySetId && row.sourceFileId === sourceFileId);
  const review = prepareVideoIdentityReview(candidate, payload, actor);
  if (review.alreadyVerified) return { ok: true, changed: false, gate: candidate.gate };
  const original = await getDriveFileMetadata(review.sourceReviewFileId);
  if (!String(original.mimeType || "").startsWith("video/") || original.trashed
    || cleanSheetWhitespace(original.name) !== cleanSheetWhitespace(candidate.sourceFileName)) {
    throw new Error("The chosen reviewed file is unavailable or does not match this candidate's source metadata.");
  }
  const fileIds = [...new Set([sourceFileId, ...review.reviewSourceFileIds,
    ...(candidate.knownAssets || []).map(asset => asset.fileId)].map(cleanSheetWhitespace).filter(Boolean))];
  if (fileIds.length > 12) throw new Error("This lineage needs a separately scoped reconciliation.");
  const receipts = await Promise.all(fileIds.map(async fileId => {
    const sourceRecordId = `weaver:video:${fileId}`;
    const response = await fetch(`${poetryPleaseApiUrl.replace(/\/$/, "")}/internal/weaverVideoReceipt?sourceRecordId=${encodeURIComponent(sourceRecordId)}`, {
      headers: { "x-api-key": poetryPleaseApiKey }, signal: AbortSignal.timeout(15000)
    });
    const receipt = await response.json().catch(() => ({}));
    if (!response.ok) throw new Error(receipt.error || "Receiver lineage check failed.");
    assertVideoImportPreflight(receipt, sourceRecordId);
    return { ...receipt, checkedAtMs: Date.now() };
  }));
  const result = await syncWeaverRuntimeDb("resolve_video_curation_identity", {
    prioritySetId, sourceFileId, expectedGate: candidate.gate, review, receipts,
    checkedSourceFileIds: fileIds
  });
  if (!result.saved) throw new Error(result.reason || "The gate changed during identity review; reload and inspect it.");
  invalidateQueueSnapshots();
  await enqueueVideoPipeline(prioritySetId, sourceFileId, "identity_saved");
  return { ok: true, changed: true, gate: result.record };
}

async function handoffVideoCurationGate(payload = {}) {
  if (!poetryPleaseApiKey) throw new Error("POETRY_PLEASE_API_KEY is not configured.");
  const prioritySetId = cleanSheetWhitespace(payload.prioritySetId);
  const sourceFileId = cleanSheetWhitespace(payload.sourceFileId);
  const candidates = await getVideoCurationCandidates(prioritySetId);
  const candidate = candidates.candidates.find(item => item.prioritySetId === prioritySetId && item.sourceFileId === sourceFileId);
  if (!candidate?.gate) throw new Error("Save the video gate before sending it to Poetry Please.");
  const verifiedMedia = await videoResolutionService.verifySelected(candidate);
  if (payload.automatic && (candidate.reviewCount < VIDEO_AUTO_POLICY.minReviewers
    || candidate.baseScore < VIDEO_AUTO_POLICY.minScore || !candidate.excerptRecordIds.length)) {
    throw new Error("Automatic video policy changed before send; no video was sent.");
  }
  if (candidate.existingCanonicalVideoId) {
    throw new Error("This video already exists in Poetry Please. Register a verified rendition under its canonical video ID; the video import would replace its primary media.");
  }
  if (candidate.publicationRestricted) throw new Error("A publication-restricted source cannot be sent to Poetry Please.");
  if (!candidate.excerptRecordIds.length) throw new Error("At least one excerpt must be pulled before sending this video to Poetry Please.");
  const finalAssetUrl = cleanSheetWhitespace(candidate.gate.publishableAssetUrl);
  const publishableAssetMediaType = verifiedMedia.mediaType;
  const gate = { ...candidate.gate, publishableAssetMediaType };
  const record = buildWeaverVideoImport(candidate, gate);
  const receiptUrl = `${poetryPleaseApiUrl.replace(/\/$/, "")}/internal/weaverVideoReceipt?sourceRecordId=${encodeURIComponent(record.sourceRecordId)}`;
  const readReceiverReceipt = async () => {
    const response = await fetch(receiptUrl, {
      headers: { "x-api-key": poetryPleaseApiKey }, signal: AbortSignal.timeout(15000)
    });
    const body = await response.json().catch(() => ({}));
    if (!response.ok) throw new Error(body.error || `Poetry Please receipt lookup failed (${response.status}).`);
    return body;
  };
  const preflightReceipt = await readReceiverReceipt();
  const retryFailedProof = payload.retryFailed === true
    ? assertVideoRetryPreflight(preflightReceipt, record, candidate.gate) : null;
  if (!retryFailedProof) assertVideoImportPreflight(preflightReceipt, record.sourceRecordId);
  const claim = await syncWeaverRuntimeDb("claim_video_curation_handoff", {
    prioritySetId, sourceFileId, ...(retryFailedProof ? { retryFailedProof } : {})
  });
  if (!claim?.claimed) {
    return { ok: false, error: claim?.reason || "video_handoff_claim_failed", gate: claim?.record || null };
  }
  const attemptId = cleanSheetWhitespace(claim.record?.poetryPleaseHandoff?.attemptId);
  const persist = async update => {
    const finished = await syncWeaverRuntimeDb("finish_video_curation_handoff", {
      prioritySetId, sourceFileId, attemptId, poetryPleaseHandoff: update
    });
    if (!finished?.saved) throw new Error(finished?.reason || "video_handoff_finish_failed");
    return finished;
  };
  try {
    assertVideoClaimMatchesRecord(claim.record, record);
    if (retryFailedProof) {
      const rechecked = assertVideoRetryPreflight(await readReceiverReceipt(), record, {
        ...claim.record, poetryPleaseHandoff: claim.record.poetryPleaseHandoff.previousHandoff
      });
      if (rechecked.importLedgerId !== retryFailedProof.importLedgerId) throw new Error("Receiver attempt changed before retry.");
    }
  } catch (error) {
    const released = await syncWeaverRuntimeDb("release_video_curation_handoff_claim", {
      prioritySetId, sourceFileId, attemptId
    });
    if (!released?.released) throw new Error("Video gate changed and its unsent claim could not be released; reconcile this gate before another send.");
    throw error;
  }
  const endpoint = `${poetryPleaseApiUrl.replace(/\/$/, "")}/internal/weaverVideoImport`;
  try {
    const response = await fetch(endpoint, {
      method: "POST",
      headers: { "Content-Type": "application/json", "x-api-key": poetryPleaseApiKey },
      body: JSON.stringify(record), signal: AbortSignal.timeout(120000)
    });
    const body = await response.json().catch(() => ({}));
    const result = parsePoetryPleaseVideoImport(response, body, record.sourceRecordId, poetryPleaseApiUrl, {
      reviewCount: record.reviews.length,
      selectedExcerptIdCount: record.selectedExcerptRecordIds.length,
      footageConnections:record.footageConnections || []
    });
    if (result.ok) {
      try {
        assertVideoImportReadback(await readReceiverReceipt(), record, result);
      } catch (error) {
        const held = await persist({ ...result, status: "needs_reconciliation", ok: false,
          sourceRecordId: record.sourceRecordId, error: error.message, updatedAt: new Date().toISOString() });
        return { ok: false, status: "needs_reconciliation", error: error.message, gate: held.record };
      }
    }
    const saved = await persist({ ...result, sourceRecordId: record.sourceRecordId, updatedAt: new Date().toISOString() });
    return { ...result, gate: saved.record, poetryPlease: body };
  } catch (error) {
    await persist({ status: "needs_reconciliation", sourceRecordId: record.sourceRecordId, error: error.message, updatedAt: new Date().toISOString() }).catch(() => {});
    throw error;
  }
}

async function deliverVideoReviewContext(payload = {}) {
  if (!poetryPleaseApiKey) throw new Error("POETRY_PLEASE_API_KEY is not configured.");
  const prioritySetId = cleanSheetWhitespace(payload.prioritySetId);
  const sourceFileId = cleanSheetWhitespace(payload.sourceFileId);
  if (!prioritySetId || !sourceFileId) throw new Error("Choose an exact video candidate.");
  const candidates = await getVideoCurationCandidates(prioritySetId);
  const candidate = candidates.candidates.find(row => row.prioritySetId === prioritySetId && row.sourceFileId === sourceFileId);
  if (!candidate) throw new Error("Video candidate not found.");
  const call = async (path, body) => {
    const response = await fetch(`${poetryPleaseApiUrl.replace(/\/$/, "")}/internal/${path}`, {
      method: body ? "POST" : "GET",
      headers: { "x-api-key": poetryPleaseApiKey, ...(body ? { "Content-Type": "application/json" } : {}) },
      ...(body ? { body: JSON.stringify(body) } : {}), signal: AbortSignal.timeout(15000)
    });
    const result = await response.json().catch(() => ({}));
    if (!response.ok) throw new Error(result.error || `Poetry Please context request failed (${response.status}).`);
    return result;
  };
  return syncVideoReviewContext(candidate, {
    readReceipt: id => call(`weaverVideoReceipt?sourceRecordId=${encodeURIComponent(id)}`),
    postContext: record => call("weaverVideoContext", record)
  });
}

async function inspectVideoReceiverState(prioritySetId, sourceFileId) {
  if (!poetryPleaseApiKey) throw new Error("POETRY_PLEASE_API_KEY is not configured.");
  if (!prioritySetId || !sourceFileId) throw new Error("Choose an exact video candidate.");
  const result = await getVideoCurationCandidates(prioritySetId);
  const candidate = result.candidates.find(item => item.prioritySetId === prioritySetId && item.sourceFileId === sourceFileId);
  if (!candidate) throw new Error("Video candidate not found.");
  const read = async path => {
    const response = await fetch(`${poetryPleaseApiUrl.replace(/\/$/, "")}/internal/${path}`, {
      headers: { "x-api-key": poetryPleaseApiKey }, signal: AbortSignal.timeout(15000)
    });
    const body = await response.json().catch(() => ({}));
    if (!response.ok) throw Object.assign(new Error(body.error || `Poetry Please read failed (${response.status}).`), {status:response.status,code:body.error});
    return body;
  };
  const receipt = await read(`weaverVideoReceipt?sourceRecordId=${encodeURIComponent(candidate.videoRecordId)}`);
  const summary = summarizeVideoReceiverState(candidate, receipt);
  if (!summary.received) return { ok: true, checkedAt: new Date().toISOString(), receiver: summary };
  const versions = await readVideoRenditions(candidate,summary.canonicalVideoId,read);
  return { ok: true, checkedAt: new Date().toISOString(), receiver: summarizeVideoReceiverState(candidate, receipt, versions), readiness: receipt.readiness || null, receipt };
}

async function refreshVideoCurationReceipt(payload = {}, checkedBy = "") {
  if (!poetryPleaseApiKey) throw new Error("POETRY_PLEASE_API_KEY is not configured.");
  const prioritySetId = cleanSheetWhitespace(payload.prioritySetId);
  const sourceFileId = cleanSheetWhitespace(payload.sourceFileId);
  if (!prioritySetId || !sourceFileId) throw new Error("A saved video gate is required.");
  const result = await syncWeaverRuntimeDb("get_video_curation_gates", { prioritySetId, sourceFileId });
  const gate = result?.records?.[0];
  const handoff = gate?.poetryPleaseHandoff;
  if (handoff?.status !== "sent_to_poetry_please" || !handoff.sourceRecordId || !handoff.canonicalVideoId) {
    throw new Error("This gate has no accepted Poetry Please handoff to refresh.");
  }
  const url = `${poetryPleaseApiUrl.replace(/\/$/, "")}/internal/weaverVideoReceipt?sourceRecordId=${encodeURIComponent(handoff.sourceRecordId)}`;
  const response = await fetch(url, { headers: { "x-api-key": poetryPleaseApiKey } });
  const receipt = await response.json().catch(() => ({}));
  if (!response.ok) throw new Error(receipt.error || "Poetry Please receipt lookup failed.");
  const saved = await syncWeaverRuntimeDb("refresh_video_curation_receipt", {
    prioritySetId, sourceFileId, attemptId: handoff.attemptId || "", checkedBy,
    receipt: parsePoetryPleaseVideoReceipt(receipt, gate),
  });
  if (!saved?.saved) throw new Error(saved?.reason || "Receipt changed; refresh the gate before trying again.");
  invalidateQueueSnapshots();
  await enqueueVideoPipeline(prioritySetId, sourceFileId, "receipt_refreshed");
  return { ok: true, gate: saved.record };
}

async function enqueueVideoPipeline(prioritySetId, sourceFileId, trigger) {
  try {
    const result = await syncWeaverRuntimeDb("enqueue_video_pipeline", {prioritySetId, sourceFileId, trigger});
    return result?.ok ? {status: "queued_for_pipeline", policy: VIDEO_AUTO_POLICY} : {status: "needs_attention", error: result?.error || "Pipeline wakeup could not be recorded"};
  } catch(error) {
    // The source save is already durable; the scheduled full scan also sees it.
    return {status:"needs_attention",error:String(error.message).slice(0,500)};
  }
}

async function inspectVideoPipelineCandidate(candidate, {claimHostedDownload = () => true} = {}) {
  const read = async path => {
    const response = await fetch(`${poetryPleaseApiUrl.replace(/\/$/, "")}/internal/${path}`, {
      headers:{"x-api-key":poetryPleaseApiKey},signal:AbortSignal.timeout(15000)});
    const body = await response.json().catch(()=>({}));
    if (!response.ok) throw Object.assign(new Error(body.error||`Receiver check failed (${response.status})`), {status:response.status,code:body.error});
    return body;
  };
  const receipt = await read(`weaverVideoReceipt?sourceRecordId=${encodeURIComponent(candidate.videoRecordId)}`);
  const summary = summarizeVideoReceiverState(candidate,receipt);
  const versions = summary.received ? await readVideoRenditions(candidate,summary.canonicalVideoId,read) : null;
  const inspection = {receiver:summarizeVideoReceiverState(candidate,receipt,versions),readiness:receipt.readiness||null,receipt};
  if (receipt.received && !applyVideoPipelineReceiver(localVideoPipelineState(candidate),candidate,inspection).mediaReady) {
    inspection.hostedMedia = await inspectExistingHostedVideo(candidate,receipt,
      {db:syncWeaverRuntimeDb,claimDownload:claimHostedDownload});
  }
  if (!receipt?.received || !candidate.gate) return inspection;
  const gate = candidate.gate, handoff = gate.poetryPleaseHandoff || {};
  if (["sending","failed","needs_reconciliation"].includes(handoff.status)) {
    const result = await syncWeaverRuntimeDb("reconcile_video_pipeline_gate", {expectedGate:gate,receipt});
    if (!result?.saved) inspection.reconciliationPending = true;
  } else if (handoff.status === "sent_to_poetry_please") {
    await refreshAcceptedVideoReceipt({candidate,receipt,
      db:syncWeaverRuntimeDb,parseReceipt:parsePoetryPleaseVideoReceipt});
  }
  return inspection;
}

async function runScheduledVideoExcerptDeliveries(options = {}) {
  return runVideoExcerptDeliveries({
    db:(action,payload)=>syncWeaverRuntimeDb(action,payload),
    loadApproved:async()=>{
      const result = await getApprovedExcerptsExportFromSheets();
      if (!result?.ok) throw new Error("Current authoritative approvals unavailable");
      return (result.records||[]).map(buildExcerptHandoffFromApprovedExportRecord).filter(Boolean);
    },
    canSend:async record=>{
      const source = buildPoetryPleaseExcerptRecord(record);
      if (!source || source.invalid) throw new Error(source?.error || "Approved source incomplete");
      const gates = (await syncWeaverRuntimeDb("get_video_curation_gates", {})).records || [];
      const related = gates.filter(g => (g.sourceReviewFileId||g.sourceFileId) === source.sourceVideoFileId);
      if (related.some(g=>g.publicationRestricted || g.releaseStatus || ["hold","reject"].includes(g.decision))) return "";
      const canonical = poetryPleaseVideoIdForSourceFile(source.sourceVideoFileId,gates);
      if (canonical) return canonical;
      return (await resolveRegisteredExcerptVideoSource(source))?.canonicalVideoId || "";
    },
    send:async(record,parent)=>{
      const result = await handoffApprovedExcerptsToPoetryPlease([record], {expectedCanonicalVideoId:parent});
      const matches = (result.results||[]).filter(row=>row.recordId===record.recordId);
      return matches.length===1 ? matches[0] : {ok:false,error:"Missing exact excerpt acknowledgement; reconcile before retry"};
    },
    inspect:record=>inspectExcerptHandoffReceipt(record.recordId,"weaver:scheduled-excerpt",true,30000),
    ...options
  });
}

async function runVideoPipeline({dryRun = false, trigger = "scheduled"} = {}) {
  if (dryRun) {
    const result = await getVideoCurationCandidates();
    const states = result.candidates.map(candidate => localVideoPipelineState(candidate));
    const excerptQueue = await syncWeaverRuntimeDb("get_video_excerpt_delivery_queue", {});
    if (!excerptQueue.ok) throw new Error("Durable excerpt queue unavailable");
    const excerptDelivery = (excerptQueue.records||[]).reduce((counts,r)=>(counts[r.delivery.state]=(counts[r.delivery.state]||0)+1,counts),{});
    const preview = {ok:true,dryRun:true,excerptDelivery,scopeChecks:await videoResolutionService.previewScopes(),policy:VIDEO_AUTO_POLICY,count:states.length,
      stages:states.reduce((out,state)=>(out[state.stage]=(out[state.stage]||0)+1,out),{})};
    console.log("[video-resolution-preview]",JSON.stringify(preview));
    return preview;
  }
  const claim = await syncWeaverRuntimeDb("claim_video_pipeline", {trigger});
  const pipelineStartedAt = Date.now();
  if (!claim?.claimed) return {ok:true,skipped:true,reason:claim?.reason||"runner_active"};
  let states = [];
  try {
    let excerptDelivery;
    try { excerptDelivery = await runScheduledVideoExcerptDeliveries(); }
    catch(error) { excerptDelivery = {ok:false,error:String(error.message).slice(0,500)}; }
    const [result, previous] = await Promise.all([getVideoCurationCandidates(), syncWeaverRuntimeDb("get_video_pipeline", {})]);
    if (!previous.ok) throw new Error("Pipeline state could not be read");
    const resolution = await videoResolutionService.prepare(result.candidates);
    let hostedDownloads = 0;
    const run = await advanceVideoPipeline({candidates:resolution.candidates,previous:previous.records,
      budgetMs:Math.max(30000,260000-(Date.now()-pipelineStartedAt)),
      inspect:candidate=>inspectVideoPipelineCandidate(candidate,{claimHostedDownload:()=>hostedDownloads++ === 0}),
      deliver:candidate=>autoAdvanceVideoCuration(candidate.prioritySetId,candidate.sourceFileId)});
    states = run.states;
    const summary = {policy:VIDEO_AUTO_POLICY,excerptDelivery,resolutionsChecked:resolution.checked,checked:run.checked,sends:run.sends,count:states.length,
      stages:states.reduce((out,state)=>(out[state.stage]=(out[state.stage]||0)+1,out),{})};
    const saved = await syncWeaverRuntimeDb("save_video_pipeline", {token:claim.token,states,summary,completeScan:true});
    if (!saved?.ok) throw new Error(saved?.error||"Pipeline state save failed");
    console.log("[video-pipeline]",JSON.stringify(summary));
    return {ok:true,...summary};
  } catch(error) {
    await syncWeaverRuntimeDb("save_video_pipeline", {token:claim.token,states:[],summary:{error:String(error.message).slice(0,500)}}).catch(()=>{});
    throw error;
  }
}

async function getPublicVideoPipeline(prioritySetId = "") {
  const result = await syncWeaverRuntimeDb("get_video_pipeline", {prioritySetId});
  if (!result.ok) throw new Error("Pipeline state could not be read");
  return {ok:true,schemaVersion:"1",policy:VIDEO_AUTO_POLICY,records:result.records.map(state=>publicVideoPipelineState(state))};
}

async function autoAdvanceVideoCuration(prioritySetId, sourceFileId) {
  const candidates = await getVideoCurationCandidates(prioritySetId);
  const candidate = candidates.candidates.find(item => item.sourceFileId === sourceFileId);
  if (!candidate || candidate.publicationRestricted || candidate.candidateScore < VIDEO_AUTO_POLICY.minScore || !candidate.excerptRecordIds.length) return null;
  if (candidate.reviewCount < VIDEO_AUTO_POLICY.minReviewers || candidate.gate?.poetryPleaseHandoff?.status) return null;
  if (candidate.gate?.decision !== "ready_for_poetry_please") return null;
  assertResolvedVideoMedia(candidate);
  if (candidate.existingCanonicalVideoId) return {status:"ready_for_poetry_please",requiresExistingCanonicalReconciliation:true};
  const handoff = await handoffVideoCurationGate({prioritySetId,sourceFileId,automatic:true});
  return {status:handoff.ok?"sent_to_poetry_please":"already_started",...handoff};
}

async function savePriorityVideoReview(payload = {}) {
  const set = PRIORITY_VIDEO_SETS.get(cleanSheetWhitespace(payload.prioritySetId));
  if (!set) throw new Error("Unknown priority video set.");
  const sourceFileId = cleanSheetWhitespace(payload.sourceFileId);
  const reviewerEmail = cleanSheetWhitespace(payload.email || payload.reviewerEmail).toLowerCase();
  if (!sourceFileId || !reviewerEmail) throw new Error("Video review requires a source file and reviewer email.");
  const folderFiles = await listVideoSetFiles(set);
  const file = folderFiles.find(candidate => (
    cleanSheetWhitespace(candidate.id) === sourceFileId
    && isPriorityVideoFileIncluded(candidate, set)
  ));
  if (!file) {
    throw new Error("The selected video is not in the requested priority set.");
  }
  const videoReleaseStatus = getPriorityVideoReleaseStatus(file.name, set, sourceFileId);
  const sourceMedia = videoFileMediaType(set, file, await getVideoSetMediaType(set));
  const result = await syncWeaverRuntimeDb("upsert_curation_review", {
    review: {
      ...payload,
      reviewerEmail,
      prioritySetId: set.id,
      sourceFolderId: set.folderId,
      ...sourceMedia,
      sourceFileId,
      sourceFileName: cleanSheetWhitespace(file.name),
      videoReleaseStatus,
      publicationRestricted: Boolean(videoReleaseStatus),
      sourceVideoUrl: cleanSheetWhitespace(file.webViewLink) || `https://drive.google.com/file/d/${encodeURIComponent(sourceFileId)}/view`
    }
  });
  if (!result?.ok) throw new Error(result?.error || "Video review could not be saved.");
  try {
    result.autoHandoff = await enqueueVideoPipeline(set.id, videoFamilyForFile(sourceFileId,set.id)?.sourceFileId || sourceFileId, "review_saved");
  } catch (error) {
    result.autoHandoff = { status: "needs_attention", error: error.message };
  }
  return result;
}

function chooseBestDriveFolderImageFile(files = []) {
  if (!Array.isArray(files) || files.length === 0) {
    return null;
  }

  return files
    .slice()
    .sort((left, right) => {
      const leftTime = Date.parse(left?.createdTime || "") || 0;
      const rightTime = Date.parse(right?.createdTime || "") || 0;
      if (leftTime !== rightTime) {
        return rightTime - leftTime;
      }
      return String(right?.name || "").localeCompare(String(left?.name || ""));
    })[0] || null;
}

function buildAuthorMatchTokens(author) {
  const withoutParens = String(author || "").replace(/\([^)]*\)/g, " ");
  return Array.from(new Set(
    normalizeDriveMatchText(withoutParens)
      .split(/\s+/)
      .filter(token => token.length >= 3)
  ));
}

function chooseMatchingDriveFolderImageFile(files = [], record = null) {
  if (!Array.isArray(files) || files.length === 0 || !record) {
    return null;
  }

  const titleNeedle = normalizeDriveMatchText(record.poemTitle || "");
  const authorTokens = buildAuthorMatchTokens(record.author || "");
  const scored = files.map(file => {
    const haystack = normalizeDriveMatchText(file?.name || "");
    let score = 0;

    if (titleNeedle && haystack.includes(titleNeedle)) {
      score += 200;
    }

    authorTokens.forEach(token => {
      if (haystack.includes(token)) {
        score += 25;
      }
    });

    if (String(file?.mimeType || "").startsWith("image/")) {
      score += 5;
    }

    return { file, score };
  }).sort((left, right) => {
    if (left.score !== right.score) {
      return right.score - left.score;
    }
    const leftTime = Date.parse(left.file?.createdTime || "") || 0;
    const rightTime = Date.parse(right.file?.createdTime || "") || 0;
    return rightTime - leftTime;
  });

  return scored[0]?.score > 0 ? scored[0].file : null;
}

async function hydrateGraphicsFolderAssets(records = []) {
  const folderIds = Array.from(new Set(records
    .map(record => extractGoogleDriveFolderId(record?.assetLinkUrl || record?.assetPreviewUrl || ""))
    .filter(Boolean)));

  if (folderIds.length === 0) {
    return records;
  }

  const folderFilesById = new Map();
  await Promise.all(folderIds.map(async folderId => {
    try {
      folderFilesById.set(folderId, await listDriveFolderImageFiles(folderId));
    } catch (_error) {
      folderFilesById.set(folderId, []);
    }
  }));

  const repairedWrites = [];
  const hydratedRecords = records.map(record => {
    const folderUrl = cleanSheetWhitespace(record?.assetLinkUrl || record?.assetPreviewUrl || "");
    const folderId = extractGoogleDriveFolderId(folderUrl);
    if (!folderId) {
      return record;
    }

    const chosenFile = chooseMatchingDriveFolderImageFile(folderFilesById.get(folderId) || [], record)
      || chooseBestDriveFolderImageFile(folderFilesById.get(folderId) || []);
    if (!chosenFile) {
      return {
        ...record,
        assetFolderUrl: folderUrl,
        assetLinkUrl: folderUrl,
        assetPreviewUrl: ""
      };
    }

    const repairedAssetUrl = cleanSheetWhitespace(chosenFile.webViewLink) || `https://drive.google.com/file/d/${encodeURIComponent(chosenFile.id)}/view`;
    const repairedPreviewUrl = cleanSheetWhitespace(chosenFile.thumbnailLink) || buildDrivePreviewUrl(chosenFile.id);
    const sheetRow = parseInt(record?.sheetRow, 10) || 0;
    if (sheetRow > 1) {
      repairedWrites.push({
        range: `'${pigCompletedGraphicsSheetName.replace(/'/g, "''")}'!G${sheetRow}:H${sheetRow}`,
        values: [[repairedAssetUrl, repairedPreviewUrl]]
      });
    }

    return {
      ...record,
      assetFolderUrl: folderUrl,
      assetLinkUrl: repairedAssetUrl,
      assetPreviewUrl: repairedPreviewUrl
    };
  });

  if (repairedWrites.length > 0) {
    await batchUpdateSheetValuesServer(repairedWrites);
  }

  return hydratedRecords;
}

function chooseDriveFolderImportMatch(files, openRequests, metadata = {}, completedRecords = []) {
  const usedRequestIds = new Set();
  const matches = [];
  const unmatched = [];
  const duplicates = [];
  const booksByAuthor = buildAuthorBookCardinality(openRequests);
  const completedBooksByAuthor = buildAuthorBookCardinality(completedRecords);
  const completedByDriveFileId = new Map();

  completedRecords.forEach(record => {
    const assetFileId = extractGoogleDriveFileId(record.assetLinkUrl || "");
    if (!assetFileId || completedByDriveFileId.has(assetFileId)) return;
    completedByDriveFileId.set(assetFileId, record);
  });

  files.forEach(file => {
    const exactCompletedRecord = cleanSheetWhitespace(file.id)
      ? completedByDriveFileId.get(cleanSheetWhitespace(file.id)) || null
      : null;
    if (exactCompletedRecord) {
      duplicates.push({
        fileId: file.id,
        fileName: file.name,
        mimeType: file.mimeType || "",
        assetUrl: cleanSheetWhitespace(file.webViewLink) || `https://drive.google.com/file/d/${encodeURIComponent(file.id)}/view`,
        assetPreviewUrl: cleanSheetWhitespace(file.thumbnailLink) || buildDrivePreviewUrl(file.id),
        graphicsRequestId: exactCompletedRecord.graphicsRequestId,
        queueSheetRow: exactCompletedRecord.queueSheetRow || "",
        recordId: exactCompletedRecord.recordId || "",
        author: exactCompletedRecord.author,
        poemTitle: exactCompletedRecord.poemTitle,
        bookTitle: exactCompletedRecord.bookTitle,
        quoteText: exactCompletedRecord.quoteText || "",
        reason: "This exact Drive file is already returned to Weaver.",
        existingAssetUrl: exactCompletedRecord.assetLinkUrl || "",
        existingAssetPreviewUrl: exactCompletedRecord.assetPreviewUrl || ""
      });
      return;
    }

    const scoredCandidates = openRequests
      .map(record => ({
        record,
        ...scoreDriveFolderFileAgainstRequest(file.name, record, {
          shortenerByBookKey: metadata.shortenerByBookKey,
          booksByAuthor
        })
      }))
      .filter(candidate => candidate.score > 0)
      .sort((left, right) => right.score - left.score);

    const byRequestId = new Map();
    scoredCandidates.forEach(candidate => {
      const requestId = cleanSheetWhitespace(candidate.record.graphicsRequestId);
      if (!requestId) return;
      const existing = byRequestId.get(requestId);
      if (!existing || candidate.score > existing.score) {
        byRequestId.set(requestId, candidate);
      }
    });

    const candidates = Array.from(byRequestId.values()).sort((left, right) => right.score - left.score);

    if (!candidates.length) {
      const completedCandidates = completedRecords
        .map(record => ({
          record,
          ...scoreDriveFolderFileAgainstRequest(file.name, record, {
            shortenerByBookKey: metadata.shortenerByBookKey,
            booksByAuthor: completedBooksByAuthor
          })
        }))
        .filter(candidate => candidate.score > 0)
        .sort((left, right) => right.score - left.score);
      const bestCompleted = completedCandidates[0] || null;
      const runnerUpCompleted = completedCandidates[1] || null;
      const clearlyBestCompleted = !runnerUpCompleted || (bestCompleted.score - runnerUpCompleted.score >= 15);
      if (bestCompleted && bestCompleted.score >= 45 && clearlyBestCompleted) {
        duplicates.push({
          fileId: file.id,
          fileName: file.name,
          mimeType: file.mimeType || "",
          assetUrl: cleanSheetWhitespace(file.webViewLink) || `https://drive.google.com/file/d/${encodeURIComponent(file.id)}/view`,
          assetPreviewUrl: cleanSheetWhitespace(file.thumbnailLink) || buildDrivePreviewUrl(file.id),
          graphicsRequestId: bestCompleted.record.graphicsRequestId,
          queueSheetRow: bestCompleted.record.queueSheetRow || "",
          recordId: bestCompleted.record.recordId || "",
          author: bestCompleted.record.author,
          poemTitle: bestCompleted.record.poemTitle,
          bookTitle: bestCompleted.record.bookTitle,
          quoteText: bestCompleted.record.quoteText || "",
          reason: "Already returned to Weaver under another matching graphic file.",
          existingAssetUrl: bestCompleted.record.assetLinkUrl || "",
          existingAssetPreviewUrl: bestCompleted.record.assetPreviewUrl || ""
        });
        return;
      }
      unmatched.push({
        fileId: file.id,
        fileName: file.name,
        mimeType: file.mimeType || "",
        assetUrl: cleanSheetWhitespace(file.webViewLink) || `https://drive.google.com/file/d/${encodeURIComponent(file.id)}/view`,
        assetPreviewUrl: cleanSheetWhitespace(file.thumbnailLink) || buildDrivePreviewUrl(file.id),
        reason: "No open queue row matched the filename safely."
      });
      return;
    }

    const best = candidates[0];
    const runnerUp = candidates[1] || null;
    const uniquePoemHit = candidates.filter(candidate => candidate.score >= 45).length === 1;
    const safeEnough =
      best.score >= 65 ||
      (best.score >= 45 && uniquePoemHit && (best.hasBook || best.hasAuthor || !runnerUp));
    const clearlyBest = !runnerUp || (best.score - runnerUp.score >= 15);

    if (!safeEnough || !clearlyBest) {
      unmatched.push({
        fileId: file.id,
        fileName: file.name,
        mimeType: file.mimeType || "",
        assetUrl: cleanSheetWhitespace(file.webViewLink) || `https://drive.google.com/file/d/${encodeURIComponent(file.id)}/view`,
        assetPreviewUrl: cleanSheetWhitespace(file.thumbnailLink) || buildDrivePreviewUrl(file.id),
        reason: "Filename matched too ambiguously to mark as made safely.",
        topScore: best.score,
        candidates: candidates.slice(0, 6).map(candidate => ({
          graphicsRequestId: candidate.record.graphicsRequestId,
          queueSheetRow: candidate.record.queueSheetRow,
          recordId: candidate.record.recordId,
          author: candidate.record.author,
          poemTitle: candidate.record.poemTitle,
          bookTitle: candidate.record.bookTitle,
          quoteText: candidate.record.quoteText,
          score: candidate.score,
          reasons: candidate.reasons
        }))
      });
      return;
    }

    if (usedRequestIds.has(best.record.graphicsRequestId)) {
      unmatched.push({
        fileId: file.id,
        fileName: file.name,
        reason: "Another file in this folder already matched the same request."
      });
      return;
    }

    usedRequestIds.add(best.record.graphicsRequestId);
    matches.push({
      fileId: file.id,
      fileName: file.name,
      mimeType: file.mimeType || "",
      assetUrl: cleanSheetWhitespace(file.webViewLink) || `https://drive.google.com/file/d/${encodeURIComponent(file.id)}/view`,
      assetPreviewUrl: cleanSheetWhitespace(file.thumbnailLink) || buildDrivePreviewUrl(file.id),
      graphicsRequestId: best.record.graphicsRequestId,
      queueSheetRow: best.record.queueSheetRow,
      recordId: best.record.recordId,
      author: best.record.author,
      poemTitle: best.record.poemTitle,
      bookTitle: best.record.bookTitle,
      quoteText: best.record.quoteText,
      reason: best.reasons.join(", ")
    });
  });

  const matchedRequestIds = new Set(matches.map(match => cleanSheetWhitespace(match.graphicsRequestId)).filter(Boolean));
  const unmatchedRequests = openRequests
    .filter(record => !matchedRequestIds.has(cleanSheetWhitespace(record.graphicsRequestId)))
    .map(record => ({
      graphicsRequestId: record.graphicsRequestId,
      queueSheetRow: record.queueSheetRow,
      recordId: record.recordId,
      author: record.author,
      poemTitle: record.poemTitle,
      bookTitle: record.bookTitle,
      quoteText: record.quoteText
    }));

  return { matches, unmatched, unmatchedRequests };
}

async function previewDriveFolderImport(folderUrl) {
  const folderId = extractGoogleDriveFolderId(folderUrl);
  const fileId = folderId ? "" : extractGoogleDriveFileId(folderUrl);
  if (!folderId && !fileId) {
    return { ok: false, error: "That does not look like a valid Google Drive folder or file link." };
  }

  let sourceType = "folder";
  let sourceId = folderId;
  let sourceName = "";
  let files = [];

  if (folderId) {
    const folder = await getDriveFolderMetadata(folderId);
    sourceName = cleanSheetWhitespace(folder?.name) || "";
    files = await listDriveFolderImageFiles(folderId);
  } else {
    sourceType = "file";
    sourceId = fileId;
    const file = await getDriveFileMetadata(fileId);
    if (!String(file?.mimeType || "").startsWith("image/")) {
      return {
        ok: false,
        error: "That Drive file is not an image, so Weaver cannot import it into Graphics QC."
      };
    }
    sourceName = cleanSheetWhitespace(file?.name) || "";
    files = [file];
  }

  const [openRequests, completionRows, metadata] = await Promise.all([
    getPigGraphicsRequests("all"),
    readPigCompletedGraphicsRows(),
    loadDriveImportBookMetadata()
  ]);
  const completedRecords = completionRows
    .map((row, index) => buildPigQcRecordFromSheetRow(row, index))
    .filter(Boolean);
  const { matches, unmatched, unmatchedRequests, duplicates } = chooseDriveFolderImportMatch(files, openRequests, metadata, completedRecords);

  return {
    ok: true,
    version: `${appVersion}-service-account`,
    sourceType,
    folderId: folderId || "",
    fileId: fileId || "",
    folderName: sourceName,
    folderUrl: cleanSheetWhitespace(folderUrl),
    imageCount: files.length,
    matches,
    duplicates,
    unmatched,
    unmatchedRequests
  };
}

async function applyDriveFolderImport(folderUrl, manualSelections = {}, options = {}) {
  const preview = await previewDriveFolderImport(folderUrl);
  if (!preview.ok) {
    return preview;
  }

  const manualMatches = [];
  const manualSelectionMap = manualSelections && typeof manualSelections === "object" ? manualSelections : {};
  const expectedSafeMatchCount = Math.max(0, parseInt(options.expectedSafeMatchCount, 10) || 0);
  const attemptedCount = expectedSafeMatchCount + Object.keys(manualSelectionMap).filter(key => cleanSheetWhitespace(manualSelectionMap[key])).length;
  const usedRequestIds = new Set((preview.matches || []).map(match => cleanSheetWhitespace(match.graphicsRequestId)).filter(Boolean));
  const unmatchedRequestById = new Map(
    (preview.unmatchedRequests || [])
      .map(request => [cleanSheetWhitespace(request.graphicsRequestId), request])
      .filter(([requestId]) => requestId)
  );
  (preview.unmatched || []).forEach(item => {
    const selectedRequestId = cleanSheetWhitespace(manualSelectionMap[item.fileId]);
    if (!selectedRequestId || usedRequestIds.has(selectedRequestId)) return;
    let selected = null;
    if (Array.isArray(item.candidates)) {
      selected = item.candidates.find(candidate => cleanSheetWhitespace(candidate.graphicsRequestId) === selectedRequestId) || null;
    }
    if (!selected) {
      selected = unmatchedRequestById.get(selectedRequestId) || null;
    }
    if (!selected) return;
    usedRequestIds.add(selectedRequestId);
    manualMatches.push({
      fileId: item.fileId,
      fileName: item.fileName,
      mimeType: item.mimeType || "",
      assetUrl: item.assetUrl || "",
      assetPreviewUrl: item.assetPreviewUrl || "",
      graphicsRequestId: selected.graphicsRequestId,
      queueSheetRow: selected.queueSheetRow,
      recordId: selected.recordId || "",
      author: selected.author,
      poemTitle: selected.poemTitle,
      bookTitle: selected.bookTitle,
      quoteText: selected.quoteText || "",
      reason: "manual selection"
    });
  });

  const metadata = await loadDriveImportBookMetadata().catch(() => ({
    shortenerByBookKey: new Map()
  }));
  const allMatches = [...(preview.matches || []), ...manualMatches];

  if (!allMatches.length) {
    return {
      ok: false,
      error: "No safe or manually confirmed Drive-link matches were found to import."
    };
  }

  const completions = [];
  for (const match of allMatches) {
    const canonicalLabel = buildGraphicsImportLabel(match, metadata.shortenerByBookKey);
    const canonicalFileName = `${canonicalLabel}.png`;
    let finalFileName = cleanSheetWhitespace(match.fileName) || canonicalFileName;

    if (cleanSheetWhitespace(match.fileId) && finalFileName !== canonicalFileName) {
      try {
        await updateDriveFileName(match.fileId, canonicalFileName);
        finalFileName = canonicalFileName;
      } catch {
        finalFileName = cleanSheetWhitespace(match.fileName) || canonicalFileName;
      }
    }

    completions.push({
      completionId: buildDriveFolderImportCompletionId(match.fileId),
      requestId: match.graphicsRequestId,
      author: match.author,
      poemTitle: match.poemTitle,
      bookTitle: match.bookTitle,
      quoteText: match.quoteText,
      assetUrl: match.assetUrl,
      assetPreviewUrl: match.assetPreviewUrl,
      sourceRecordId: match.recordId,
      sourceSheetRow: match.queueSheetRow,
      productionNotes: `Imported from Drive folder "${preview.folderName || preview.folderId}" as "${finalFileName}"`,
      completedAt: new Date().toISOString(),
      sourceTool: "Drive folder import"
    });
  }

  const result = await upsertPigCompletedGraphics(completions);
  return {
    ...result,
    attemptedCount,
    importedCount: completions.length,
    skippedCount: Math.max(0, attemptedCount - completions.length),
    manualMatchCount: manualMatches.length,
    folderId: preview.folderId,
    folderName: preview.folderName
  };
}

function getSheetExcerptReviewDecision(row) {
  const config = SHEET_SOURCE_CONFIG.columnMap;
  const explicitDecision = cleanSheetWhitespace(row[config.excerptReviewDecision - 1]).toUpperCase();
  if (explicitDecision) return explicitDecision;

  const statusIndicator = cleanSheetWhitespace(row[config.statusIndicator - 1]).toUpperCase();
  if (statusIndicator === "NEEDS_CORRECTION") return "NEEDS_CORRECTION";

  return "";
}

function isPendingSheetReview(reviewDecision) {
  return !cleanSheetWhitespace(reviewDecision);
}

function buildCatalogValidationPayload(row) {
  const config = SHEET_SOURCE_CONFIG.columnMap;
  const status = cleanSheetWhitespace(row[config.validationStatus - 1]);
  if (!status) {
    return null;
  }

  const globalBook = cleanSheetWhitespace(row[config.validationGlobalMatchBook - 1]);
  const globalAuthor = cleanSheetWhitespace(row[config.validationGlobalMatchAuthor - 1]);
  const globalPoem = cleanSheetWhitespace(row[config.validationGlobalMatchPoem - 1]);

  return {
    status,
    bookCanonicalTitle: cleanSheetWhitespace(row[config.validationCanonicalBook - 1]),
    bookCanonicalAuthor: cleanSheetWhitespace(row[config.validationCanonicalAuthor - 1]),
    matchedPoemTitle: cleanSheetWhitespace(row[config.validationMatchedPoemTitle - 1]),
    bookPrimarySourceFormat: cleanSheetWhitespace(row[config.validationPrimarySourceFormat - 1]),
    globalExcerptMatch: globalBook || globalAuthor || globalPoem
      ? {
          book_title: globalBook,
          author: globalAuthor,
          poem_title: globalPoem
        }
      : null,
    validatedAt: cleanSheetWhitespace(row[config.validationValidatedAt - 1])
  };
}

function buildPendingRecordFromSheetRow(row, index, canonicalBookAuthorMap = null) {
  const config = SHEET_SOURCE_CONFIG.columnMap;
  const isVideoIntake = cleanSheetWhitespace(row[2]).toLowerCase() === "add a quote from a video";
  const rawVideoAuthor = isVideoIntake ? (row[9] || "").toString() : "";
  const rawVideoTitle = isVideoIntake ? (row[11] || "").toString() : "";
  const rawVideoExcerpt = isVideoIntake ? (row[12] || "").toString() : "";
  const rawVideoBookTitle = isVideoIntake ? cleanSheetWhitespace(row[13] || "") : "";
  const rawExcerptText = (row[config.excerpt - 1] || rawVideoExcerpt).toString();
  const excerptText = (row[config.correctedExcerpt - 1] || rawExcerptText).toString();
  const cleanedExcerptText = cleanSheetWhitespace(excerptText);
  const excluded = isSheetYes(row[config.exclude - 1]);
  const reviewDecision = getSheetExcerptReviewDecision(row);
  const rawBookTitle = cleanSheetWhitespace(row[config.bookTitle - 1]) || rawVideoBookTitle;
  const bookTitle = cleanSheetWhitespace(row[config.correctedBookTitle - 1]) || rawBookTitle;
  const noteMeta = parseIntakeMetadataFromNotes(row[8] || "");
  const bookMeta = resolvePublishingBookMeta(bookTitle, bookTitle);

  if ((!bookTitle && !isVideoIntake) || !cleanedExcerptText || excluded || !isPendingSheetReview(reviewDecision)) {
    return null;
  }

  return {
    sourceRow: SHEET_SOURCE_CONFIG.startRow + index,
    recordId: cleanSheetWhitespace(row[config.recordId - 1]) || `weaver:row-${SHEET_SOURCE_CONFIG.startRow + index}`,
    intakeMode: isVideoIntake ? "video" : "book",
    intakeLabel: cleanSheetWhitespace(row[2]),
    author: resolveGraphicsAuthor(row[config.correctedAuthor - 1] || row[config.author - 1] || rawVideoAuthor, bookTitle, canonicalBookAuthorMap),
    title: (row[config.correctedTitle - 1] || row[config.title - 1] || rawVideoTitle).toString(),
    rawAuthor: resolveGraphicsAuthor(row[config.author - 1] || rawVideoAuthor, rawBookTitle, canonicalBookAuthorMap),
    rawTitle: (row[config.title - 1] || rawVideoTitle).toString(),
    rawBookTitle,
    rawExcerptText,
    correctedAuthor: (row[config.correctedAuthor - 1] || "").toString(),
    correctedTitle: (row[config.correctedTitle - 1] || "").toString(),
    correctedBookTitle: (row[config.correctedBookTitle - 1] || "").toString(),
    correctedExcerpt: (row[config.correctedExcerpt - 1] || "").toString(),
    poemKey: cleanSheetWhitespace(row[config.poemKey - 1]),
    bookTitle,
    excerptText,
    releaseCatalog: noteMeta.releaseCatalog || cleanSheetWhitespace(bookMeta?.releaseCatalog),
    bookShortener: noteMeta.bookShortener || cleanSheetWhitespace(bookMeta?.bookShortener),
    contentType: noteMeta.contentType || "EXC",
    sourceEvent: isVideoIntake ? (cleanSheetWhitespace(row[17]) || noteMeta.sourceEvent || "") : "",
    sourceVideoUrl: isVideoIntake ? (noteMeta.sourceVideoUrl || "") : "",
    sourceVideoFileId: isVideoIntake ? extractGoogleDriveFileId(noteMeta.sourceVideoUrl) : "",
    socialMediaHandle: noteMeta.socialMediaHandle || "",
    bookPrimarySourceFormat: cleanSheetWhitespace(row[config.validationPrimarySourceFormat - 1]),
    catalogValidation: buildCatalogValidationPayload(row)
  };
}

function resolveExcerptPoemKey(key, source, excerptText) {
  const suppliedKey = cleanSheetWhitespace(key);
  if (suppliedKey) {
    return { poemKey: suppliedKey, poemKeySource: cleanSheetWhitespace(source) || null };
  }
  const seedKey = poemKeyForExcerptText(excerptText);
  return { poemKey: seedKey, poemKeySource: seedKey ? POEM_KEY_SEED_SOURCE : null };
}

function buildApprovedExcerptExportRecordFromSheetRow(row, index, canonicalBookAuthorMap = null) {
  const config = SHEET_SOURCE_CONFIG.columnMap;
  const isVideoIntake = cleanSheetWhitespace(row[2]).toLowerCase() === "add a quote from a video";
  const rawVideoAuthor = isVideoIntake ? (row[9] || "").toString() : "";
  const rawVideoTitle = isVideoIntake ? (row[11] || "").toString() : "";
  const rawVideoExcerpt = isVideoIntake ? (row[12] || "").toString() : "";
  const rawVideoBookTitle = isVideoIntake ? cleanSheetWhitespace(row[13] || "") : "";
  const excerptText = (row[config.correctedExcerpt - 1] || (isVideoIntake ? rawVideoExcerpt : row[config.excerpt - 1]) || "").toString();
  const cleanedExcerptText = cleanSheetWhitespace(excerptText);
  const excluded = isSheetYes(row[config.exclude - 1]);
  const reviewDecision = getSheetExcerptReviewDecision(row);
  const explicitDecision = cleanSheetWhitespace(row[config.excerptReviewDecision - 1]).toUpperCase();
  const bookTitle = cleanSheetWhitespace(row[config.correctedBookTitle - 1]) || (isVideoIntake
    ? rawVideoBookTitle
    : cleanSheetWhitespace(row[config.bookTitle - 1]));
  const approvedForUse = (row[config.approved - 1] || "").toString().trim().toUpperCase() === "Y";
  const approvedForExcerpt = isAcceptedExcerptReviewDecision(explicitDecision) || approvedForUse;
  const noteMeta = parseIntakeMetadataFromNotes(row[8] || "");

  if ((!bookTitle && !isVideoIntake) || !cleanedExcerptText || excluded || !approvedForExcerpt) {
    return null;
  }
  if (reviewDecision === "REJECT" || reviewDecision === "NEEDS_CORRECTION") {
    return null;
  }

  const sourceRow = SHEET_SOURCE_CONFIG.startRow + index;
  const sourceRecordId = cleanSheetWhitespace(row[config.recordId - 1]) || `weaver:row-${sourceRow}`;
  const author = resolveGraphicsAuthor(
    row[config.correctedAuthor - 1] || (isVideoIntake ? rawVideoAuthor : row[config.author - 1]) || "",
    bookTitle,
    canonicalBookAuthorMap
  );
  const poemTitle = (row[config.correctedTitle - 1] || (isVideoIntake ? rawVideoTitle : row[config.title - 1]) || "").toString();
  const sourceEvent = cleanSheetWhitespace(row[17]) || noteMeta.sourceEvent || null;
  const curationRating = isVideoIntake ? (noteMeta.curationRating || null) : null;
  const curationLegacyScore = isVideoIntake ? noteMeta.curationLegacyScore : null;
  const curationNotes = isVideoIntake ? (noteMeta.curationNotes || null) : null;
  const validationStatus = cleanSheetWhitespace(row[config.validationStatus - 1]);
  // Validation helpers are suggestions, not approved identity. Historical helper
  // cells can contain shifted record IDs/credits; retain the effective reviewed
  // source (including explicit correction overrides) in both export projections.
  const canonicalAuthor = author;
  const canonicalPoemTitle = poemTitle;
  const canonicalBookTitle = bookTitle;
  const duplicateGroupId = (row[config.duplicateGroupId - 1] || "").toString();
  if (isVideoIntake && duplicateGroupId.startsWith("video-exact:")) return null;
  const createdTimestamp = cleanSheetWhitespace(row[0]);
  const normalizedTimestamp = parseChicagoSheetTimestampToIso(createdTimestamp);
  const lineCount = excerptText
    ? excerptText.split(/\r?\n/).map(line => line.trim()).filter(Boolean).length
    : 0;
  const correctionApplied = Boolean(
    cleanSheetWhitespace(row[config.correctedAuthor - 1])
    || cleanSheetWhitespace(row[config.correctedTitle - 1])
    || cleanSheetWhitespace(row[config.correctedBookTitle - 1])
    || cleanSheetWhitespace(row[config.correctedExcerpt - 1])
  );
  const bookMeta = resolvePublishingBookMeta(bookTitle, canonicalBookTitle);
  const poetryPleaseStatus = cleanSheetWhitespace(row[config.excerptPoetryPleaseStatus - 1]);
  const poetryPleaseUpdatedAt = cleanSheetWhitespace(row[config.excerptPoetryPleaseUpdatedAt - 1]);
  const poetryPleaseNote = String(row[config.excerptPoetryPleaseNote - 1] || "");

  return {
    sourceKind: "weaver",
    sourceRecordId,
    sourceRow,
    ...resolveExcerptPoemKey(row[config.poemKey - 1], "catalog", excerptText),
    sourceApprovedAt: normalizedTimestamp,
    sourceUpdatedAt: normalizedTimestamp,
    sourceEvent,
    sourceEventLabel: sourceEvent,
    sourceVideoUrl: isVideoIntake ? (noteMeta.sourceVideoUrl || null) : null,
    sourceVideoFileId: isVideoIntake ? extractGoogleDriveFileId(noteMeta.sourceVideoUrl) : null,
    curationRating,
    curationLegacyScore,
    curationNotes,
    curation: isVideoIntake ? {
      rating: curationRating,
      legacyScore: curationLegacyScore,
      notes: curationNotes
    } : null,
    author,
    poemTitle,
    bookTitle,
    excerptText,
    approval: {
      reviewDecision: isAcceptedExcerptReviewDecision(explicitDecision) || approvedForUse ? "approve" : explicitDecision.toLowerCase(),
      approvedForUse: approvedForExcerpt,
      approvedForQuoteImage: approvedForUse,
      approvedForGraphics: approvedForUse
    },
    status: {
      excluded: false,
      needsCorrection: false,
      correctionApplied,
      validationStatus,
      duplicateGroupId
    },
    canonical: {
      canonicalAuthor,
      canonicalPoemTitle,
      canonicalBookTitle,
      catalogMatchId: "",
      libraryMatchId: ""
    },
    metadata: {
      wordCount: cleanedExcerptText ? cleanedExcerptText.split(/\s+/).length : 0,
      lineCount,
      updatedAt: normalizedTimestamp,
      sourceEvent,
      sourceEventLabel: sourceEvent,
      curationRating,
      curationLegacyScore
    },
    contentType: noteMeta.contentType || "EXC",
    socialMediaHandle: noteMeta.socialMediaHandle || "",
    instagramHandle: noteMeta.socialMediaHandle || "",
    igHandle: noteMeta.socialMediaHandle || "",
    bookShortener: noteMeta.bookShortener || bookMeta?.bookShortener || "",
    bookLink: "",
    releaseCatalog: noteMeta.releaseCatalog || bookMeta?.releaseCatalog || "",
    driveLink: "",
    sourceUrl: "",
    poetryPleaseStatus,
    poetryPleaseUpdatedAt,
    poetryPleaseNote,
    sourcePayload: {}
  };
}

function buildCorrectionRecordFromSheetRow(row, index, canonicalBookAuthorMap = null) {
  const config = SHEET_SOURCE_CONFIG.columnMap;
  const isVideoIntake = cleanSheetWhitespace(row[2]).toLowerCase() === "add a quote from a video";
  const rawExcerptText = (row[config.excerpt - 1] || (isVideoIntake ? row[12] : "") || "").toString();
  const correctedExcerptText = (row[config.correctedExcerpt - 1] || "").toString();
  const excerptText = correctedExcerptText || rawExcerptText;
  const cleanedExcerptText = cleanSheetWhitespace(excerptText);
  const reviewDecision = getSheetExcerptReviewDecision(row);
  const rawBookTitle = cleanSheetWhitespace(row[config.bookTitle - 1] || (isVideoIntake ? row[13] : ""));
  const correctedBookTitle = (row[config.correctedBookTitle - 1] || "").toString();
  const bookTitle = cleanSheetWhitespace(correctedBookTitle || rawBookTitle);

  if ((!bookTitle && !isVideoIntake) || !cleanedExcerptText || reviewDecision !== "NEEDS_CORRECTION" || isSheetYes(row[config.exclude - 1])) {
    return null;
  }

  const rawAuthor = resolveGraphicsAuthor(row[config.author - 1] || (isVideoIntake ? row[9] : "") || "", rawBookTitle, canonicalBookAuthorMap);
  const rawTitle = (row[config.title - 1] || (isVideoIntake ? row[11] : "") || "").toString();
  const correctedAuthor = (row[config.correctedAuthor - 1] || "").toString();
  const correctedTitle = (row[config.correctedTitle - 1] || "").toString();

  const noteMeta = parseIntakeMetadataFromNotes(row[8] || "");
  return {
    sourceRow: SHEET_SOURCE_CONFIG.startRow + index,
    recordId: cleanSheetWhitespace(row[config.recordId - 1]) || `weaver:row-${SHEET_SOURCE_CONFIG.startRow + index}`,
    intakeMode: isVideoIntake ? "video" : "book",
    intakeLabel: cleanSheetWhitespace(row[2]),
    poemKey: cleanSheetWhitespace(row[config.poemKey - 1]),
    sourceEvent: isVideoIntake ? (cleanSheetWhitespace(row[17]) || noteMeta.sourceEvent || "") : "",
    sourceVideoUrl: isVideoIntake ? (noteMeta.sourceVideoUrl || "") : "",
    sourceVideoFileId: isVideoIntake ? extractGoogleDriveFileId(noteMeta.sourceVideoUrl) : "",
    author: correctedAuthor || rawAuthor,
    title: correctedTitle || rawTitle,
    bookTitle,
    excerptText,
    wordCount: cleanedExcerptText ? cleanedExcerptText.split(/\s+/).length : 0,
    approved: (row[config.approved - 1] || "").toString(),
    statusIndicator: cleanSheetWhitespace(row[config.statusIndicator - 1]),
    quoteCreatedQc: (row[config.quoteCreatedQc - 1] || "").toString(),
    correctionNote: (row[config.correctionNote - 1] || "").toString(),
    excludeRaw: (row[config.exclude - 1] || "").toString(),
    duplicateGroupId: (row[config.duplicateGroupId - 1] || "").toString(),
    exactPullCount: parseSheetInteger(row[config.exactPullCount - 1]),
    pending: false,
    excerptReviewDecision: reviewDecision,
    useForQi: (row[config.approved - 1] || "").toString() === "Y",
    useForInt: isSheetYes(row[config.useForInt - 1]),
    useForGraphicsQi: (row[config.approved - 1] || "").toString() === "Y",
    useForPhotos: isSheetYes(row[config.useForInt - 1]),
    correctedAuthor,
    correctedTitle,
    correctedBookTitle,
    correctedExcerpt: correctedExcerptText,
    rawAuthor,
    rawTitle,
    rawBookTitle,
    rawExcerptText,
    bookPrimarySourceFormat: cleanSheetWhitespace(row[config.validationPrimarySourceFormat - 1]),
    catalogValidation: buildCatalogValidationPayload(row)
  };
}

function summarizeBooks(records) {
  const byKey = new Map();

  records.forEach(record => {
    const title = cleanSheetWhitespace(record.bookTitle);
    const key = normalizeBookKey(title);
    if (!key) return;
    if (!byKey.has(key)) {
      byKey.set(key, { title, count: 0 });
    }
    const summary = byKey.get(key);
    summary.title = choosePreferredBookTitle(summary.title, title);
    summary.count += 1;
  });

  return Array.from(byKey.entries())
    .map(([key, summary]) => ({ key, title: summary.title, count: summary.count }))
    .sort((left, right) => left.title.localeCompare(right.title));
}

function formatChicagoTimestamp(date = new Date()) {
  const formatter = new Intl.DateTimeFormat("en-US", {
    timeZone: "America/Chicago",
    year: "numeric",
    month: "numeric",
    day: "numeric",
    hour: "numeric",
    minute: "2-digit",
    second: "2-digit",
    hour12: false
  });

  const parts = Object.fromEntries(
    formatter.formatToParts(date)
      .filter(part => part.type !== "literal")
      .map(part => [part.type, part.value])
  );

  return `${parts.month}/${parts.day}/${parts.year} ${parts.hour}:${parts.minute}:${parts.second}`;
}

function formatDateInChicagoParts(date) {
  const formatter = new Intl.DateTimeFormat("en-US", {
    timeZone: "America/Chicago",
    year: "numeric",
    month: "numeric",
    day: "numeric",
    hour: "numeric",
    minute: "2-digit",
    second: "2-digit",
    hour12: false
  });

  return Object.fromEntries(
    formatter.formatToParts(date)
      .filter(part => part.type !== "literal")
      .map(part => [part.type, part.value])
  );
}

function parseChicagoSheetTimestampToIso(value) {
  const text = cleanSheetWhitespace(value);
  if (!text) return "";

  const match = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})\s+(\d{1,2}):(\d{2}):(\d{2})$/);
  if (!match) return text;

  const [, month, day, year, hour, minute, second] = match;
  const mm = month.padStart(2, "0");
  const dd = day.padStart(2, "0");
  const hh = hour.padStart(2, "0");
  const offsets = ["-06:00", "-05:00"];

  for (const offset of offsets) {
    const candidate = new Date(`${year}-${mm}-${dd}T${hh}:${minute}:${second}${offset}`);
    if (Number.isNaN(candidate.getTime())) continue;
    const parts = formatDateInChicagoParts(candidate);
    if (
      parts.year === year
      && parts.month === String(Number(month))
      && parts.day === String(Number(day))
      && parts.hour === String(Number(hour))
      && parts.minute === minute
      && parts.second === second
    ) {
      return candidate.toISOString();
    }
  }

  return text;
}

function toUniqueSortedValues(values) {
  return Array.from(new Set(values.map(value => cleanSheetWhitespace(value)).filter(Boolean)))
    .sort((left, right) => left.localeCompare(right));
}

function normalizeAuthorSuggestionKey(value) {
  return cleanSheetWhitespace(value)
    .normalize("NFKD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/[’‘]/g, "'")
    .replace(/[“”]/g, "\"")
    .replace(/\s*&\s*/g, " and ")
    .replace(/,\s*age\s+\d+\b/gi, "")
    .replace(/\b(age)\s+\d+\b/gi, "")
    .replace(/[.,()]/g, "")
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();
}

function getAuthorSuggestionScore(value, sourcePriority = 1) {
  const text = cleanSheetWhitespace(value);
  if (!text) return -Infinity;

  let score = sourcePriority * 100;
  if (/[a-z]/.test(text) && /[A-Z]/.test(text)) score += 8;
  if (!/[a-z]/.test(text) && /[A-Z]/.test(text)) score -= 6;
  if (/^[A-Z][a-z]+(?:[\s'".-][A-Za-z][A-Za-z'".-]*)*$/.test(text)) score += 6;
  if (/, age \d+/i.test(text) || /\bage \d+\b/i.test(text)) score -= 8;
  if (/["“”]/.test(text)) score -= 6;
  if (/\d/.test(text)) score -= 4;
  if (/^[—–-]/.test(text)) score -= 20;
  if (/\b(curation batch|read by|written by)\b/i.test(text)) score -= 20;
  if (/&/.test(text)) score -= 2;
  if (/\band\b/i.test(text)) score += 1;
  if (/[()]/.test(text)) score -= 2;
  if (text.length > 40) score -= 2;
  return score;
}

function cleanAuthorSuggestion(value, { bookTitle = "" } = {}) {
  let cleaned = cleanSheetWhitespace(value)
    .replace(/^[—–-]+\s*/, "")
    .replace(/[’‘]/g, "'")
    .replace(/[“”]/g, "\"")
    .replace(/,\s*age\s+\d+\b/gi, "")
    .replace(/\b(age)\s+\d+\b/gi, "")
    .trim();

  const normalizedBook = normalizeBookKey(bookTitle)
    .replace(/\s*:\s*/g, ": ")
    .replace(/\s+/g, " ")
    .trim();
  if (normalizedBook.startsWith("poetry by chance")) {
    return "Taylor Mali";
  }
  if (normalizedBook === "tooth gaps in the archives" && normalizeAuthorSuggestionKey(cleaned).startsWith("francis")) {
    return "Francis Dylan Waguespack";
  }

  const authorAliases = new Map([
    ["read by taylor mali written bya 17 y/o named kohana", "Taylor Mali"]
  ]);
  const blockedAuthors = new Set([
    "addrianna allred addy lugo",
    "adrianna allred addy lugo"
  ]);

  const lower = cleaned.toLowerCase();
  if (!cleaned) return "";
  if (["n/a", "na", "other"].includes(lower)) return "";
  if (lower.startsWith("tab before")) return "";
  if (["authors multiple", "group piece", "poetryteacher"].includes(lower)) return "";
  if (lower.startsWith("group ")) return "";
  if (lower.startsWith("group piece")) return "";
  if (/\bcuration batch\b/i.test(cleaned)) return "";
  if (/\bread by\b/i.test(cleaned) || /\bwritten by\b/i.test(cleaned)) return "";
  if (cleaned.startsWith("\"") && cleaned.split(/\s+/).length > 4) return "";
  if (/[.!?].*[.!?]/.test(cleaned)) return "";
  if (cleaned.length > 80) return "";
  if (blockedAuthors.has(normalizeAuthorSuggestionKey(cleaned))) return "";

  const aliased = authorAliases.get(normalizeAuthorSuggestionKey(cleaned));
  if (aliased) return aliased;

  return cleaned;
}

function buildCleanAuthorSuggestions({ sourceRows = [], catalogBooks = [], publishingBooks = [] } = {}) {
  const byKey = new Map();
  const canonicalAuthorByBookKey = new Map();

  function registerCanonicalBookAuthor(bookTitle, author) {
    const normalizedTitle = normalizeBookKey(bookTitle);
    const cleanedAuthor = cleanAuthorSuggestion(author, { bookTitle });
    if (!normalizedTitle || !cleanedAuthor) return;
    canonicalAuthorByBookKey.set(normalizedTitle, cleanedAuthor);
  }

  publishingBooks.forEach(book => registerCanonicalBookAuthor(book.title, book.author));
  catalogBooks.forEach(book => registerCanonicalBookAuthor(book.title, book.author));

  function upsert(author, sourcePriority, bookTitle = "") {
    const canonicalForBook = canonicalAuthorByBookKey.get(normalizeBookKey(bookTitle));
    const cleaned = cleanAuthorSuggestion(canonicalForBook || author, { bookTitle });
    const key = normalizeAuthorSuggestionKey(cleaned);
    if (!key) return;

    const nextScore = getAuthorSuggestionScore(cleaned, sourcePriority);
    const current = byKey.get(key);
    if (!current || nextScore > current.score) {
      byKey.set(key, {
        value: cleaned,
        score: nextScore
      });
    }
  }

  sourceRows.forEach(row => upsert(row.author, 1, row.bookTitle));
  publishingBooks.forEach(book => upsert(book.author, 3, book.title));
  catalogBooks.forEach(book => upsert(book.author, 2, book.title));

  return Array.from(byKey.values())
    .map(entry => entry.value)
    .sort((left, right) => left.localeCompare(right));
}

async function getPublishingOrderBooks() {
  const range = `'${publishingOrderSheetName.replace(/'/g, "''")}'!A3:F`;
  const values = await fetchSheetValuesServer(range, {
    targetSpreadsheetId: publishingOrderSpreadsheetId
  });

  const books = values
    .map(row => {
      const lastName = cleanSheetWhitespace(row[0]);
      const firstName = cleanSheetWhitespace(row[1]);
      const releaseCatalog = cleanSheetWhitespace(row[2]);
      const bookShortener = cleanSheetWhitespace(row[3]);
      const bookTitle = cleanSheetWhitespace(row[4]);
      const pubDate = cleanSheetWhitespace(row[5]);
      const author = [firstName, lastName].filter(Boolean).join(" ").trim();
      if (!bookTitle) return null;
      return {
        title: bookTitle,
        author,
        bookShortener,
        releaseCatalog,
        pubDate
      };
    })
    .filter(Boolean);

  books.sort((left, right) => {
    const leftDate = left.pubDate || "";
    const rightDate = right.pubDate || "";
    if (leftDate && rightDate && leftDate !== rightDate) {
      return leftDate.localeCompare(rightDate);
    }
    return left.title.localeCompare(right.title);
  });

  return books;
}

function runIntakeCatalogLookup(payload) {
  return new Promise((resolve, reject) => {
    const child = spawn("python3", [path.join(__dirname, "intake_catalog_lookup.py")], {
      env: {
        ...process.env
      }
    });
    let stdout = "";
    let stderr = "";

    child.stdout.on("data", chunk => {
      stdout += chunk.toString();
    });
    child.stderr.on("data", chunk => {
      stderr += chunk.toString();
    });
    child.on("error", reject);
    child.on("close", code => {
      if (code !== 0) {
        reject(new Error(stderr || `intake_catalog_lookup.py exited with code ${code}`));
        return;
      }
      try {
        resolve(JSON.parse(stdout));
      } catch (error) {
        reject(error);
      }
    });

    child.stdin.write(JSON.stringify(payload || {}));
    child.stdin.end();
  });
}

async function getExcerptGatheringOptionsFromSheets() {
  const range = `'${sourceSheetName.replace(/'/g, "''")}'!Z2:AC`;
  const values = await fetchSheetValuesServer(range);
  const sourceRows = [];
  const books = [];

  values.forEach(row => {
    sourceRows.push({
      author: row[0] || "",
      bookTitle: row[3] || ""
    });
    books.push(row[3] || "");
  });

  const catalogResult = await runIntakeCatalogLookup({ action: "books" });
  const catalogBooks = Array.isArray(catalogResult?.books) ? catalogResult.books : [];
  let publishingBooks = [];
  let publishingBooksError = "";
  try {
    publishingBooks = await getPublishingOrderBooks();
  } catch (error) {
    publishingBooksError = error.message;
  }

  return {
    ok: true,
    version: `${appVersion}-service-account`,
    authors: buildCleanAuthorSuggestions({
      sourceRows,
      catalogBooks,
      publishingBooks
    }),
    books: toUniqueSortedValues(books),
    catalogBooks,
    catalogLookupStatus: catalogResult?.catalogLookupStatus || "unknown",
    catalogRevision: catalogResult?.catalogRevision || "",
    publishingBooks,
    publishingBookReadiness: buildPublishingBookReadiness(
      publishingBooks, catalogBooks, catalogResult?.catalogLookupStatus || "unknown"),
    publishingBooksError,
    fixPartOptions: [
      "The Quote",
      "The Poem Name",
      "The Author Name",
      "The Book Title",
      "Other"
    ]
  };
}

async function getExcerptGatheringPoemsForBook(bookTitle) {
  const result = await runIntakeCatalogLookup({
    action: "poems",
    bookTitle
  });
  return {
    ok: true,
    version: `${appVersion}-service-account`,
    ...result
  };
}

function buildExcerptGatheringAppendRow(payload = {}) {
  const mode = cleanSheetWhitespace(payload.mode).toLowerCase();
  const email = cleanSheetWhitespace(payload.email);
  if (!email) {
    throw new Error("Email is required.");
  }

  const row = new Array(19).fill("");
  row[0] = formatChicagoTimestamp();
  row[1] = email;

  if (mode === "book") {
    const author = cleanSheetWhitespace(payload.author);
    const title = cleanSheetWhitespace(payload.title);
    const quote = String(payload.quote || "").trim();
    if (!author || !title || !quote) {
      throw new Error("Book intake requires author, poem title, and quote.");
    }
    row[2] = "Add a quote from a book";
    row[3] = author;
    row[5] = title;
    row[6] = quote;
    row[7] = cleanSheetWhitespace(payload.bookTitle);
    row[8] = String(payload.notes || "").trim();
    // Write the retry identity in the append itself. A later column update can
    // fail or time out without making the newly inserted row undiscoverable.
    while (row.length < SHEET_SOURCE_CONFIG.columnMap.bookTitle) row.push("");
    row[SHEET_SOURCE_CONFIG.columnMap.recordId - 1] = cleanSheetWhitespace(payload.recordId);
    row[SHEET_SOURCE_CONFIG.columnMap.author - 1] = author;
    row[SHEET_SOURCE_CONFIG.columnMap.title - 1] = title;
    row[SHEET_SOURCE_CONFIG.columnMap.excerpt - 1] = quote;
    row[SHEET_SOURCE_CONFIG.columnMap.bookTitle - 1] = cleanSheetWhitespace(payload.bookTitle);
    return row;
  }

  if (mode === "video") {
    const author = cleanSheetWhitespace(payload.author);
    const quote = String(payload.quote || "").trim();
    const curationRating = normalizeCurationRating(payload.curationRating || payload.rating);
    if (!author || !quote) {
      throw new Error("Video intake requires author and quote.");
    }
    if (!curationRating) {
      throw new Error("Video intake requires a curation rating: dislike, meh, like, or moved_me.");
    }
    row[2] = "Add a quote from a video";
    row[9] = author;
    row[11] = cleanSheetWhitespace(payload.title);
    row[12] = quote;
    row[13] = cleanSheetWhitespace(payload.bookTitle);
    row[17] = cleanSheetWhitespace(payload.eventName);
    row[8] = [
      `Curation rating: ${curationRating}`,
      normalizeOptionalCurationScore(payload.curationLegacyScore) !== null
        ? `Curation legacy score: ${normalizeOptionalCurationScore(payload.curationLegacyScore)}`
        : "",
      cleanSheetWhitespace(payload.curationNotes)
        ? `Curation notes: ${cleanSheetWhitespace(payload.curationNotes)}`
        : "",
      cleanSheetWhitespace(payload.sourceVideoUrl)
        ? `Source video URL: ${cleanSheetWhitespace(payload.sourceVideoUrl)}`
        : "",
      isTruthyParam(payload.publicationRestricted)
        ? `Publication restriction: ${cleanSheetWhitespace(payload.videoReleaseStatus) || "restricted"}`
        : ""
    ].filter(Boolean).join("\n");
    return row;
  }

  throw new Error("Unsupported excerpt gathering mode.");
}

async function findExistingBookIntakeRow(recordId, payload) {
  if (!recordId) return 0;
  const config = SHEET_SOURCE_CONFIG.columnMap;
  const range = `'${sourceSheetName.replace(/'/g, "''")}'!Y2:AC`;
  const rows = await fetchSheetValuesServer(range);
  const matches = rows.flatMap((row, index) =>
    cleanSheetWhitespace(row[0]) === recordId ? [index + SHEET_SOURCE_CONFIG.startRow] : []);
  if (matches.length > 1) throw new Error(`Duplicate excerpt record ID ${recordId} needs operator review.`);
  if (!matches.length) return 0;
  const rowNumber = matches[0];
  const [saved = []] = await fetchSheetValuesServer(
    `'${sourceSheetName.replace(/'/g, "''")}'!A${rowNumber}:BM${rowNumber}`);
  const expectedFront = buildExcerptGatheringAppendRow({ ...payload, recordId }).slice(0, 9);
  const same = cleanSheetWhitespace(saved[config.author - 1]) === cleanSheetWhitespace(payload.author)
    && cleanSheetWhitespace(saved[config.title - 1]) === cleanSheetWhitespace(payload.title)
    && String(saved[config.excerpt - 1] || "").trim() === String(payload.quote || "").trim()
    && cleanSheetWhitespace(saved[config.bookTitle - 1]) === cleanSheetWhitespace(payload.bookTitle)
    && [1, 2, 3, 5, 6, 7, 8].every(index =>
      !String(saved[index] || "").trim()
      || String(saved[index]).trim() === String(expectedFront[index] || "").trim())
    && (!cleanSheetWhitespace(payload.poemKey)
      || !cleanSheetWhitespace(saved[config.poemKey - 1])
      || cleanSheetWhitespace(saved[config.poemKey - 1]) === cleanSheetWhitespace(payload.poemKey));
  if (!same) throw new Error(`Excerpt record ID ${recordId} already belongs to different content.`);
  const missingFront = [1, 2, 3, 5, 6, 7].some(index => !String(saved[index] || "").trim())
    || (String(payload.notes || "").trim() && !String(saved[8] || "").trim());
  if (missingFront) {
    console.warn(JSON.stringify({ event: "book_intake_partial_front_row", recordId,
      rowNumber, missingColumns: [1, 2, 3, 5, 6, 7, 8]
        .filter(index => !String(saved[index] || "").trim()).map(index => toA1Column(index + 1)) }));
    expectedFront[0] = saved[0] || expectedFront[0];
    await batchUpdateSheetValuesServer([{
      range: `'${sourceSheetName.replace(/'/g, "''")}'!A${rowNumber}:I${rowNumber}`,
      values: [expectedFront]
    }]);
    const [repaired = []] = await fetchSheetValuesServer(
      `'${sourceSheetName.replace(/'/g, "''")}'!A${rowNumber}:I${rowNumber}`);
    if (![1, 2, 3, 5, 6, 7].every(index =>
      String(repaired[index] || "").trim() === String(expectedFront[index] || "").trim())) {
      throw new Error(`Excerpt record ID ${recordId} front columns could not be repaired.`);
    }
  }
  if (cleanSheetWhitespace(payload.poemKey) && !cleanSheetWhitespace(saved[config.poemKey - 1])) {
    await batchUpdateSheetValuesServer([{
      range: `'${sourceSheetName.replace(/'/g, "''")}'!${toA1Column(config.poemKey)}${rowNumber}`,
      values: [[cleanSheetWhitespace(payload.poemKey)]]
    }]);
  }
  return rowNumber;
}

function buildExcerptRuntimeRecord(payload = {}, { sourceRow = 0, createdAt = "" } = {}) {
  const resolvedSourceRow = parseInt(sourceRow || payload.sourceRow, 10) || 0;
  const sourceRecordId = cleanSheetWhitespace(payload.recordId) || cleanSheetWhitespace(payload.sourceRecordId)
    || (resolvedSourceRow >= SHEET_SOURCE_CONFIG.startRow ? `weaver:row-${resolvedSourceRow}` : "");
  if (!sourceRecordId) {
    throw new Error("Excerpt runtime record requires a source record ID.");
  }
  const mode = cleanSheetWhitespace(payload.mode || payload.intakeMode).toLowerCase();
  const now = new Date().toISOString();
  return {
    sourceKind: "weaver",
    sourceRecordId,
    sourceRow: resolvedSourceRow,
    intakeMode: mode,
    intakeLabel: mode === "video" ? "Add a quote from a video" : "Add a quote from a book",
    submittedBy: cleanSheetWhitespace(payload.email || payload.submittedBy),
    author: cleanSheetWhitespace(payload.author),
    poemTitle: cleanSheetWhitespace(payload.title || payload.poemTitle),
    poemKey: cleanSheetWhitespace(payload.poemKey),
    poemKeySource: cleanSheetWhitespace(payload.poemKey) ? "catalog" : "",
    bookTitle: cleanSheetWhitespace(payload.bookTitle),
    excerptText: String(payload.quote || payload.excerptText || "").trim(),
    sourceEvent: cleanSheetWhitespace(payload.eventName || payload.sourceEvent),
    sourceVideoUrl: cleanSheetWhitespace(payload.sourceVideoUrl),
    sourceVideoSetId: cleanSheetWhitespace(payload.prioritySetId || payload.sourceVideoSetId),
    sourceVideoFolderId: cleanSheetWhitespace(payload.sourceFolderId || payload.sourceVideoFolderId),
    sourceVideoFileId: cleanSheetWhitespace(payload.sourceFileId || payload.sourceVideoFileId),
    sourceVideoFileName: cleanSheetWhitespace(payload.sourceFileName || payload.sourceVideoFileName),
    videoReleaseStatus: cleanSheetWhitespace(payload.videoReleaseStatus),
    publicationRestricted: isTruthyParam(payload.publicationRestricted),
    curationRating: normalizeCurationRating(payload.curationRating || payload.rating),
    curationLegacyScore: normalizeOptionalCurationScore(payload.curationLegacyScore),
    curationNotes: String(payload.curationNotes || "").trim(),
    notes: String(payload.notes || "").trim(),
    contentType: normalizeExcerptContentType(payload.contentType || "EXC"),
    releaseCatalog: cleanSheetWhitespace(payload.releaseCatalog),
    bookShortener: cleanSheetWhitespace(payload.bookShortener),
    socialMediaHandle: cleanSheetWhitespace(payload.socialMediaHandle || payload.instagramHandle || payload.igHandle),
    reviewDecision: normalizeReviewDecisionValue(payload.reviewDecision || payload.approval) === "RETURN_TO_REVIEW"
      ? "" : normalizeReviewDecisionValue(payload.reviewDecision || payload.approval),
    approvedForUse: isAcceptedExcerptReviewDecision(payload.reviewDecision || payload.approval),
    approvedForQuoteImage: isTruthyParam(payload.useForQi || payload.graphicsQi),
    approvedForGraphics: isTruthyParam(payload.useForQi || payload.graphicsQi),
    useForInt: isTruthyParam(payload.useForInt || payload.photos),
    excluded: isTruthyParam(payload.excluded),
    needsCorrection: normalizeReviewDecisionValue(payload.reviewDecision || payload.approval) === "NEEDS_CORRECTION",
    correctionNote: String(payload.correctionNote || "").trim(),
    correctedAuthor: cleanSheetWhitespace(payload.correctedAuthor),
    correctedPoemTitle: cleanSheetWhitespace(payload.correctedTitle || payload.correctedPoemTitle),
    correctedBookTitle: cleanSheetWhitespace(payload.correctedBookTitle),
    correctedExcerptText: String(payload.correctedExcerpt || payload.correctedExcerptText || ""),
    duplicateGroupId: cleanSheetWhitespace(payload.duplicateGroupId),
    canonicalExcerptRecordId: cleanSheetWhitespace(payload.canonicalExcerptRecordId),
    validation: payload.catalogValidation && typeof payload.catalogValidation === "object"
      ? payload.catalogValidation
      : {},
    sourcePayload: payload,
    createdAt: createdAt || now,
    updatedAt: now
  };
}

async function shadowExcerptRecordsToRuntime(records, { intakeOnly = false } = {}) {
  if (excerptStorageMode === "sheet" || !records.length) {
    return { ok: true, skipped: true, count: 0 };
  }
  try {
    return await syncWeaverRuntimeDb("upsert_excerpt_records", { records, intakeOnly });
  } catch (error) {
    if (excerptStorageMode === "firestore") {
      throw error;
    }
    return { ok: false, shadowWriteFailed: true, error: error.message };
  }
}

async function appendExcerptGatheringRow(payload = {}) {
  const mode = cleanSheetWhitespace(payload.mode).toLowerCase();
  const sourceRecordId = cleanSheetWhitespace(payload.recordId || payload.sourceRecordId)
    || `weaver:${randomUUID()}`;
  if (mode === "book") {
    const existingRow = await findExistingBookIntakeRow(sourceRecordId, payload);
    if (existingRow) {
      const runtimeDb = await shadowExcerptRecordsToRuntime([
        buildExcerptRuntimeRecord({ ...payload, recordId: sourceRecordId }, { sourceRow: existingRow })
      ], { intakeOnly: true });
      return { ok: true, version: `${appVersion}-service-account`, rowNumber: existingRow,
        recordId: sourceRecordId, intakeMode: mode, alreadySaved: true, runtimeDb };
    }
  }
  const selectedPoemKey = cleanSheetWhitespace(payload.mode).toLowerCase() === "book"
    ? cleanSheetWhitespace(payload.poemKey)
    : "";
  if (selectedPoemKey) {
    const selection = await runIntakeCatalogLookup({
      action: "verify",
      bookTitle: payload.bookTitle,
      poemTitle: payload.title,
      poemKey: selectedPoemKey
    });
    if (!selection?.ok) throw new Error(selection?.error || "Catalog poem selection is invalid.");
    await ensureExcerptPoetryPleaseColumnsServer();
  }
  let approvedMatch = null;
  if (cleanSheetWhitespace(payload.mode).toLowerCase() === "video") {
    try {
      const values = await getSourceSheetValuesCached();
      const approvedTextExcerpts = values
        .map((row, index) => cleanSheetWhitespace(row[2]).toLowerCase() === "add a quote from a video"
          ? null
          : buildApprovedExcerptExportRecordFromSheetRow(row, index))
        .filter(Boolean);
      approvedMatch = findApprovedTextExcerptMatch({
        author: payload.author,
        bookTitle: payload.bookTitle,
        poemTitle: payload.title,
        excerptText: payload.quote
      }, approvedTextExcerpts);
    } catch (error) {
      console.warn(`Video excerpt match unavailable; leaving pull for review: ${error.message}`);
    }
  }
  const normalizedPayload = {
    ...payload,
    poemKey: selectedPoemKey,
    recordId: sourceRecordId,
    ...(cleanSheetWhitespace(payload.mode).toLowerCase() === "video" ? {
      reviewDecision: "",
      approval: "",
      duplicateGroupId: "",
      canonicalExcerptRecordId: "",
      useForQi: false,
      graphicsQi: false
    } : {}),
    ...(approvedMatch ? {
      reviewDecision: "ACCEPT_SKIP_GRAPHIC",
      duplicateGroupId: `video-exact:${approvedMatch.sourceRecordId}`,
      canonicalExcerptRecordId: approvedMatch.sourceRecordId
    } : {})
  };
  if (mode === "book" && process.env.K_SERVICE) {
    const claim = await claimBookIntakeRecord({
      recordId: sourceRecordId,
      payload: normalizedPayload,
      token: await getServiceAccountAccessToken(),
      projectId: process.env.WEAVER_FIRESTORE_PROJECT_ID || "button-weaver-internal",
      databaseId: process.env.WEAVER_FIRESTORE_DATABASE_ID || "weaverledger"
    });
    if (claim.recoveredStaleClaim) {
      console.warn(JSON.stringify({ event: "book_intake_stale_claim_recovered", recordId: sourceRecordId }));
    }
    if (claim.recoveredStaleClaim || !claim.claimed) {
      const existingRow = await findExistingBookIntakeRow(sourceRecordId, normalizedPayload);
      if (existingRow) {
        const runtimeDb = await shadowExcerptRecordsToRuntime([
          buildExcerptRuntimeRecord(normalizedPayload, { sourceRow: existingRow })
        ], { intakeOnly: true });
        return { ok: true, version: `${appVersion}-service-account`, rowNumber: existingRow,
          recordId: sourceRecordId, intakeMode: mode, alreadySaved: true, runtimeDb };
      }
    }
    if (!claim.claimed) {
      throw new Error("This excerpt submission is already in progress or needs reconciliation. Retry shortly with the same submission; do not paste it as a new excerpt.");
    }
  }
  const rowValues = buildExcerptGatheringAppendRow(normalizedPayload);
  const response = await appendSheetValuesServer(
    `'${sourceSheetName.replace(/'/g, "''")}'!A:${mode === "book" ? "AC" : "S"}`,
    [rowValues], mode === "book" ? { timeoutMs: 30000 } : {});
  const updatedRange = cleanSheetWhitespace(response?.updates?.updatedRange || "");
  if (mode === "book") {
    console.info(JSON.stringify({ event: "book_intake_append_result", recordId: sourceRecordId,
      tableRange: cleanSheetWhitespace(response?.tableRange), updatedRange,
      updatedRows: response?.updates?.updatedRows, updatedColumns: response?.updates?.updatedColumns }));
  }
  const rowMatch = updatedRange.match(/![A-Z]+(\d+):/);
  const rowNumber = rowMatch ? Number(rowMatch[1]) : 0;

  if (rowNumber && (mode === "book" || mode === "video")) {
    const config = SHEET_SOURCE_CONFIG.columnMap;
    const writes = [
      {
        range: `'${sourceSheetName.replace(/'/g, "''")}'!${toA1Column(config.author)}${rowNumber}`,
        values: [[cleanSheetWhitespace(payload.author)]]
      },
      {
        range: `'${sourceSheetName.replace(/'/g, "''")}'!${toA1Column(config.title)}${rowNumber}`,
        values: [[cleanSheetWhitespace(payload.title)]]
      },
      {
        range: `'${sourceSheetName.replace(/'/g, "''")}'!${toA1Column(config.excerpt)}${rowNumber}`,
        values: [[String(payload.quote || "").trim()]]
      },
      {
        range: `'${sourceSheetName.replace(/'/g, "''")}'!${toA1Column(config.bookTitle)}${rowNumber}`,
        values: [[cleanSheetWhitespace(payload.bookTitle)]]
      }
    ];
    if (sourceRecordId) {
      writes.unshift({
        range: `'${sourceSheetName.replace(/'/g, "''")}'!${toA1Column(config.recordId)}${rowNumber}`,
        values: [[sourceRecordId]]
      });
    }
    if (selectedPoemKey) {
      writes.push({
        range: `'${sourceSheetName.replace(/'/g, "''")}'!${toA1Column(config.poemKey)}${rowNumber}`,
        values: [[selectedPoemKey]]
      });
    }
    if (approvedMatch) {
      writes.push(
        {
          range: `'${sourceSheetName.replace(/'/g, "''")}'!${toA1Column(config.approved)}${rowNumber}`,
          values: [["N"]]
        },
        {
          range: `'${sourceSheetName.replace(/'/g, "''")}'!${toA1Column(config.excerptReviewDecision)}${rowNumber}`,
          values: [["ACCEPT_SKIP_GRAPHIC"]]
        },
        {
          range: `'${sourceSheetName.replace(/'/g, "''")}'!${toA1Column(config.duplicateGroupId)}${rowNumber}`,
          values: [[normalizedPayload.duplicateGroupId]]
        }
      );
    }
    await batchUpdateSheetValuesServer(writes);
  }

  if (mode === "book") {
    const confirmedRow = await findExistingBookIntakeRow(sourceRecordId, normalizedPayload);
    if (!rowNumber || confirmedRow !== rowNumber) {
      throw new Error("Excerpt Sheet write could not be confirmed by record ID. Retry this submission.");
    }
  }

  const runtimeDb = await shadowExcerptRecordsToRuntime([
    buildExcerptRuntimeRecord(normalizedPayload, { sourceRow: rowNumber })
  ], { intakeOnly: mode === "book" });

  return {
    ok: true,
    version: `${appVersion}-service-account`,
    rowNumber,
    recordId: sourceRecordId,
    foldedIntoExcerptRecordId: approvedMatch?.sourceRecordId || null,
    intakeMode: mode,
    updatedRange,
    runtimeDb
  };
}

function approvedVideoFileIdsFromGates(gates = []) {
  return new Set(
    gates
      .filter(gate => cleanSheetWhitespace(gate.decision) === "ready_for_poetry_please")
      .flatMap(gate => [gate.sourceFileId, gate.sourceReviewFileId])
      .map(cleanSheetWhitespace)
      .filter(Boolean)
  );
}

async function getApprovedVideoFileIds() {
  const gateResult = await syncWeaverRuntimeDb("get_video_curation_gates", {});
  if (!gateResult?.ok) throw new Error("Video curation gates could not be loaded.");
  return approvedVideoFileIdsFromGates(gateResult.records || []);
}

function isVideoExcerptReleased(record, approvedVideoFileIds) {
  if (record.intakeMode !== "video") return true;
  return Boolean(record.sourceVideoFileId && approvedVideoFileIds.has(record.sourceVideoFileId));
}

async function getPendingRecordsFromSheets() {
  return getCachedQueueSnapshot("pending-records", async () => {
    const values = await getSourceSheetValuesCached();
    const canonicalBookAuthorMap = await getCanonicalGraphicsBookAuthorMap().catch(() => new Map());
    const approvedVideoFileIds = await getApprovedVideoFileIds();
    const records = values
      .map((row, index) => buildPendingRecordFromSheetRow(row, index, canonicalBookAuthorMap))
      .filter(record => record && isVideoExcerptReleased(record, approvedVideoFileIds));

    return {
      ok: true,
      version: `${appVersion}-service-account`,
      records
    };
  });
}

async function getPendingExcerptsForBookFromSheets(bookTitle) {
  const requestedKey = normalizeBookKey(bookTitle);
  const pending = await getPendingRecordsFromSheets();
  const excerpts = pending.records
    .filter(record => record && normalizeBookKey(record.bookTitle) === requestedKey);

  const preferredBookTitle = excerpts.reduce(
    (current, record) => choosePreferredBookTitle(current, record.bookTitle),
    cleanSheetWhitespace(bookTitle)
  );

  return {
    ok: true,
    version: `${appVersion}-service-account`,
    bookTitle: preferredBookTitle,
    excerpts
  };
}

async function getVideoExcerptApprovalProgressFromSheets() {
  const values = await getSourceSheetValuesCached();
  const byVideoFileId = new Map();
  const pulledTextsByVideoFileId = new Map();
  const approvedTextsByVideoFileId = new Map();
  for (const row of values) {
    if (cleanSheetWhitespace(row[2]).toLowerCase() !== "add a quote from a video") continue;
    const meta = parseIntakeMetadataFromNotes(row[8] || "");
    const sourceVideoFileId = extractGoogleDriveFileId(meta.sourceVideoUrl);
    if (!sourceVideoFileId) continue;
    const progress = byVideoFileId.get(sourceVideoFileId) || { sourceVideoFileId, pulledCount: 0, approvedCount: 0 };
    const excerptText = cleanSheetWhitespace(row[12] || row[SHEET_SOURCE_CONFIG.columnMap.excerpt - 1]).toLowerCase();
    if (excerptText && !isSheetYes(row[SHEET_SOURCE_CONFIG.columnMap.exclude - 1])) {
      const texts = pulledTextsByVideoFileId.get(sourceVideoFileId) || new Set();
      texts.add(excerptText);
      pulledTextsByVideoFileId.set(sourceVideoFileId, texts);
      progress.pulledCount = texts.size;
    }
    const decision = getSheetExcerptReviewDecision(row).toUpperCase();
    const approved = isAcceptedExcerptReviewDecision(decision)
      || cleanSheetWhitespace(row[SHEET_SOURCE_CONFIG.columnMap.approved - 1]).toUpperCase() === "Y";
    if (approved && decision !== "REJECT" && decision !== "NEEDS_CORRECTION"
      && !isSheetYes(row[SHEET_SOURCE_CONFIG.columnMap.exclude - 1])) {
      if (excerptText) {
        const texts = approvedTextsByVideoFileId.get(sourceVideoFileId) || new Set();
        texts.add(excerptText);
        approvedTextsByVideoFileId.set(sourceVideoFileId, texts);
        progress.approvedCount = texts.size;
      }
    }
    byVideoFileId.set(sourceVideoFileId, progress);
  }
  return { ok: true, videos: [...byVideoFileId.values()] };
}

let publishingBooksCache = null;

async function getPublishingBooksByKey() {
  if (publishingBooksCache) return publishingBooksCache;
  try {
    const books = await getPublishingOrderBooks();
    publishingBooksCache = new Map(
      books.map(book => [normalizeBookKey(book.title), book]).filter(([key]) => key)
    );
  } catch {
    publishingBooksCache = new Map();
  }
  return publishingBooksCache;
}

// Existing PP/source workflows retain their compatibility source. Catalog v2
// explicitly requests complete reconciliation and never invokes a sender.
async function getApprovedExcerptsExportFromSheets({ since = "" } = {}) {
  return getLegacyApprovedExcerptsExportFromSheets({ since });
}

async function getCatalogApprovedExcerptExport({ since = "" } = {}) {
  exportSince(since);
  const [source, approvedVideoFileIds, compatibility] = await Promise.all([
    syncWeaverRuntimeDb("get_excerpt_records", {}), getApprovedVideoFileIds(),
    getLegacyApprovedExcerptsExportFromSheets()
  ]);
  if (!source?.ok || !Array.isArray(source.records) || source.count !== source.records.length
      || !compatibility?.ok || !Array.isArray(compatibility.records)) {
    throw new Error("Complete approved excerpt sources are unavailable");
  }
  return { ...buildCatalogApprovalFeed({ legacyRecords: compatibility.records,
    runtimeSourceRecords: source.records, approvedVideoFileIds, since }),
    version: `${appVersion}-service-account`, backend: "weaver_source_reconciliation" };
}

async function getLegacyApprovedExcerptsExportFromSheets({ since = "" } = {}) {
  await getPublishingBooksByKey();
  const sinceValue = cleanSheetWhitespace(since);
  const values = await getSourceSheetValuesCached();
  const canonicalBookAuthorMap = await getCanonicalGraphicsBookAuthorMap().catch(() => new Map());
  const approvedVideoFileIds = await getApprovedVideoFileIds();
  const records = values
    .map((row, index) => {
      const isVideoIntake = cleanSheetWhitespace(row[2]).toLowerCase() === "add a quote from a video";
      if (isVideoIntake) {
        const noteMeta = parseIntakeMetadataFromNotes(row[8] || "");
        if (!approvedVideoFileIds.has(extractGoogleDriveFileId(noteMeta.sourceVideoUrl))) return null;
      }
      return buildApprovedExcerptExportRecordFromSheetRow(row, index, canonicalBookAuthorMap);
    })
    .filter(Boolean)
    .filter(record => !sinceValue || cleanSheetWhitespace(record.metadata?.updatedAt) >= sinceValue);

  return {
    ok: true,
    version: `${appVersion}-service-account`,
    sourceImportId: `weaver-approved-sync-${new Date().toISOString()}`,
    records
  };
}

async function getCorrectionBooksFromSheets() {
  const values = await getSourceSheetValuesCached();
  const canonicalBookAuthorMap = await getCanonicalGraphicsBookAuthorMap().catch(() => new Map());
  const records = values
    .map((row, index) => buildCorrectionRecordFromSheetRow(row, index, canonicalBookAuthorMap))
    .filter(Boolean);

  return {
    ok: true,
    version: `${appVersion}-service-account`,
    books: summarizeCorrectionSelections(records)
  };
}

async function getCorrectionsForBookFromSheets(bookTitle) {
  const range = `'${sourceSheetName.replace(/'/g, "''")}'!A2:BM`;
  const values = await fetchSheetValuesServer(range);
  const canonicalBookAuthorMap = await getCanonicalGraphicsBookAuthorMap().catch(() => new Map());
  const excerpts = values
    .map((row, index) => buildCorrectionRecordFromSheetRow(row, index, canonicalBookAuthorMap))
    .filter(record => record && matchesCorrectionSelection(record, bookTitle));

  const preferredBookTitle = String(bookTitle).startsWith("__video_event__:")
    ? excerpts[0]?.sourceEvent || "Unassigned event" : excerpts.reduce(
    (current, record) => choosePreferredBookTitle(current, record.bookTitle),
    cleanSheetWhitespace(bookTitle)
  );

  return {
    ok: true,
    version: `${appVersion}-service-account`,
    bookTitle: preferredBookTitle,
    excerpts
  };
}

function summarizeCorrectionSelections(records) {
  const books = summarizeBooks(records);
  const events = new Map();
  for (const record of records) {
    if (record.intakeMode !== "video") continue;
    const event = record.sourceEvent || "Unassigned event";
    if (!events.has(event)) events.set(event, { title: `Video excerpts — ${event}`, value: `__video_event__:${encodeURIComponent(event)}`, count: 0 });
    events.get(event).count++;
  }
  return [...books, ...Array.from(events.values()).sort((a, b) => a.title.localeCompare(b.title))];
}

function matchesCorrectionSelection(record, selection) {
  if (String(selection).startsWith("__video_event__:")) {
    const event = decodeURIComponent(String(selection).slice("__video_event__:".length));
    return record.intakeMode === "video" && (record.sourceEvent || "Unassigned event") === event;
  }
  return normalizeBookKey(record.bookTitle) === normalizeBookKey(selection);
}

function getGraphicsSheetName(mode) {
  return cleanSheetWhitespace(mode).toLowerCase() === "cleanup"
    ? graphicsCleanupSheetName
    : graphicsQueueSheetName;
}

async function getGraphicsQcStateMapFromSheets() {
  await ensureCleanupQcColumnsServer();
  const range = `'${graphicsCleanupSheetName.replace(/'/g, "''")}'!J2:L`;
  const values = await fetchSheetValuesServer(range);
  const state = new Map();

  values.forEach((row, index) => {
    state.set(String(index + 2), {
      decision: cleanSheetWhitespace(row[0]),
      note: (row[1] || "").toString(),
      updatedAt: cleanSheetWhitespace(row[2])
    });
  });

  return state;
}

async function getPigCompletedGraphicsBooks() {
  const rows = await readPigCompletedGraphicsRows();
  const canonicalBookAuthorMap = await getCanonicalGraphicsBookAuthorMap();
  const runtimeState = await getRuntimeGraphicsState(rows.map(row => row[PIG_COMPLETION_COLUMNS.completionId - 1]));
  const handoffState = await getRuntimeGraphicsHandoffState(
    rows.map(row => cleanSheetWhitespace(row[PIG_COMPLETION_COLUMNS.requestId - 1]))
  );
  const records = rows
    .map((row, index) => overlayRuntimeHandoffState(
      overlayRuntimeGraphicsState(buildPigQcRecordFromSheetRow(row, index, canonicalBookAuthorMap), runtimeState),
      handoffState
    ))
    .filter(Boolean);

  return summarizeBooks(records);
}

async function getPigCompletedGraphicsRecordsForBook(bookTitle) {
  const requestedKey = normalizeBookKey(bookTitle);
  const rows = await readPigCompletedGraphicsRows();
  const canonicalBookAuthorMap = await getCanonicalGraphicsBookAuthorMap();
  const runtimeState = await getRuntimeGraphicsState(rows.map(row => row[PIG_COMPLETION_COLUMNS.completionId - 1]));
  const handoffState = await getRuntimeGraphicsHandoffState(
    rows.map(row => cleanSheetWhitespace(row[PIG_COMPLETION_COLUMNS.requestId - 1]))
  );
  return rows
    .map((row, index) => overlayRuntimeHandoffState(
      overlayRuntimeGraphicsState(buildPigQcRecordFromSheetRow(row, index, canonicalBookAuthorMap), runtimeState),
      handoffState
    ))
    .filter(record => record && normalizeBookKey(record.bookTitle) === requestedKey);
}

function buildPoetryPleaseGraphicRecord(record) {
  const qcDecision = cleanSheetWhitespace(record.graphicsQcDecision).toUpperCase();
  const assetUrl = cleanSheetWhitespace(record.assetLinkUrl);
  if (qcDecision !== "APPROVE" || !assetUrl) {
    return null;
  }
  const bookMeta = resolvePublishingBookMeta(record.bookTitle, record.bookTitle);
  const bookShortener = cleanSheetWhitespace(record.bookShortener) || cleanSheetWhitespace(bookMeta?.bookShortener);
  const releaseCatalog = cleanSheetWhitespace(record.releaseCatalog) || cleanSheetWhitespace(bookMeta?.releaseCatalog);
  const sourceTool = cleanSheetWhitespace(record.sourceTool || "P.I.G.");
  const driveFileId = extractGoogleDriveFileId(assetUrl || record.assetPreviewUrl || "");
  const proxyAssetUrl = driveFileId
    ? `${weaverPublicBaseUrl.replace(/\/$/, "")}/api/drive-image?fileId=${encodeURIComponent(driveFileId)}`
    : "";
  const handoffAssetUrl = sourceTool === "Weaver replacement" && proxyAssetUrl
    ? proxyAssetUrl
    : assetUrl;
  const handoffPreviewUrl = sourceTool === "Weaver replacement" && proxyAssetUrl
    ? proxyAssetUrl
    : cleanSheetWhitespace(record.assetPreviewUrl);
  const contentType = inferPoetryPleaseContentType(record, "");
  if (!contentType) {
    throw new Error(`Approved graphic ${cleanSheetWhitespace(record.graphicsRequestId) || "without an ID"} is missing contentType`);
  }
  if (!["QI", "FPI"].includes(contentType)) {
    throw new Error(`Unsupported approved graphic contentType: ${contentType}`);
  }

  const existingItemId = cleanSheetWhitespace(record.poetryPleaseItemId)
    || String(record.poetryPleaseNote || "").match(/(?:^|[;\s])item=([^;\s]+)/)?.[1] || "";
  const graphicIdentity = {
    ...(existingItemId ? {poetryPleaseItemId:existingItemId} : {}),
    ...(["FAILED", "HANDED_OFF", "SENT"].includes(cleanSheetWhitespace(record.poetryPleaseStatus).toUpperCase())
      || record.poetryPleaseUpdatedAt ? {previousPoetryPleaseAttempt:true} : {}),
    contentType,
    sourceSystem: "weaver",
    sourceRecordId: cleanSheetWhitespace(record.sourceRecordId || record.sourceIdentity?.sourceRecordId || record.contentId || record.recordId),
    sourceIdentity: record.sourceIdentity || {},
    pigProjectId: cleanSheetWhitespace(record.pigProjectId),
    editableProjectFileId: cleanSheetWhitespace(record.editableProjectFileId || record.projectFileId),
    editableProjectUrl: cleanSheetWhitespace(record.editableProjectUrl),
    ...(record.syntheticTest === true ? { syntheticTest: true } : {}),
    ...(Array.isArray(record.assetSet) && record.assetSet.length ? { assetSet: record.assetSet } : {})
  };

  if (contentType === "FPI") {
    const fpiSourceRecordId = bookShortener && cleanSheetWhitespace(record.poemTitle || record.title)
      ? `${bookShortener}-FPI-${slugToken(record.poemTitle || record.title)}`
      : cleanSheetWhitespace(record.sourceRecordId || record.recordId) || `pig:${cleanSheetWhitespace(record.pigCompletionId)}`;
    return {
      ...graphicIdentity,
      contentType: "FPI",
      sourceSystem: "weaver",
      sourceRecordId: graphicIdentity.assetSet?.length > 1
        ? (graphicIdentity.sourceRecordId || fpiSourceRecordId)
        : fpiSourceRecordId,
      bookShortener,
      author: String(record.author || ""),
      book: String(record.bookTitle || ""),
      title: String(record.poemTitle || ""),
      releaseCatalog,
      driveLink: handoffAssetUrl,
      imageUrl: handoffPreviewUrl,
      pageNumber: cleanSheetWhitespace(record.pageNumber),
      ocrText: String(record.ocrText || record.quoteText || ""),
      reviewStatus: cleanSheetWhitespace(record.reviewStatus || "needs_ocr"),
      sourceCompletionId: cleanSheetWhitespace(record.pigCompletionId),
      sourceRequestId: cleanSheetWhitespace(record.graphicsRequestId),
      completedAt: cleanSheetWhitespace(record.completedAt),
      qcApprovedAt: cleanSheetWhitespace(record.graphicsQcUpdatedAt),
      qcNote: String(record.graphicsQcNote || ""),
      productionNotes: String(record.notes || ""),
      sourceTool
    };
  }

  return {
    ...graphicIdentity,
    // A Weaver-requested QI can be a second design for the same excerpt.
    // Keep its graphic ID distinct while sourceRecordId still links the excerpt.
    ...(cleanSheetWhitespace(record.graphicsRequestId).startsWith("weaver:qi:")
      && cleanSheetWhitespace(record.pigCompletionId)
      ? { docId: `QI-${cleanSheetWhitespace(record.pigCompletionId)}` } : {}),
    source: "weaver_qc_approved_graphic",
    imageType: contentType,
    sourceCompletionId: cleanSheetWhitespace(record.pigCompletionId),
    sourceRequestId: cleanSheetWhitespace(record.graphicsRequestId),
    title: String(record.poemTitle || ""),
    author: String(record.author || ""),
    book: String(record.bookTitle || ""),
    excerpt: String(record.quoteText || ""),
    driveLink: handoffAssetUrl,
    previewUrl: handoffPreviewUrl,
    completedAt: cleanSheetWhitespace(record.completedAt),
    qcApprovedAt: cleanSheetWhitespace(record.graphicsQcUpdatedAt),
    qcNote: String(record.graphicsQcNote || ""),
    productionNotes: String(record.notes || ""),
    sourceTool,
    bookLink: "",
    bookShortener,
    releaseCatalog
  };
}

async function getPoetryPleaseApprovedGraphics(bookTitle = "") {
  const requestedKey = normalizeBookKey(bookTitle);
  const rows = await readPigCompletedGraphicsRows();
  const canonicalBookAuthorMap = await getCanonicalGraphicsBookAuthorMap();
  const runtimeState = await getRuntimeGraphicsState(rows.map(row => row[PIG_COMPLETION_COLUMNS.completionId - 1]));
  const handoffState = await getRuntimeGraphicsHandoffState(
    rows.map(row => cleanSheetWhitespace(row[PIG_COMPLETION_COLUMNS.requestId - 1]))
  );
  return rows
    .map((row, index) => overlayRuntimeHandoffState(
      overlayRuntimeGraphicsState(buildPigQcRecordFromSheetRow(row, index, canonicalBookAuthorMap), runtimeState),
      handoffState
    ))
    .filter(Boolean)
    .map(buildPoetryPleaseGraphicRecord)
    .filter(Boolean)
    .filter(record => !requestedKey || normalizeBookKey(record.book) === requestedKey);
}

async function getPoetryPleaseApprovedGraphicBooks() {
  const records = await getPoetryPleaseApprovedGraphics();
  return summarizeBooks(records.map(record => ({ bookTitle: record.book })));
}

async function getReviewedPigGraphicsRecords(decision, { requireCurrentState = false } = {}) {
  const rows = await readPigCompletedGraphicsRows();
  const canonicalBookAuthorMap = await getCanonicalGraphicsBookAuthorMap();
  const runtimeState = await getRuntimeGraphicsState(rows.map(row => row[PIG_COMPLETION_COLUMNS.completionId - 1]), { required: requireCurrentState });
  const handoffState = await getRuntimeGraphicsHandoffState(rows.map(row => cleanSheetWhitespace(row[PIG_COMPLETION_COLUMNS.requestId - 1])));
  const records = rows.map((row, index) => overlayRuntimeHandoffState(
    overlayRuntimeGraphicsState(buildPigQcRecordFromSheetRow(row, index, canonicalBookAuthorMap), runtimeState), handoffState
  )).filter(Boolean);
  if (cleanSheetWhitespace(process.env.WEAVER_GRAPHICS_QC_READ_BACKEND).toLowerCase() === "firestore") {
    const result = await syncWeaverRuntimeDb("get_pending_graphics_qc", { includeCleanup: false, includeReviewed: true });
    if (!result?.ok || !Array.isArray(result.records)) throw new Error(result?.error || "Graphics QC history read failed");
    // Retain older sheet-only completions. Where both exist, the current
    // Firestore card wins, including pending and superseded states.
    const byCompletion = new Map(records.map(record => [record.pigCompletionId, record]));
    result.records.forEach(record => byCompletion.set(record.pigCompletionId, record));
    return [...byCompletion.values()].filter(record => normalizeGraphicsQcDecision(record.graphicsQcDecision) === decision);
  }
  return records.filter(record => normalizeGraphicsQcDecision(record.graphicsQcDecision) === decision);
}

async function getManualGraphicsReworkHistory() {
  const result = await syncWeaverRuntimeDb("get_handoff_requests", { manualReworkHistory: true });
  if (!result?.ok || !Array.isArray(result.records)) throw new Error(result?.error || "Revision history could not be checked");
  return result.records;
}

async function getManualGraphicsReworkCandidates(bookTitle = "") {
  const requestedKey = normalizeBookKey(bookTitle);
  const [records, history] = await Promise.all([getReviewedPigGraphicsRecords("APPROVE"), getManualGraphicsReworkHistory()]);
  const existing = new Set(history.map(record => cleanSheetWhitespace(record.sourceCompletionId || record.sourcePayload?.sourceCompletionId)));
  return records
    .filter(record => normalizeGraphicsQcDecision(record.graphicsQcDecision) === "APPROVE")
    .filter(record => !record.sourceTool || cleanSheetWhitespace(record.sourceTool) === "P.I.G.")
    .filter(record => !existing.has(cleanSheetWhitespace(record.pigCompletionId)))
    .filter(record => !requestedKey || normalizeBookKey(record.bookTitle) === requestedKey);
}

async function createManualGraphicsReworkRequests(records = [], note = "") {
  const selected = Array.isArray(records) ? records.filter(Boolean) : [];
  const trimmedNote = String(note || "").trim();
  if (!selected.length) {
    return { ok: false, error: "No approved graphics were selected." };
  }
  if (!trimmedNote) {
    return { ok: false, error: "A rework note is required." };
  }

  const ids = selected.map(record => cleanSheetWhitespace(record.pigCompletionId));
  if (ids.some(id => !id) || new Set(ids).size !== ids.length) {
    throw new Error("Select each exact approved completion only once. No revision requests were created.");
  }
  const [approved, history] = await Promise.all([getReviewedPigGraphicsRecords("APPROVE"), getManualGraphicsReworkHistory()]);
  const existing = new Map(history.map(record => [cleanSheetWhitespace(record.sourceCompletionId || record.sourcePayload?.sourceCompletionId), record]));
  const sources = [];
  const reused = [];
  // Resolve and validate every source before creating any requests. Browser
  // metadata is not authoritative and old tabs may show a revoked approval.
  for (const selectedRecord of selected) {
    const id = cleanSheetWhitespace(selectedRecord.pigCompletionId);
    const record = approved.find(record => cleanSheetWhitespace(record.pigCompletionId) === id
      && cleanSheetWhitespace(record.graphicsRequestId) === cleanSheetWhitespace(selectedRecord.graphicsRequestId)
      && normalizeGraphicsQcDecision(record.graphicsQcDecision) === "APPROVE"
      && (!record.sourceTool || cleanSheetWhitespace(record.sourceTool) === "P.I.G."));
    if (!record) throw new Error(`Completion ${id} is no longer an eligible approved graphic. Refresh before retrying.`);
    if (existing.has(id)) { reused.push(existing.get(id)); continue; }
    if (record.storageTarget === "firestore") {
      sources.push(await validateEditableProjectForRework(record));
    } else {
      await validateCompletionEditableProjectIdentity({ ...record, completionId: record.pigCompletionId });
      sources.push({ ...record, ...getEditableIdentityValues(record) });
    }
  }
  const now = new Date().toISOString();
  const requests = sources.map(record => {
    const originalCompletionId = cleanSheetWhitespace(record.pigCompletionId);
    const requestId = `manual-rework:${originalCompletionId}`;
    const contentType = inferPoetryPleaseContentType(record, "");
    if (!contentType) {
      throw new Error(`Approved graphic ${cleanSheetWhitespace(record.graphicsRequestId) || "without an ID"} is missing contentType`);
    }
    return {
      graphicsRequestId: requestId,
      sourceSystem: "weaver_manual_rework",
      sourceStatus: "manual_rework",
      contentType,
      imageType: contentType,
      sourceCompletionId: originalCompletionId,
      revisionOf: originalCompletionId,
      originalGraphicsRequestId: cleanSheetWhitespace(record.graphicsRequestId),
      version: (Number(record.version) || 1) + 1,
      pigProjectId: cleanSheetWhitespace(record.pigProjectId),
      editableProjectFileId: cleanSheetWhitespace(record.editableProjectFileId || record.projectFileId),
      editableProjectUrl: cleanSheetWhitespace(record.editableProjectUrl),
      contentId: record.contentId || record.imageId || record.sourceRecordId || record.recordId,
      imageId: record.imageId || record.contentId || record.sourceRecordId || record.recordId,
      sourceIdentity: record.sourceIdentity || {},
      textHash: record.textHash || "",
      assetSet: record.assetSet || [],
      previousAssetSet: record.assetSet || [],
      reworkReason: "correct_and_recreate",
      metadataIssue: cleanSheetWhitespace(record.metadataIssue),
      aestheticIssue: cleanSheetWhitespace(record.aestheticIssue),
      qcNote: trimmedNote,
      requestedChanges: trimmedNote,
      handoffStatus: "requested",
      pigStatus: "not_started",
      qcStatus: "needs_revision",
      sourcePayload: {
        queueSheetRow: record.sourceSheetRow || record.sheetRow || "",
        bookTitle: record.bookTitle || "",
        poemTitle: record.poemTitle || "",
        author: record.author || "",
        quoteText: record.quoteText || "",
        contentType,
        imageType: contentType,
        notes: `Manual rework requested from approved graphic. ${trimmedNote}`,
        approved: "Y",
        created: "",
        workflowStatus: "Manual rework requested",
        recordId: requestId,
        graphicsRequestId: requestId,
        rejectReason: "correct_and_recreate",
        metadataIssue: "",
        aestheticIssue: "",
        qcNote: trimmedNote,
        source: "weaver_manual_rework",
        sourceRequestId: cleanSheetWhitespace(record.graphicsRequestId),
        sourceCompletionId: originalCompletionId,
        revisionOf: originalCompletionId,
        originalGraphicsRequestId: cleanSheetWhitespace(record.graphicsRequestId),
        version: (Number(record.version) || 1) + 1,
        pigProjectId: cleanSheetWhitespace(record.pigProjectId),
        editableProjectFileId: cleanSheetWhitespace(record.editableProjectFileId || record.projectFileId),
        editableProjectUrl: cleanSheetWhitespace(record.editableProjectUrl),
        contentId: record.contentId || record.imageId || record.sourceRecordId || record.recordId,
        imageId: record.imageId || record.contentId || record.sourceRecordId || record.recordId,
        sourceIdentity: record.sourceIdentity || {},
        textHash: record.textHash || "",
        assetSet: record.assetSet || [],
        previousAssetSet: record.assetSet || [],
        reworkReason: "correct_and_recreate",
        previousAssetUrl: cleanSheetWhitespace(record.assetLinkUrl || record.assetUrl),
        previousAssetPreviewUrl: cleanSheetWhitespace(record.assetPreviewUrl),
        requestedAt: now
      }
    };
  });

  const runtime = requests.length
    ? await syncWeaverRuntimeDb("upsert_handoff_requests", { requests, createManualReworkOnly: true })
    : { ok: true, records: [], count: 0, createdCount: 0 };
  if (!runtime?.ok || !Array.isArray(runtime.records) || runtime.records.length !== requests.length
      || !Number.isInteger(runtime.createdCount) || runtime.createdCount < 0 || runtime.createdCount > requests.length
      || requests.some(request => !runtime.records.some(saved => saved.graphicsRequestId === request.graphicsRequestId))) {
    throw new Error("Revision requests were not fully acknowledged. Some may have saved; refresh before retrying.");
  }
  invalidateQueueSnapshots();
  return {
    ok: true,
    version: `${appVersion}-service-account`,
    createdCount: Number(runtime.createdCount || 0),
    existingCount: reused.length + runtime.records.length - Number(runtime.createdCount || 0),
    requests: [...runtime.records, ...reused],
    runtime
  };
}

async function getPoetryPleaseHandoffRecords(bookTitle = "") {
  const requestedKey = normalizeBookKey(bookTitle);
  const rows = await readPigCompletedGraphicsRows();
  const canonicalBookAuthorMap = await getCanonicalGraphicsBookAuthorMap();
  const runtimeState = await getRuntimeGraphicsState(rows.map(row => row[PIG_COMPLETION_COLUMNS.completionId - 1]));
  const handoffState = await getRuntimeGraphicsHandoffState(
    rows.map(row => cleanSheetWhitespace(row[PIG_COMPLETION_COLUMNS.requestId - 1]))
  );
  return rows
    .map((row, index) => overlayRuntimeHandoffState(
      overlayRuntimeGraphicsState(buildPigQcRecordFromSheetRow(row, index, canonicalBookAuthorMap), runtimeState),
      handoffState
    ))
    .filter(Boolean)
    .filter(record => normalizeGraphicsQcDecision(record.graphicsQcDecision) === "APPROVE")
    .filter(record => !requestedKey || normalizeBookKey(record.bookTitle) === requestedKey);
}

async function getFailedPoetryPleaseHandoffRecords(bookTitle = "") {
  const records = await getPoetryPleaseHandoffRecords(bookTitle);
  return records.filter(record => cleanSheetWhitespace(record.poetryPleaseStatus).toUpperCase() === "FAILED");
}

async function fetchPoetryPleaseRepairRequests() {
  if (!poetryPleaseApiKey) {
    return { ok: false, requests: [], error: "missing_poetry_please_api_key", httpStatus: 0 };
  }
  const url = new URL(`${poetryPleaseApiUrl.replace(/\/$/, "")}/internal/repairRequests`);
  url.searchParams.set("status", "requested");
  const response = await fetch(url, {
    headers: {
      Accept: "application/json",
      "x-api-key": poetryPleaseApiKey
    },
    signal: AbortSignal.timeout(15000)
  });
  const result = await response.json().catch(() => ({}));
  return {
    ...result,
    ok: response.ok && result.ok === true,
    requests: Array.isArray(result.requests) ? result.requests : [],
    error: response.ok ? cleanSheetWhitespace(result.error) : (result.error || `repairRequests failed with ${response.status}`),
    httpStatus: response.status
  };
}

async function fetchPoetryPleaseRepairRequest(repairRequestId) {
  if (!poetryPleaseApiKey) {
    return { ok: false, request: {}, error: "missing_poetry_please_api_key", httpStatus: 0 };
  }
  const response = await fetch(
    `${poetryPleaseApiUrl.replace(/\/$/, "")}/internal/repairRequests/${encodeURIComponent(repairRequestId)}`,
    {
      headers: {
        Accept: "application/json",
        "x-api-key": poetryPleaseApiKey
      },
      signal: AbortSignal.timeout(15000)
    }
  );
  const result = await response.json().catch(() => ({}));
  const request = result.request && typeof result.request === "object"
    ? result.request
    : (result.id ? result : {});
  const hasRequest = Boolean(Object.keys(request).length);
  return {
    ...result,
    ok: response.ok && result.ok !== false && hasRequest,
    request,
    error: response.ok
      ? (cleanSheetWhitespace(result.error) || (hasRequest ? "" : "repair_request_missing"))
      : (result.error || `repair request failed with ${response.status}`),
    httpStatus: response.status
  };
}

async function updatePoetryPleaseRepairStatus(repairRequestId, status, note = "", structured = {}) {
  if (!poetryPleaseApiKey) {
    return { ok: false, error: "missing_poetry_please_api_key", httpStatus: 0 };
  }
  const response = await fetch(
    `${poetryPleaseApiUrl.replace(/\/$/, "")}/internal/repairRequests/${encodeURIComponent(repairRequestId)}/status`,
    {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "x-api-key": poetryPleaseApiKey
      },
      body: JSON.stringify({
        status,
        ...(note ? { note } : {}),
        ...Object.fromEntries(
          ["replacementAssetId", "replacementAssetLink", "weaverJobId", "pigJobId"]
            .map(key => [key, cleanSheetWhitespace(structured[key])])
            .filter(([, value]) => value)
        ),
        ...(Array.isArray(structured.assetSet) && structured.assetSet.length ? { assetSet: structured.assetSet } : {}),
        ...(Number.isInteger(structured.affectedCardIndex) ? { affectedCardIndex: structured.affectedCardIndex } : {}),
        ...(structured.contentType ? { contentType: structured.contentType } : {}),
        ...(structured.sourceRecordId ? { sourceRecordId: structured.sourceRecordId } : {}),
        ...(structured.sourceRequestId ? { sourceRequestId: structured.sourceRequestId } : {}),
        ...(structured.sourceCompletionId ? { sourceCompletionId: structured.sourceCompletionId } : {}),
        ...(structured.pigProjectId ? { pigProjectId: structured.pigProjectId } : {}),
        ...(structured.editableProjectFileId ? { editableProjectFileId: structured.editableProjectFileId } : {}),
        ...(structured.editableProjectUrl ? { editableProjectUrl: structured.editableProjectUrl } : {})
      }),
      signal: AbortSignal.timeout(15000)
    }
  );
  const result = await response.json().catch(() => ({}));
  return {
    ...result,
    ok: response.ok && result.ok !== false,
    error: response.ok ? cleanSheetWhitespace(result.error) : (result.error || `repair status failed with ${response.status}`),
    httpStatus: response.status
  };
}

function buildStructuredRepairReturn(record = {}) {
  return {
    assetSet: Array.isArray(record.assetSet) ? record.assetSet : [],
    affectedCardIndex: record.affectedCardIndex,
    contentType: cleanSheetWhitespace(record.contentType),
    sourceRecordId: cleanSheetWhitespace(record.sourceRecordId),
    sourceRequestId: cleanSheetWhitespace(record.sourceRequestId),
    sourceCompletionId: cleanSheetWhitespace(record.sourceCompletionId),
    pigProjectId: cleanSheetWhitespace(record.pigProjectId),
    editableProjectFileId: cleanSheetWhitespace(record.editableProjectFileId),
    editableProjectUrl: cleanSheetWhitespace(record.editableProjectUrl),
    replacementAssetId: cleanSheetWhitespace(record.replacementAssetId),
    replacementAssetLink: cleanSheetWhitespace(record.replacementAssetLink),
    weaverJobId: cleanSheetWhitespace(record.weaverJobId || record.pigJobId),
    pigJobId: cleanSheetWhitespace(record.replacementPigCompletionId || record.pigCompletionId || record.pigJobId)
  };
}

function mergeSingleCardRepairReturn(structured, originalAssetSet) {
  const index = Number(structured.affectedCardIndex);
  if (!Number.isInteger(index) || index < 1 || !Array.isArray(originalAssetSet)
      || originalAssetSet.length < 2 || structured.assetSet.length !== originalAssetSet.length) {
    throw new Error("invalid_single_card_repair_asset_set");
  }
  const original = originalAssetSet.find(card => Number(card.index) === index);
  const replacement = structured.assetSet.find(card => Number(card.index) === index);
  if (!original || !replacement || !cleanSheetWhitespace(replacement.assetFileId)
      || cleanSheetWhitespace(replacement.assetFileId) === cleanSheetWhitespace(original.assetFileId)) {
    throw new Error("replacement_card_missing_or_unchanged");
  }
  for (const card of originalAssetSet) {
    if (Number(card.index) === index) continue;
    const returned = structured.assetSet.find(item => Number(item.index) === Number(card.index));
    if (!returned || cleanSheetWhitespace(returned.assetFileId) !== cleanSheetWhitespace(card.assetFileId)) {
      throw new Error("unaffected_card_file_changed");
    }
  }
  const assetSet = originalAssetSet.map(card => Number(card.index) === index ? replacement : card);
  return {
    ...structured,
    affectedCardIndex: index,
    assetSet,
    replacementAssetId: cleanSheetWhitespace(replacement.assetFileId),
    replacementAssetLink: cleanSheetWhitespace(replacement.assetUrl)
  };
}

async function buildPoetryPleaseRepairReturn(record, repairRequestId) {
  const structured = buildStructuredRepairReturn(record);
  if (!structured.assetSet.length) return structured;
  const fetched = await fetchPoetryPleaseRepairRequest(repairRequestId);
  if (!fetched.ok) throw new Error(fetched.error || "poetry_please_repair_read_failed");
  return mergeSingleCardRepairReturn(structured, fetched.request.assetSet);
}

async function checkRepairReplacementAvailability(assetLink) {
  const cleanedLink = cleanSheetWhitespace(assetLink);
  if (!cleanedLink) return { available: false, reason: "missing_replacement_asset_link" };
  try {
    const driveFileId = extractGoogleDriveFileId(cleanedLink);
    if (driveFileId) {
      const metadata = await getDriveFileMetadata(driveFileId);
      return { available: Boolean(metadata?.id), service: "google_drive", fileId: driveFileId };
    }
    const response = await fetch(cleanedLink, {
      method: "HEAD",
      redirect: "follow",
      signal: AbortSignal.timeout(10000)
    });
    return {
      available: response.ok,
      service: "http",
      httpStatus: response.status
    };
  } catch (error) {
    return {
      available: false,
      reason: error.message
    };
  }
}

async function reconcilePoetryPleaseRepairRequests({ limit = 100, repairRequestId = "" } = {}) {
  const exactId = cleanSheetWhitespace(repairRequestId);
  const listed = await syncWeaverRuntimeDb("list_repair_requests", {
    limit: exactId ? 500 : Math.min(Number(limit || 100), 500)
  });
  const candidates = (listed.records || []).filter(record => (
    (!exactId || cleanSheetWhitespace(record.poetryPleaseRepairRequestId) === exactId)
    && (exactId || ["returned", "returned_pending_sync", "resolved"].includes(
      cleanSheetWhitespace(record.weaverRepairStatus).toLowerCase()
    ) || (cleanSheetWhitespace(record.repairDestination) === "weaver_review"
      && cleanSheetWhitespace(record.weaverRepairStatus).toLowerCase() === "in_progress"))
  ));
  const report = {
    checkedCount: 0,
    resolvedCount: 0,
    reopenedCount: 0,
    unchangedCount: 0,
    errorCount: 0,
    returnedMissingReplacementMetadata: [],
    poetryPleaseAcceptedWeaverNotResolved: [],
    weaverResolvedPoetryPleasePending: [],
    replacementAssetUnavailable: [],
    results: [],
    errors: []
  };

  for (const record of candidates) {
    const repairRequestId = cleanSheetWhitespace(record.poetryPleaseRepairRequestId);
    if (!repairRequestId) continue;
    try {
      let fetched = await fetchPoetryPleaseRepairRequest(repairRequestId);
      if (!fetched.ok) throw new Error(fetched.error || "poetry_please_repair_read_failed");
      let poetryPleaseRequest = fetched.request || {};
      const structured = buildStructuredRepairReturn(record);
      const poetryPleaseMissingReplacement = (
        cleanSheetWhitespace(poetryPleaseRequest.status).toLowerCase() === "returned"
        && !(cleanSheetWhitespace(poetryPleaseRequest.replacementAssetId)
          && cleanSheetWhitespace(poetryPleaseRequest.replacementAssetLink))
      );
      if (poetryPleaseMissingReplacement && structured.replacementAssetId && structured.replacementAssetLink) {
        const note = `Returned repair ${structured.replacementAssetId} from ${structured.weaverJobId}.`;
        const returned = await updatePoetryPleaseRepairStatus(
          repairRequestId,
          "returned",
          note,
          structured
        );
        await persistRepairStatusResponse(repairRequestId, "returned", returned, note);
        if (!returned.ok) throw new Error(returned.error || "structured_repair_return_failed");
        fetched = await fetchPoetryPleaseRepairRequest(repairRequestId);
        if (!fetched.ok) throw new Error(fetched.error || "poetry_please_repair_reread_failed");
        poetryPleaseRequest = fetched.request || {};
      }

      const availability = await checkRepairReplacementAvailability(
        poetryPleaseRequest.replacementAssetLink || record.replacementAssetLink
      );
      const reconciled = await syncWeaverRuntimeDb("reconcile_repair_request", {
        repairRequestId,
        poetryPleaseRequest,
        replacementAssetAvailable: availability.available
      });
      if (!reconciled.ok) throw new Error(reconciled.error || "repair_reconciliation_failed");
      report.checkedCount += 1;
      report.results.push({
        repairRequestId,
        transition: reconciled.transition,
        weaverRepairStatus: reconciled.record?.weaverRepairStatus || "",
        poetryPleaseStatus: cleanSheetWhitespace(poetryPleaseRequest.status),
        resolutionKind: reconciled.record?.resolutionKind || ""
      });
      if (reconciled.transition === "resolved") report.resolvedCount += 1;
      else if (reconciled.transition === "reopened") report.reopenedCount += 1;
      else report.unchangedCount += 1;
      for (const key of [
        "returnedMissingReplacementMetadata",
        "poetryPleaseAcceptedWeaverNotResolved",
        "weaverResolvedPoetryPleasePending",
        "replacementAssetUnavailable"
      ]) {
        if (reconciled.report?.[key]) report[key].push(repairRequestId);
      }
    } catch (error) {
      report.errorCount += 1;
      report.errors.push({ repairRequestId, error: error.message });
    }
  }
  return { ok: report.errorCount === 0, ...report };
}

async function persistRepairStatusResponse(repairRequestId, status, response, note = "") {
  const successful = Boolean(response?.ok);
  return syncWeaverRuntimeDb("update_repair_request", {
    repairRequestId,
    update: {
      ...(successful ? { poetryPleaseStatus: status } : {}),
      latestPoetryPleaseResponse: {
        ...response,
        operation: `set_status:${status}`,
        at: new Date().toISOString()
      },
      retryable: !successful,
      lastError: successful ? "" : cleanSheetWhitespace(response?.error || "poetry_please_status_failed"),
      historyEvent: successful ? `poetry_please_${status}` : "poetry_please_status_failed",
      historyNote: note || cleanSheetWhitespace(response?.error)
    }
  });
}

async function syncPoetryPleaseRepairRequests({ repairRequestId = "", limit = 1, allowBulk = false } = {}) {
  const exactId = cleanSheetWhitespace(repairRequestId);
  const reconciliation = await reconcilePoetryPleaseRepairRequests({ repairRequestId: exactId });
  const fetched = exactId
    ? await fetchPoetryPleaseRepairRequest(exactId)
    : await fetchPoetryPleaseRepairRequests();
  const requests = exactId ? (fetched.request ? [fetched.request] : []) : fetched.requests;
  if (!fetched.ok) {
    return {
      ok: false,
      fetchedCount: requests.length,
      createdCount: 0,
      updatedCount: 0,
      duplicateCount: 0,
      blockedCount: 0,
      errorCount: 1,
      error: fetched.error,
      poetryPleaseResponse: fetched,
      reconciliation
    };
  }
  const sourceStatus = cleanSheetWhitespace(fetched.request?.status).toLowerCase();
  if (exactId && (
    cleanSheetWhitespace(fetched.request?.id) !== exactId
    || !["requested", "in_progress"].includes(sourceStatus)
  )) {
    const receipt = (reconciliation.results || []).find(item => item.repairRequestId === exactId);
    if (reconciliation.ok && receipt && cleanSheetWhitespace(fetched.request?.id) === exactId) {
      return { ok: true, repairRequestId: exactId, disposition: "reconciled", receipt, reconciliation };
    }
    return { ok: false, error: "repair_request_not_open", repairRequestId: exactId, reconciliation };
  }

  const bulkEnabled = cleanSheetWhitespace(process.env.WEAVER_REPAIR_BULK_ENABLED).toLowerCase() === "true";
  const requestedLimit = Math.max(1, Math.min(Number(limit || 1), 100));
  const effectiveLimit = allowBulk && bulkEnabled ? requestedLimit : 1;
  const selected = exactId ? requests : requests.slice(0, effectiveLimit);
  const runtime = await syncWeaverRuntimeDb("upsert_repair_requests", { requests: selected });
  const statusResults = [];
  for (const accepted of (runtime.acceptedForStatusSync || [])) {
    if (exactId && sourceStatus === "in_progress") continue;
    const note = accepted.destination === "pig"
      ? `Accepted by Weaver; waiting on P.I.G. job ${accepted.pigJobId}.`
      : "Accepted by Weaver; routed to manual review because the content type is not graphics-backed.";
    const response = await updatePoetryPleaseRepairStatus(
      accepted.repairRequestId,
      "in_progress",
      note
    );
    await persistRepairStatusResponse(accepted.repairRequestId, "in_progress", response, note);
    statusResults.push({
      repairRequestId: accepted.repairRequestId,
      status: "in_progress",
      ok: Boolean(response.ok),
      httpStatus: Number(response.httpStatus || 0),
      error: cleanSheetWhitespace(response.error)
    });
  }
  const statusErrorCount = statusResults.filter(result => !result.ok).length;
  return {
    ok: Boolean(runtime.ok) && statusErrorCount === 0,
    canaryMode: Boolean(exactId) || !(allowBulk && bulkEnabled),
    bulkEnabled,
    repairRequestId: exactId,
    fetchedCount: requests.length,
    processedCount: selected.length,
    deferredCount: Math.max(0, requests.length - selected.length),
    createdCount: Number(runtime.createdCount || 0),
    updatedCount: Number(runtime.updatedCount || 0),
    duplicateCount: Number(runtime.duplicateCount || 0),
    blockedCount: Number(runtime.blockedCount || 0),
    errorCount: Number(runtime.errorCount || 0) + statusErrorCount,
    records: runtime.records || [],
    errors: runtime.errors || [],
    statusResults,
    reconciliation
  };
}

async function returnRepairToPoetryPlease(repairReturn) {
  const structured = await buildPoetryPleaseRepairReturn(repairReturn, repairReturn.repairRequestId);
  if (!structured.replacementAssetId || !structured.replacementAssetLink) {
    return {
      repairRequestId: repairReturn.repairRequestId,
      ok: false,
      httpStatus: 0,
      error: "replacement_asset_metadata_required"
    };
  }
  const note = [
    `Replacement ${structured.replacementAssetId}`,
    `returned by ${structured.weaverJobId}`,
    `P.I.G. ${structured.pigJobId}`
  ].filter(Boolean).join(" | ");
  const response = await updatePoetryPleaseRepairStatus(
    repairReturn.repairRequestId,
    "returned",
    note,
    structured
  );
  await persistRepairStatusResponse(
    repairReturn.repairRequestId,
    "returned",
    response,
    note
  );
  if (response.ok) {
    await syncWeaverRuntimeDb("update_repair_request", {
      repairRequestId: repairReturn.repairRequestId,
      update: {
        weaverRepairStatus: "returned",
        returnedAt: new Date().toISOString(),
        returnReviewStatus: "pending",
        returnReviewNote: "",
        returnReviewedAt: "",
        returnReviewedBy: "",
        weaverJobId: structured.weaverJobId,
        returnedPigJobId: structured.pigJobId,
        retryable: false,
        historyEvent: "replacement_returned_to_poetry_please",
        historyNote: note
      }
    });
  }
  return {
    repairRequestId: repairReturn.repairRequestId,
    ok: Boolean(response.ok),
    httpStatus: Number(response.httpStatus || 0),
    error: cleanSheetWhitespace(response.error)
  };
}

async function handoffApprovedGraphicsToPoetryPlease(records = []) {
  const approvedRecords = Array.isArray(records) ? records.filter(Boolean) : [];
  if (!approvedRecords.length) {
    return { ok: true, skipped: true, reason: "no_records" };
  }
  if (!poetryPleaseApiKey) {
    return { ok: false, skipped: true, reason: "missing_poetry_please_api_key" };
  }

  for (const record of approvedRecords) {
    if (cleanSheetWhitespace(record.poetryPleaseItemId)) {
      await readExistingPoetryPleaseHandoff(record);
      throw Error("Existing PP graphic requires receipt/repair reconciliation; do not re-import.");
    }
    if (record.previousPoetryPleaseAttempt) {
      throw Error("Previous PP graphic outcome needs receipt reconciliation; do not re-import.");
    }
  }
  const byContentType = new Map();
  approvedRecords.forEach(record => {
    const contentType = inferPoetryPleaseContentType(record, "");
    if (!contentType) {
      throw new Error(`Approved graphic ${cleanSheetWhitespace(record.graphicsRequestId) || "without an ID"} is missing contentType`);
    }
    if (!["QI", "FPI"].includes(contentType)) {
      throw new Error(`Unsupported approved graphic contentType: ${contentType}`);
    }
    if (!byContentType.has(contentType)) byContentType.set(contentType, []);
    byContentType.get(contentType).push(record);
  });

  const combinedResults = [];
  let createdCount = 0;
  let updatedCount = 0;
  let errorCount = 0;

  for (const [contentType, groupedRecords] of byContentType.entries()) {
    const requestBody = contentType === "FPI"
      ? {
          records: Array.from(new Map(groupedRecords.map(record => ({
            ...record,
            contentType: "FPI",
            sourceSystem: cleanSheetWhitespace(record.sourceSystem || "weaver"),
            sourceRecordId: cleanSheetWhitespace(record.sourceRecordId),
            bookShortener: cleanSheetWhitespace(record.bookShortener),
            author: String(record.author || ""),
            book: String(record.book || record.bookTitle || ""),
            title: String(record.title || record.poemTitle || ""),
            releaseCatalog: cleanSheetWhitespace(record.releaseCatalog),
            driveLink: cleanSheetWhitespace(record.driveLink),
            imageUrl: cleanSheetWhitespace(record.imageUrl || record.previewUrl),
            pageNumber: String(record.pageNumber || ""),
            ocrText: String(record.ocrText || ""),
            reviewStatus: cleanSheetWhitespace(record.reviewStatus || "needs_ocr")
          })).map(record => [record.sourceRecordId, record])).values())
        }
      : {
          imageType: "QI",
          payload: {
            records: groupedRecords
          }
        };
    console.log("[poetry-please/weaverImport] request", {
      contentType,
      recordCount: groupedRecords.length,
      payload: requestBody
    });

    const response = await fetch(`${poetryPleaseApiUrl.replace(/\/$/, "")}/internal/weaverImport`, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "x-api-key": poetryPleaseApiKey
      },
      body: JSON.stringify(requestBody)
    });

    const result = await response.json().catch(() => ({}));
    console.log("[poetry-please/weaverImport] response", {
      contentType,
      status: response.status,
      ok: response.ok,
      result
    });
    if (!response.ok || !result.ok) {
      const message = result.error || `Poetry Please ${contentType} handoff failed with ${response.status}`;
      const error = new Error(message);
      error.responseStatus = response.status;
      error.responseBody = result;
      error.requestBody = requestBody;
      throw error;
    }

    const resultErrorCount = Number(result?.errorCount || 0);
    const failedResults = Array.isArray(result?.results)
      ? result.results.filter(item => item && item.ok === false)
      : [];
    if (resultErrorCount > 0 || failedResults.length > 0) {
      const message = failedResults
        .map(item => cleanSheetWhitespace(item?.error || item?.message))
        .filter(Boolean)
        .join(" | ")
        || result.error
        || `Poetry Please ${contentType} handoff reported ${Math.max(resultErrorCount, failedResults.length)} error${Math.max(resultErrorCount, failedResults.length) === 1 ? "" : "s"}`;
      const error = new Error(message);
      error.responseStatus = response.status;
      error.responseBody = result;
      error.requestBody = requestBody;
      throw error;
    }

    createdCount += Number(result?.createdCount || 0);
    updatedCount += Number(result?.updatedCount || 0);
    errorCount += resultErrorCount;
    combinedResults.push({ contentType, count: groupedRecords.length, request: requestBody, response: result });
  }

  return {
    ok: true,
    createdCount,
    updatedCount,
    errorCount,
    results: combinedResults
  };
}

async function retryFailedGraphicsHandoffs(records = []) {
  const selected = Array.isArray(records) ? records.filter(Boolean) : [];
  if (!selected.length) {
    return { ok: true, skipped: true, reason: "no_records", retriedCount: 0 };
  }
  const ids = selected.map(record => cleanSheetWhitespace(record.pigCompletionId));
  if (ids.some(id => !id) || new Set(ids).size !== ids.length) {
    throw new Error("Select each exact approved completion only once. No handoffs were sent.");
  }
  const current = await getReviewedPigGraphicsRecords("APPROVE", { requireCurrentState: true });
  // Reload every approval and asset before sending anything. A stale card must
  // not restore a rejected completion or supply replacement identity/media.
  const failedRecords = selected.map(selection => {
    const record = current.find(row => cleanSheetWhitespace(row.pigCompletionId) === cleanSheetWhitespace(selection.pigCompletionId)
      && cleanSheetWhitespace(row.graphicsRequestId) === cleanSheetWhitespace(selection.graphicsRequestId)
      && normalizeGraphicsQcDecision(row.graphicsQcDecision) === "APPROVE");
    if (!record) throw new Error(`Completion ${selection.pigCompletionId} is no longer an approved graphic. Refresh before retrying.`);
    return record;
  });
  const approvedRecords = failedRecords.map(record => {
    const approved = buildPoetryPleaseGraphicRecord(record);
    if (!approved) throw new Error(`Completion ${record.pigCompletionId} has no approved asset. No handoffs were sent.`);
    return approved;
  });

  let poetryPlease;
  try {
    poetryPlease = await handoffApprovedGraphicsToPoetryPlease(approvedRecords);
  } catch (error) {
    poetryPlease = {
      ok: false,
      error: error.message,
      responseStatus: error.responseStatus || 0,
      responseBody: error.responseBody || null,
      requestBody: error.requestBody || null
    };
  }

  const handoffUpdatedAt = new Date().toISOString();
  const handoffStatus = poetryPlease.ok ? "HANDED_OFF" : "FAILED";
  const handoffNote = poetryPlease.ok
    ? `retry created=${Number(poetryPlease.createdCount || 0)} updated=${Number(poetryPlease.updatedCount || 0)} errors=${Number(poetryPlease.errorCount || 0)}`
    : `retry failed: ${String(poetryPlease.error || poetryPlease.reason || "handoff_failed")}`;

  const handoffRequests = failedRecords.flatMap(record => {
    const rowNumber = Number(record.sheetRow || 0);
    if (!rowNumber) return [];
    return [
      {
        range: `'${pigCompletedGraphicsSheetName.replace(/'/g, "''")}'!Q${rowNumber}`,
        values: [[handoffStatus]]
      },
      {
        range: `'${pigCompletedGraphicsSheetName.replace(/'/g, "''")}'!R${rowNumber}`,
        values: [[handoffUpdatedAt]]
      },
      {
        range: `'${pigCompletedGraphicsSheetName.replace(/'/g, "''")}'!S${rowNumber}`,
        values: [[handoffNote]]
      }
    ];
  });
  if (handoffRequests.length) {
    await batchUpdateSheetValuesServer(handoffRequests);
  }

  try {
    await syncWeaverRuntimeDb("insert_poetry_please_handoffs", {
      handoffs: approvedRecords.map(record => ({
        graphicsCompletionId: record.sourceCompletionId,
        handoffStatus,
        handedOffAt: handoffUpdatedAt,
        handoffMode: "retry",
        payload: {
          qcApprovedAt: record.qcApprovedAt,
          sourceRequestId: record.sourceRequestId,
          createdCount: Number(poetryPlease.createdCount || 0),
          updatedCount: Number(poetryPlease.updatedCount || 0),
          errorCount: Number(poetryPlease.errorCount || 0),
          results: poetryPlease.results || [],
          responseStatus: poetryPlease.responseStatus || 0,
          responseBody: poetryPlease.responseBody || null,
          requestBody: poetryPlease.requestBody || null,
          note: handoffNote
        }
      }))
    });
  } catch {
    // Keep the sheet as source of truth if DB handoff shadow write fails.
  }

  return {
    ok: true,
    retriedCount: approvedRecords.length,
    poetryPlease
  };
}

function buildPoetryPleaseExcerptRecord(record) {
  if (!record) return null;
  const handoffPayload = record.payload && typeof record.payload === "object" ? record.payload : {};
  const excerpt = normalizeExcerptTransferText(record.excerpt || record.quoteText || "");
  const recordId = cleanSheetWhitespace(record.recordId);
  const bookShortener = cleanSheetWhitespace(record.bookShortener);
  const releaseCatalog = cleanSheetWhitespace(record.releaseCatalog);
  const contentType = normalizeExcerptContentType(record.contentType || "EXC");
  const intakeSourceRecordId = cleanSheetWhitespace(record.sourceRecordId);
  const canonicalSourceRecordId = contentType === "FP"
    ? canonicalFullPoemSourceRecordId(record)
    : intakeSourceRecordId;
  const sourceVideoUrl = cleanSheetWhitespace(record.sourceVideoUrl || handoffPayload.sourceVideoUrl);
  const sourceVideoFileId = cleanSheetWhitespace(record.sourceVideoFileId || handoffPayload.sourceVideoFileId)
    || extractGoogleDriveFileId(sourceVideoUrl);
  const videoLinkedExcerpt = contentType === "EXC" && !!sourceVideoFileId;
  if (!recordId || !cleanSheetWhitespace(excerpt)) {
    return null;
  }
  if ((!videoLinkedExcerpt && (!bookShortener || !releaseCatalog))
      || (videoLinkedExcerpt && !canonicalSourceRecordId)
      || (contentType === "FP" && !canonicalSourceRecordId)) {
    return {
      invalid: true,
      recordId,
      error: `Missing required publishing metadata: ${[
        !videoLinkedExcerpt && !bookShortener ? "bookShortener" : "",
        !videoLinkedExcerpt && !releaseCatalog ? "releaseCatalog" : "",
        videoLinkedExcerpt && !canonicalSourceRecordId ? "sourceRecordId" : "",
        contentType === "FP" && !canonicalSourceRecordId ? "poemTitle" : ""
      ].filter(Boolean).join(", ")}`
    };
  }

  return {
    contentType,
    recordId,
    sourceSystem: cleanSheetWhitespace(record.sourceSystem || "weaver"),
    sourceRecordId: canonicalSourceRecordId,
    sourceIntakeRecordId: intakeSourceRecordId,
    ...resolveExcerptPoemKey(record.poemKey || handoffPayload.poemKey,
      record.poemKeySource || handoffPayload.poemKeySource, excerpt),
    author: String(record.author || ""),
    bookTitle: String(record.bookTitle || ""),
    poemTitle: String(record.poemTitle || ""),
    excerpt,
    approvedAt: cleanSheetWhitespace(record.approvedAt),
    updatedAt: cleanSheetWhitespace(record.updatedAt),
    bookShortener,
    bookLink: String(record.bookLink || ""),
    releaseCatalog,
    socialMediaHandle: cleanSheetWhitespace(record.socialMediaHandle || record.instagramHandle || record.igHandle),
    instagramHandle: cleanSheetWhitespace(record.socialMediaHandle || record.instagramHandle || record.igHandle),
    igHandle: cleanSheetWhitespace(record.socialMediaHandle || record.instagramHandle || record.igHandle),
    driveLink: String(record.driveLink || ""),
    sourceUrl: String(record.sourceUrl || ""),
    pageNumber: String(record.pageNumber || ""),
    sourceEvent: cleanSheetWhitespace(record.sourceEvent || handoffPayload.sourceEvent) || null,
    sourceEventLabel: cleanSheetWhitespace(record.sourceEventLabel || record.sourceEvent || handoffPayload.sourceEvent) || null,
    sourceVideoUrl: sourceVideoUrl || null,
    sourceVideoFileId: sourceVideoFileId || null,
    sourceVideoRecordId: sourceVideoFileId ? `weaver:video:${sourceVideoFileId}` : null,
    curationRating: normalizeCurationRating(record.curationRating || handoffPayload.curationRating) || null,
    curationLegacyScore: normalizeOptionalCurationScore(record.curationLegacyScore ?? handoffPayload.curationLegacyScore),
    curationNotes: String(record.curationNotes || handoffPayload.curationNotes || "") || null,
    curation: {
      rating: normalizeCurationRating(record.curationRating || handoffPayload.curationRating) || null,
      legacyScore: normalizeOptionalCurationScore(record.curationLegacyScore ?? handoffPayload.curationLegacyScore),
      notes: String(record.curationNotes || handoffPayload.curationNotes || "") || null
    }
  };
}

function registeredExcerptVideoSource(record, candidate, receiver) {
  const clean = cleanSheetWhitespace;
  const root = clean(candidate.sourceReviewFileId);
  const canonical = clean(candidate.existingCanonicalVideoId);
  if (!root || !canonical || (candidate.sourceFileId !== record.sourceVideoFileId && !(candidate.performanceContext && candidate.versionSourceFileIds?.includes(record.sourceVideoFileId)))
    || candidate.sourceEvent !== record.sourceEvent
    || candidate.videoRecordId !== `weaver:video:${root}`
    || candidate.gate?.decision !== "ready_for_poetry_please"
    || receiver.received !== true || receiver.canonicalVideoId !== canonical
    || receiver.sourceRecordId !== candidate.videoRecordId
    || receiver.event?.sourceEvent !== record.sourceEvent) return null;
  const matches = (receiver.renditions || []).filter(asset =>
    asset.assetType === "video_rendition" && asset.contentCollection === "videos"
    && asset.contentDocId === canonical && asset.sourceRecordId === candidate.videoRecordId
    && asset.reviewedSourceFileId === root && asset.outputFileId === record.sourceVideoFileId
    && asset.status === "active" && clean(asset.assetId || asset.id)
    && (asset.validationState === "verified_bytes"
      || (asset.role === "master" && asset.validationState === "source_reported")));
  if (matches.length !== 1) return null;
  return { canonicalVideoId: canonical, evidence: {
    mode: "registered_video_rendition", canonicalVideoId: canonical,
    sourceRecordId: record.sourceRecordId, sourceVideoFileId: record.sourceVideoFileId,
    reviewedSourceFileId: root, renditionAssetId: matches[0].assetId || matches[0].id,
    checkedAt: new Date().toISOString()
  } };
}

async function resolveRegisteredExcerptVideoSource(record) {
  const result = await getVideoCurationCandidates();
  const candidates = (result.candidates || []).filter(candidate =>
    candidateMatchesVideoSource(candidate, record.sourceVideoFileId) && candidate.sourceEvent === record.sourceEvent
    && candidate.existingCanonicalVideoId && candidate.sourceReviewFileId);
  if (candidates.length !== 1) return null;
  const candidate = candidates[0];
  const state = await inspectVideoReceiverState(candidate.prioritySetId, candidate.sourceFileId);
  return registeredExcerptVideoSource(record, candidate, state.receiver);
}

function videoExcerptBookFallback(record, response, result) {
  if (response.status !== 400 || result?.error !== "no_importable_weaver_excerpt_records"
    || Number(result.createdCount || 0) || Number(result.updatedCount || 0)
    || (Array.isArray(result.results) && result.results.length)
    || record.contentType !== "EXC" || !record.sourceVideoFileId || !record.sourceContentId
    || !cleanSheetWhitespace(record.sourceRecordId) || !cleanSheetWhitespace(record.bookTitle)
    || cleanSheetWhitespace(record.bookShortener)) return null;
  return {
    payload: { ...record, bookTitle: "", sourceBookTitle: record.bookTitle },
    evidence: { mode: "video_source_after_book_metadata_rejection", sourceBookTitle: record.bookTitle,
      receiverError: result.error, sourceRecordId: record.sourceRecordId,
      sourceVideoFileId: record.sourceVideoFileId, canonicalVideoId: record.sourceContentId,
      attemptedAt: new Date().toISOString() }
  };
}

async function readExistingPoetryPleaseHandoff(record) {
  const itemId = cleanSheetWhitespace(record.poetryPleaseItemId);
  if (!itemId) return null;
  const resolved = await readSurvivingContent(itemId, async id => {
    const response = await fetch(`${poetryPleaseApiUrl.replace(/\/$/, "")}/contentById?id=${encodeURIComponent(id)}`, {
      signal: AbortSignal.timeout(30000), cache: "no-store", headers:{"x-api-key":poetryPleaseApiKey}
    });
    const body = await response.json().catch(() => ({}));
    if (!response.ok) throw Error(`Existing PP item read failed (${response.status}); reconcile, do not re-import.`);
    return body;
  });
  if (["QI", "FPI"].includes(record.contentType)) {
    throw Error(`Existing PP graphic resolves to ${resolved.canonicalItemId}; use its existing repair path, not a new import.`);
  }
  const verified = verifySurvivingContent(record, resolved, record.sourceContentId || "");
  return {recordId:record.recordId, ok:true, poetryPleaseItemId:verified.canonicalItemId,
    response:{ok:true,createdCount:0,updatedCount:0},
    routingEvidence:{mode:"existing_pp_content_no_import",...verified,checkedAt:new Date().toISOString()}};
}

async function handoffApprovedExcerptsToPoetryPlease(records = [], {expectedCanonicalVideoId = ""} = {}) {
  const approvedRecords = Array.isArray(records) ? records.map(buildPoetryPleaseExcerptRecord).filter(Boolean) : [];
  if (!approvedRecords.length) {
    return { ok: true, skipped: true, reason: "no_records", results: [] };
  }
  if (!poetryPleaseApiKey) {
    return { ok: false, skipped: true, reason: "missing_poetry_please_api_key", results: [] };
  }

  const videoGates = approvedRecords.some(record => record.sourceVideoFileId)
    ? (await syncWeaverRuntimeDb("get_video_curation_gates", {})).records || []
    : [];

  const results = [];
  let createdCount = 0;
  let updatedCount = 0;
  let errorCount = 0;
  for (const record of approvedRecords) {
    if (record.invalid) {
      errorCount += 1;
      results.push({
        recordId: record.recordId,
        ok: false,
        error: record.error,
        response: { ok: false, error: record.error }
      });
      continue;
    }
    let routingEvidence;
    try {
      // A saved receiver identity is an existing delivery, even when PP has
      // hidden it. Read the survivor or hold; never submit it as a new import.
      const saved = records.find(row => row.recordId === record.recordId);
      if (saved?.poetryPleaseItemId) {
        const existing = await readExistingPoetryPleaseHandoff({...record,poetryPleaseItemId:saved.poetryPleaseItemId});
        results.push(existing);
        continue;
      }
      if (saved?.handedOffAt || ["failed", "sent"].includes(cleanSheetWhitespace(saved?.handoffStatus).toLowerCase())) {
        throw Error("Previous PP outcome needs receipt reconciliation; do not re-import.");
      }
      if (record.sourceVideoFileId) {
        let canonicalVideoId = poetryPleaseVideoIdForSourceFile(videoFamilyForFile(record.sourceVideoFileId)?.reviewSourceFileId || record.sourceVideoFileId, videoGates);
        if (!canonicalVideoId && record.contentType === "EXC") {
          const registered = await resolveRegisteredExcerptVideoSource(record);
          canonicalVideoId = registered?.canonicalVideoId || "";
          routingEvidence = registered?.evidence;
        }
        if (!canonicalVideoId && record.contentType === "EXC") {
          errorCount += 1;
          results.push({
            recordId: record.recordId,
            ok: false,
            error: "source_video_not_imported",
            response: { ok: false, error: "source_video_not_imported" }
          });
          continue;
        }
        if (expectedCanonicalVideoId && canonicalVideoId !== expectedCanonicalVideoId) throw new Error("Parent video identity changed before excerpt delivery");
        if (canonicalVideoId) record.sourceContentId = canonicalVideoId;
      }
      const post = payload => fetch(`${poetryPleaseApiUrl.replace(/\/$/, "")}/internal/weaverImport`, {
        method: "POST",
        headers: { "Content-Type": "application/json", "x-api-key": poetryPleaseApiKey },
        body: JSON.stringify({ contentType: record.contentType, payload }),
        signal: AbortSignal.timeout(30000)
      });
      let response = await post(record);
      let result = await response.json().catch(() => ({}));
      const fallback = record.sourceVideoFileId && record.bookTitle
        ? videoExcerptBookFallback(record, response, result) : null;
      routingEvidence = fallback ? { ...fallback.evidence, ...(routingEvidence ? { videoSource: routingEvidence } : {}) } : routingEvidence;
      if (fallback) {
        response = await post(fallback.payload);
        result = await response.json().catch(() => ({}));
      }
      const failedItem = Array.isArray(result.results) ? result.results.find(item => item.ok === false) : null;
      if (!response.ok || !result.ok || Number(result.errorCount || 0) > 0 || failedItem) {
        errorCount += 1;
        results.push({
          recordId: record.recordId,
          ok: false,
          error: result.error || failedItem?.error || `Poetry Please EXC handoff failed with ${response.status}`,
          response: result,
          ...(routingEvidence ? { routingEvidence } : {})
        });
        continue;
      }

      const itemId = cleanSheetWhitespace(
        result?.results?.[0]?.id ||
        result?.id ||
        result?.recordId
      );
      if (!itemId) {
        errorCount += 1;
        results.push({ recordId: record.recordId, ok: false,
          error: "Poetry Please returned no excerpt item identity; reconcile before retry.", response: result });
        continue;
      }
      createdCount += Number(result?.createdCount || 0);
      updatedCount += Number(result?.updatedCount || 0);
      results.push({
        recordId: record.recordId,
        ok: true,
        poetryPleaseItemId: itemId,
        response: result,
        ...(routingEvidence ? { routingEvidence } : {})
      });
    } catch (error) {
      errorCount += 1;
      results.push({
        recordId: record.recordId,
        ok: false,
        error: error.message,
        response: {},
        ...(routingEvidence ? { routingEvidence } : {})
      });
    }
  }

  return {
    ok: errorCount === 0,
    createdCount,
    updatedCount,
    errorCount,
    results
  };
}

function normalizeExcerptHandoffStatus(value) {
  return cleanSheetWhitespace(value).toLowerCase();
}

async function updateExcerptHandoffStatuses(records, poetryPlease) {
  const handoffRecords = Array.isArray(records) ? records : [];
  if (!handoffRecords.length) {
    return { ok: true, savedCount: 0, records: [] };
  }

  const now = new Date().toISOString();
  const resultRows = Array.isArray(poetryPlease?.results) ? poetryPlease.results : [];
  const resultsFor = record => resultRows.filter(result =>
    cleanSheetWhitespace(result.recordId) === cleanSheetWhitespace(record.recordId));
  const acknowledged = record => {
    const matches = resultsFor(record);
    return matches.length === 1 && matches[0].ok === true
      && Boolean(cleanSheetWhitespace(matches[0].poetryPleaseItemId));
  };
  const statusUpdates = handoffRecords.map(record => ({
    ...record,
    ...(resultsFor(record)[0]?.routingEvidence ? { routingEvidence: resultsFor(record)[0].routingEvidence } : {}),
    handoffStatus: acknowledged(record) ? "sent" : "failed",
    handedOffAt: !acknowledged(record)
      ? String(record.handedOffAt || "")
      : now,
    poetryPleaseItemId: !acknowledged(record)
      ? String(record.poetryPleaseItemId || "")
      : cleanSheetWhitespace(resultsFor(record)[0]?.poetryPleaseItemId),
    errorMessage: !acknowledged(record)
      ? String(
          resultsFor(record)[0]?.error ||
          poetryPlease?.error ||
          poetryPlease?.reason ||
          "Missing or ambiguous Poetry Please item acknowledgement; reconcile before retry."
        )
      : "",
    updatedAt: now
  }));
  const sheetWrites = statusUpdates
    .flatMap(record => {
      const sourceRow = parseInt(record?.payload?.sourceRow || 0, 10);
      if (!sourceRow || sourceRow < SHEET_SOURCE_CONFIG.startRow) {
        return [];
      }
      const noteValue = cleanSheetWhitespace(record.poetryPleaseItemId)
        ? `item=${cleanSheetWhitespace(record.poetryPleaseItemId)}${record.errorMessage ? `; ${record.errorMessage}` : ""}`
        : String(record.errorMessage || "");
      return [
        {
          range: `'${sourceSheetName.replace(/'/g, "''")}'!${toA1Column(SHEET_SOURCE_CONFIG.columnMap.excerptPoetryPleaseStatus)}${sourceRow}`,
          values: [[String(record.handoffStatus || "")]]
        },
        {
          range: `'${sourceSheetName.replace(/'/g, "''")}'!${toA1Column(SHEET_SOURCE_CONFIG.columnMap.excerptPoetryPleaseUpdatedAt)}${sourceRow}`,
          values: [[String(record.handedOffAt || record.updatedAt || "")]]
        },
        {
          range: `'${sourceSheetName.replace(/'/g, "''")}'!${toA1Column(SHEET_SOURCE_CONFIG.columnMap.excerptPoetryPleaseNote)}${sourceRow}`,
          values: [[noteValue]]
        }
      ];
    });
  const statusResult = await syncWeaverRuntimeDb("upsert_excerpt_handoffs", { handoffs: statusUpdates });
  if (!statusResult.ok || statusResult.records?.length !== statusUpdates.length) {
    throw new Error("Durable excerpt handoff status was not saved; reconcile before retry.");
  }
  let compatibilityWarning = "";
  if (sheetWrites.length) {
    try { await batchUpdateSheetValuesServer(sheetWrites); }
    catch (error) { compatibilityWarning = `Durable status saved; sheet compatibility update failed: ${error.message}`; }
  }
  invalidateQueueSnapshots();
  return {
    ok: true,
    compatibilityWarning,
    savedCount: Array.isArray(statusResult?.records) ? statusResult.records.length : handoffRecords.length,
    records: Array.isArray(statusResult?.records) ? statusResult.records : handoffRecords
  };
}

async function getExcerptHandoffRecords({ recordIds = [], statuses = [] } = {}) {
  const exportResult = await getApprovedExcerptsExportFromSheets();
  const approvedRecords = Array.isArray(exportResult?.records) ? exportResult.records : [];
  const approvedHandoffs = approvedRecords
    .map(buildExcerptHandoffFromApprovedExportRecord)
    .filter(Boolean);
  const approvedById = new Map(
    approvedHandoffs.map(record => [cleanSheetWhitespace(record.recordId), record])
  );
  const result = await syncWeaverRuntimeDb("get_excerpt_handoffs", { recordIds: recordIds.length ? recordIds : approvedHandoffs.map(record => record.recordId) });
  const runtimeRecords = Array.isArray(result?.records) ? result.records : [];
  const runtimeById = new Map(
    runtimeRecords.map(record => [cleanSheetWhitespace(record.recordId), record])
  );
  const records = approvedHandoffs.map(record => {
    const runtimeRecord = runtimeById.get(cleanSheetWhitespace(record.recordId));
    return runtimeRecord ? { ...record, ...runtimeRecord } : record;
  });
  const requestedIds = new Set(
    (Array.isArray(recordIds) ? recordIds : [])
      .map(value => cleanSheetWhitespace(value))
      .filter(Boolean)
  );
  const scopedRecords = requestedIds.size
    ? records.filter(record => requestedIds.has(cleanSheetWhitespace(record.recordId)))
    : records;
  const normalizedStatuses = (Array.isArray(statuses) ? statuses : [])
    .map(normalizeExcerptHandoffStatus)
    .filter(Boolean);
  const filtered = normalizedStatuses.length
    ? scopedRecords.filter(record => normalizedStatuses.includes(normalizeExcerptHandoffStatus(record.handoffStatus)))
    : scopedRecords;
  return {
    ok: true,
    count: filtered.length,
    records: filtered
  };
}

async function retryExcerptHandoffs({ recordIds = [], statuses = ["queued", "failed"], checkedBy = "" } = {}) {
  const handoffResult = await getExcerptHandoffRecords({ recordIds, statuses });
  const allRecords = Array.isArray(handoffResult.records) ? handoffResult.records : [];
  const managed = allRecords.filter(r=>r.delivery?.schemaVersion === "1");
  const legacy = allRecords.filter(r=>r.delivery?.schemaVersion !== "1");
  const hasPriorOutcome = r => cleanSheetWhitespace(r.poetryPleaseItemId)
    || cleanSheetWhitespace(r.handedOffAt) || ["failed", "sent"].includes(normalizeExcerptHandoffStatus(r.handoffStatus));
  const existing = legacy.filter(hasPriorOutcome);
  const reconciled = [];
  // Existing PP identities are receipt-only work, never import retries.
  for (const record of existing) {
    reconciled.push(await inspectExcerptHandoffReceipt(record.recordId, checkedBy, true));
  }
  const records = legacy.filter(r => !hasPriorOutcome(r));
  if (managed.length) {
    const run = await runScheduledVideoExcerptDeliveries({recordIds:managed.map(r=>r.recordId)});
    if (!records.length) return {ok:run.ok,retriedCount:0,managedQueue:true,queueRun:run,records:managed};
  }
  if (!records.length) {
    return { ok: true, retriedCount: 0, reconciledCount: reconciled.length,
      skipped: !reconciled.length, reason: reconciled.length ? "receipt_only_no_resend" : "no_records",
      records: reconciled.map(row => row.record) };
  }

  let poetryPlease = { ok: true, skipped: true, reason: "no_records" };
  try {
    poetryPlease = await handoffApprovedExcerptsToPoetryPlease(records);
  } catch (error) {
    poetryPlease = { ok: false, error: error.message };
  }

  const statusResult = await updateExcerptHandoffStatuses(records, poetryPlease);
  return {
    ok: Boolean(statusResult.ok),
    retriedCount: records.length,
    records: statusResult.records,
    poetryPlease
  };
}

async function inspectExcerptHandoffReceipt(recordId, checkedBy = "", apply = false, timeoutMs = 30000) {
  if (!poetryPleaseApiKey) throw new Error("Poetry Please connection is not configured.");
  if (!recordId || recordId.length > 400) throw new Error("Choose one exact excerpt handoff.");
  const loadApprovedSource = async () => {
    const approved = await getApprovedExcerptsExportFromSheets();
    if (!approved?.ok) throw new Error("Current authoritative approvals unavailable");
    // Missing legacy timestamps are unknown, not the current clock time.
    // Keep the complete source comparison, including real approval timestamps.
    return (approved.records || []).map(row => buildExcerptHandoffFromApprovedExportRecord(row,
      {missingTimestamp: ""})).find(row => row?.recordId === recordId);
  };
  const [record, runtime] = await Promise.all([
    loadApprovedSource(),
    syncWeaverRuntimeDb("get_excerpt_handoffs", { recordIds: [recordId] })
  ]);
  const stored = runtime.records?.find(row => row.recordId === recordId);
  const expected = stored || record;
  if (!record || !expected || !["EXC", "FP"].includes(record.contentType)
    || record.sourceRecordId !== expected.sourceRecordId
    || excerptFingerprint(record.excerpt) !== excerptFingerprint(expected.excerpt)
    || expected.delivery?.schemaVersion === "1" && (videoExcerptDeliveryFingerprint(record) !== expected.delivery.sourceFingerprint
      || ["sending", "needs_source_review"].includes(expected.delivery.state))) {
    throw new Error("The approved source and saved handoff require review.");
  }
  const source = buildPoetryPleaseExcerptRecord(record);
  if (!source || source.invalid) throw new Error(source?.error || "The approved source is incomplete.");
  let canonicalVideoId = "";
  if (source.sourceVideoFileId) {
    const gates = await syncWeaverRuntimeDb("get_video_curation_gates", {});
    canonicalVideoId = poetryPleaseVideoIdForSourceFile(videoFamilyForFile(source.sourceVideoFileId)?.reviewSourceFileId || source.sourceVideoFileId, gates.records || []);
    if (!canonicalVideoId) throw new Error("Source video has no verified Weaver handoff. Resolve that video first.");
  }
  const read = async (path, authenticated = false) => {
    const response = await fetch(`${poetryPleaseApiUrl.replace(/\/$/, "")}/${path}`, {
      headers: authenticated ? { "x-api-key": poetryPleaseApiKey } : {},
      signal: AbortSignal.timeout(timeoutMs), cache: "no-store"
    });
    const body = await response.json().catch(() => ({}));
    if (!response.ok) throw new Error(body.error || `Receiver read failed (${response.status}).`);
    return body;
  };
  let acknowledgement;
  const acknowledgedRecord = {...record, sourceRecordId:source.sourceRecordId,
    poetryPleaseItemId:
    expected.reconciliation?.receipt?.originalCanonicalExcerptId || record.poetryPleaseItemId};
  if (expected.receiptLookup) {
    const lookup = expected.receiptLookup;
    const exact = await read(`internal/weaverImportHealth?sourceRecordId=${encodeURIComponent(record.sourceRecordId)}&importLedgerId=${encodeURIComponent(lookup.importLedgerId || "")}`, true);
    acknowledgement = findExactExcerptAcknowledgement(acknowledgedRecord, lookup, exact, canonicalVideoId);
  } else {
    const health = await read("internal/weaverImportHealth?limit=250", true);
    acknowledgement = findExcerptAcknowledgement(acknowledgedRecord, health, canonicalVideoId);
  }
  const resolved = await readSurvivingContent(acknowledgement.canonicalExcerptId,
    id => read(`contentById?id=${encodeURIComponent(id)}`, true));
  verifySurvivingContent(record, resolved, canonicalVideoId);
  const receipt = verifyExcerptReadback(record,
    {...acknowledgement, canonicalExcerptId:resolved.canonicalItemId}, resolved.body);
  if (receipt.sourceRecordId !== record.sourceRecordId) {
    // Full poems retain their intake ID locally and their established canonical
    // source ID in PP. Preserve both; no new import or source rewrite.
    receipt.receiverSourceRecordId = receipt.sourceRecordId;
    receipt.sourceRecordId = record.sourceRecordId;
  }
  if (expected.poetryPleaseItemId && ![resolved.requestedItemId, resolved.canonicalItemId,
    ...resolved.survivorChain.flatMap(link => [link.fromItemId, link.toItemId])].includes(expected.poetryPleaseItemId)) {
    throw Error("The saved PP identity is outside the verified survivor chain; do not resend.");
  }
  if (resolved.survivorChain.length) {
    receipt.originalCanonicalExcerptId = acknowledgement.canonicalExcerptId;
    receipt.survivorChain = resolved.survivorChain;
  }
  if (!apply) return { ok: true, receipt, canReconcile: ["failed", "queued"].includes(expected.handoffStatus) };
  if (!checkedBy) throw new Error("Verified administrator required.");
  const fresh = await loadApprovedSource();
  if (JSON.stringify(fresh) !== JSON.stringify(record)) throw new Error("The approved source changed; refresh before reconciling.");
  const result = await syncWeaverRuntimeDb("reconcile_excerpt_handoff", { expectedRecord: expected, approvedBaseline: !stored, receipt, checkedBy });
  if (!result.saved) throw new Error(result.reason || "The handoff changed; refresh before reconciling.");
  invalidateQueueSnapshots();
  const verified = await syncWeaverRuntimeDb("get_excerpt_handoffs", { recordIds: [recordId] });
  const saved = verified.records?.find(row => row.recordId === recordId);
  if (saved?.handoffStatus !== "sent" || saved.poetryPleaseItemId !== receipt.canonicalExcerptId) {
    throw new Error("The durable status readback did not match; do not resend.");
  }
  return { ok: true, saved: true, receipt, record: saved };
}

async function backfillApprovedExcerptHandoffs({ since = "", sourceRecordIds = [] } = {}) {
  const exportResult = await getApprovedExcerptsExportFromSheets({ since });
  const approvedRecords = Array.isArray(exportResult?.records) ? exportResult.records : [];
  const requestedIds = new Set(
    (Array.isArray(sourceRecordIds) ? sourceRecordIds : [])
      .map(value => cleanSheetWhitespace(value))
      .filter(Boolean)
  );
  const candidates = requestedIds.size
    ? approvedRecords.filter(record => requestedIds.has(cleanSheetWhitespace(record?.sourceRecordId)))
    : approvedRecords;
  const targetRecordIds = candidates
    .map(record => {
      const sourceRecordId = cleanSheetWhitespace(record?.sourceRecordId);
      if (!sourceRecordId) return "";
      const contentType = normalizeExcerptContentType(record?.contentType || "EXC");
      return `weaver-${contentType.toLowerCase()}-${sourceRecordId}`;
    })
    .filter(Boolean);
  const existingResult = await getExcerptHandoffRecords({ recordIds: targetRecordIds });
  const existingIds = new Set(
    (Array.isArray(existingResult?.records) ? existingResult.records : [])
      .map(record => cleanSheetWhitespace(record?.recordId))
      .filter(Boolean)
  );
  const missing = candidates.filter(
    record => {
      const sourceRecordId = cleanSheetWhitespace(record?.sourceRecordId);
      const contentType = normalizeExcerptContentType(record?.contentType || "EXC");
      return !existingIds.has(`weaver-${contentType.toLowerCase()}-${sourceRecordId}`);
    }
  );
  const handoffs = missing
    .map(buildExcerptHandoffFromApprovedExportRecord)
    .filter(Boolean);

  if (!handoffs.length) {
    return {
      ok: true,
      savedCount: 0,
      skipped: true,
      reason: "no_missing_records",
      records: []
    };
  }

  const upsertResult = await syncWeaverRuntimeDb("upsert_excerpt_handoffs", { handoffs });
  const records = Array.isArray(upsertResult?.records) ? upsertResult.records : handoffs;
  let poetryPlease = { ok: true, skipped: true, reason: "no_records" };
  try {
    poetryPlease = await handoffApprovedExcerptsToPoetryPlease(records);
  } catch (error) {
    poetryPlease = { ok: false, error: error.message };
  }
  const statusResult = await updateExcerptHandoffStatuses(records, poetryPlease);
  return {
    ok: Boolean(statusResult.ok),
    savedCount: records.length,
    records: statusResult.records,
    poetryPlease
  };
}

function hasResolvedGraphicsQcDecision(record) {
  return !!normalizeGraphicsQcDecision(record?.graphicsQcDecision);
}

function buildCleanupSheetGraphicsRecords(values = [], qcState = new Map(), canonicalBookAuthorMap = null) {
  const records = [];

  values.forEach((row, index) => {
    const currentBookTitle = cleanSheetWhitespace(row[2]);
    if (!currentBookTitle) return;

    const recordId = (row[8] || "").toString();
    const qc = qcState.get(String(index + 2)) || {};
    const notes = (row[4] || "").toString();
    const noteMeta = parseIntakeMetadataFromNotes(notes);
    records.push({
      sheetRow: index + 2,
      storageTarget: "cleanup_sheet",
      author: resolveGraphicsAuthor(row[0] || "", currentBookTitle, canonicalBookAuthorMap),
      poemTitle: (row[1] || "").toString(),
      bookTitle: currentBookTitle,
      quoteText: (row[3] || "").toString(),
      notes,
      socialMediaHandle: noteMeta.socialMediaHandle || "",
      instagramHandle: noteMeta.socialMediaHandle || "",
      igHandle: noteMeta.socialMediaHandle || "",
      approved: cleanSheetWhitespace(row[5]),
      created: cleanSheetWhitespace(row[6]),
      workflowStatus: cleanSheetWhitespace(row[7]),
      recordId,
      graphicsRequestId: buildWeaverGraphicsRequestId({
        recordId,
        author: resolveGraphicsAuthor(row[0] || "", currentBookTitle, canonicalBookAuthorMap),
        poemTitle: (row[1] || "").toString(),
        bookTitle: currentBookTitle,
        quoteText: (row[3] || "").toString()
      }),
      graphicsQcDecision: cleanSheetWhitespace(qc.decision),
      graphicsQcNote: qc.note || "",
      graphicsQcUpdatedAt: cleanSheetWhitespace(qc.updatedAt)
    });
  });

  return records;
}

async function getPendingGraphicsQcRecords({ includeCleanup = true } = {}) {
  return getCachedQueueSnapshot(`graphics-qc-pending:${includeCleanup ? "all" : "pig-only"}`, async () => {
    const qcReadBackend = cleanSheetWhitespace(process.env.WEAVER_GRAPHICS_QC_READ_BACKEND).toLowerCase();
    const cleanupReadBackend = cleanSheetWhitespace(process.env.WEAVER_GRAPHICS_CLEANUP_READ_BACKEND).toLowerCase();
    if (qcReadBackend === "firestore" && (!includeCleanup || cleanupReadBackend === "firestore")) {
      const result = await syncWeaverRuntimeDb("get_pending_graphics_qc", { includeCleanup });
      if (!result?.ok || !Array.isArray(result.records)) {
        throw new Error(result?.error || "Firestore Graphics QC queue read failed");
      }
      return result.records;
    }
    const range = `'${graphicsCleanupSheetName.replace(/'/g, "''")}'!A2:I`;
    const [pigRows, canonicalBookAuthorMap, cleanupState] = await Promise.all([
      readPigCompletedGraphicsRows(),
      getCanonicalGraphicsBookAuthorMap(),
      includeCleanup
        ? Promise.all([fetchSheetValuesServer(range), getGraphicsQcStateMapFromSheets()])
        : Promise.resolve([[], new Map()])
    ]);
    const completionIds = pigRows.map(row => row[PIG_COMPLETION_COLUMNS.completionId - 1]);
    const requestIds = pigRows.map(row => cleanSheetWhitespace(row[PIG_COMPLETION_COLUMNS.requestId - 1]));
    const [runtimeState, handoffState] = await Promise.all([
      getRuntimeGraphicsState(completionIds),
      getRuntimeGraphicsHandoffState(requestIds)
    ]);
    const [values, qcState] = cleanupState;

    const cleanupRecords = includeCleanup
      ? buildCleanupSheetGraphicsRecords(values, qcState, canonicalBookAuthorMap)
      : [];
    const pendingCleanupRecords = cleanupRecords.filter(record => !hasResolvedGraphicsQcDecision(record));
    if (
      pendingCleanupRecords.length
      && cleanSheetWhitespace(process.env.WEAVER_GRAPHICS_CLEANUP_MIGRATE_ON_READ).toLowerCase() === "true"
    ) {
      const migration = await syncWeaverRuntimeDb("upsert_graphics_qc_queue_cards", {
        cards: pendingCleanupRecords
      });
      if (!migration?.ok || Number(migration.written || 0) !== pendingCleanupRecords.length) {
        throw new Error(migration?.error || "Cleanup Graphics QC Firestore migration was incomplete");
      }
    }
    const pigRecords = await hydrateGraphicsFolderAssets(pigRows
      .map((row, index) => overlayRuntimeHandoffState(
        overlayRuntimeGraphicsState(buildPigQcRecordFromSheetRow(row, index, canonicalBookAuthorMap), runtimeState),
        handoffState
      ))
      .filter(Boolean));

    return collapsePendingGraphicsQcRecords(
      mergeRecordCollections([cleanupRecords, pigRecords])
    ).filter(record => !hasResolvedGraphicsQcDecision(record));
  }, 30000);
}

function buildGraphicsReworkRequestId(completion) {
  const completionId = cleanSheetWhitespace(completion?.pigCompletionId);
  if (!completionId) return "";
  return `rework:${completionId}`;
}

function buildGraphicsReworkRequestRecord(completion) {
  const rejectReason = getGraphicsQcRejectReason(completion);
  if (normalizeGraphicsQcDecision(completion?.graphicsQcDecision) !== "REJECT" || rejectReason !== "correct_and_recreate") {
    return null;
  }

  const parsedNote = parseGraphicsQcStructuredNoteServer(completion.graphicsQcNote || "");
  const metadataIssue = completion.metadataIssue || parsedNote.metadataIssue;
  const aestheticIssue = completion.aestheticIssue || parsedNote.aestheticIssue;
  const reworkNotes = [
    "QC requested rework.",
    metadataIssue ? `Metadata issue: ${metadataIssue}` : "",
    aestheticIssue ? `Aesthetic issue: ${aestheticIssue}` : "",
    parsedNote.details ? `Details: ${parsedNote.details}` : ""
  ].filter(Boolean).join(" ");
  const originalGraphicsRequestId = cleanSheetWhitespace(completion.graphicsRequestId);
  const revisionOf = cleanSheetWhitespace(completion.pigCompletionId);
  const sourceRecordId = cleanSheetWhitespace(completion.sourceRecordId || completion.recordId);
  const contentType = inferPoetryPleaseContentType(completion, "");
  if (!contentType) {
    throw new Error(`Rejected completion ${revisionOf || "without an ID"} is missing contentType`);
  }
  const contentId = cleanSheetWhitespace(completion.contentId || completion.imageId || sourceRecordId || `pig:${revisionOf}`);
  const requestedChanges = parsedNote.details || completion.graphicsQcNote || reworkNotes;

  return {
    queueSheetRow: completion.sourceSheetRow || completion.sheetRow || "",
    sourceSheetRow: completion.sourceSheetRow || completion.sheetRow || "",
    bookTitle: completion.bookTitle,
    poemTitle: completion.poemTitle,
    author: completion.author,
    quoteText: completion.quoteText,
    text: completion.quoteText,
    notes: reworkNotes,
    approved: "Y",
    created: "",
    workflowStatus: "QC requested rework",
    recordId: `rework:${cleanSheetWhitespace(completion.pigCompletionId)}`,
    graphicsRequestId: buildGraphicsReworkRequestId(completion),
    originalGraphicsRequestId,
    revisionOf,
    version: 2,
    pigProjectId: cleanSheetWhitespace(completion.pigProjectId),
    editableProjectFileId: cleanSheetWhitespace(completion.editableProjectFileId || completion.projectFileId),
    editableProjectUrl: cleanSheetWhitespace(completion.editableProjectUrl),
    sourceRecordId,
    contentId,
    imageId: contentId,
    contentType,
    imageType: contentType,
    queueView: "rework",
    isActionable: true,
    statusLabel: "rework requested",
    nextAction: "rework",
    reworkReason: rejectReason,
    rejectReason,
    rejectedReason: rejectReason,
    metadataIssue,
    aestheticIssue,
    qcNote: completion.graphicsQcNote || "",
    requestedChanges,
    previousAssetUrl: cleanSheetWhitespace(completion.assetLinkUrl),
    previousAssetPreviewUrl: cleanSheetWhitespace(completion.assetPreviewUrl),
    previousAssetSet: completion.assetSet || [],
    assetSet: completion.assetSet || [],
    affectedCardIndex: completion.affectedCardIndex,
    assetUrl: cleanSheetWhitespace(completion.assetLinkUrl),
    assetPreviewUrl: cleanSheetWhitespace(completion.assetPreviewUrl),
    handoffStatus: "rework_requested",
    pigStatus: "needs_rework",
    qcStatus: "rejected",
    source: "weaver_qc_rework",
    sourceRequestId: cleanSheetWhitespace(completion.graphicsRequestId),
    sourceCompletionId: cleanSheetWhitespace(completion.pigCompletionId)
  };
}

function buildGraphicsMismatchRecord(completion) {
  const rejectReason = getGraphicsQcRejectReason(completion);
  if (normalizeGraphicsQcDecision(completion?.graphicsQcDecision) !== "REJECT" || rejectReason !== "mismatched_graphic") {
    return null;
  }

  const parsedNote = parseGraphicsQcStructuredNoteServer(completion.graphicsQcNote || "");

  return {
    ...completion,
    workflowStatus: "QC flagged mismatch",
    notes: parsedNote.details ? `Mismatch note: ${parsedNote.details}` : (completion.notes || ""),
    rejectReason,
    metadataIssue: completion.metadataIssue || parsedNote.metadataIssue || "",
    aestheticIssue: completion.aestheticIssue || parsedNote.aestheticIssue || "",
    source: "weaver_qc_mismatch",
    sourceRequestId: cleanSheetWhitespace(completion.graphicsRequestId),
    sourceCompletionId: cleanSheetWhitespace(completion.pigCompletionId)
  };
}

async function getPigReworkRequests(filterMode = "all") {
  const rows = await readPigCompletedGraphicsRows();
  const canonicalBookAuthorMap = await getCanonicalGraphicsBookAuthorMap();
  const runtimeState = await getRuntimeGraphicsState(rows.map(row => row[PIG_COMPLETION_COLUMNS.completionId - 1]));
  const handoffState = await getRuntimeGraphicsHandoffState(
    rows.map(row => cleanSheetWhitespace(row[PIG_COMPLETION_COLUMNS.requestId - 1]))
  );
  let records = rows
    .map((row, index) => overlayRuntimeHandoffState(
      overlayRuntimeGraphicsState(buildPigQcRecordFromSheetRow(row, index, canonicalBookAuthorMap), runtimeState),
      handoffState
    ))
    .filter(Boolean)
    .map(buildGraphicsReworkRequestRecord)
    .filter(Boolean);

  if (cleanSheetWhitespace(filterMode).toLowerCase() === "current_titles") {
    const allowed = await getReviewQueueIncludeSet();
    records = records.filter(record => allowed.has(normalizeBookKey(record.bookTitle)));
  }

  return records;
}

async function getPigMismatchRecords(filterMode = "all") {
  return getCachedQueueSnapshot(`graphics-mismatch:${cleanSheetWhitespace(filterMode).toLowerCase() || "all"}`, async () => {
    const [rejected, approved] = await Promise.all([getReviewedPigGraphicsRecords("REJECT"), getReviewedPigGraphicsRecords("APPROVE")]);
    let records = rejected.map(buildGraphicsMismatchRecord).filter(Boolean)
      .filter(record => !approved.some(replacement =>
        replacement.graphicsRequestId === record.graphicsRequestId
        && replacement.pigCompletionId !== record.pigCompletionId
        && record.textHash && replacement.textHash === record.textHash
        && Date.parse(replacement.completedAt) > Date.parse(record.completedAt)
      ));

    if (cleanSheetWhitespace(filterMode).toLowerCase() === "current_titles") {
      const allowed = await getReviewQueueIncludeSet();
      records = records.filter(record => allowed.has(normalizeBookKey(record.bookTitle)));
    }

    return records;
  });
}

function buildCompletedRequestLookup(rows = []) {
  const requestIds = new Set();
  const sourceSheetRows = new Set();
  const sourceRecordIds = new Set();
  rows.forEach((row, index) => {
    const completion = buildPigQcRecordFromSheetRow(row, index);
    if (!completion) return;
    const requestId = cleanSheetWhitespace(completion.graphicsRequestId);
    if (requestId) {
      requestIds.add(requestId);
    }
    const pigRequestId = cleanSheetWhitespace(completion.pigRequestId);
    if (pigRequestId) {
      requestIds.add(pigRequestId);
    }
    if (completion.sourceSheetRow) {
      sourceSheetRows.add(String(completion.sourceSheetRow));
      requestIds.add(`weaver:row-${completion.sourceSheetRow}`);
    }
    const sourceRecordId = cleanSheetWhitespace(completion.sourceRecordId);
    if (sourceRecordId) {
      sourceRecordIds.add(sourceRecordId);
    }
    const sourceRowRequestId = buildWeaverGraphicsRequestId({
      recordId: sourceRecordId,
      author: completion.author,
      poemTitle: completion.poemTitle,
      bookTitle: completion.bookTitle,
      quoteText: completion.quoteText
    });
    if (sourceRowRequestId) {
      requestIds.add(sourceRowRequestId);
    }
  });
  return { requestIds, sourceSheetRows, sourceRecordIds };
}

function dedupeGraphicsQueueRecords(records = []) {
  const byKey = new Map();

  records.forEach(record => {
    const key = [
      normalizeBookKey(record?.bookTitle),
      cleanSheetWhitespace(record?.author).toLowerCase(),
      cleanSheetWhitespace(record?.poemTitle).toLowerCase(),
      cleanSheetWhitespace(record?.quoteText)
    ].join("::");
    if (!key.replace(/:+/g, "")) return;
    const existing = byKey.get(key);
    if (!existing) {
      byKey.set(key, record);
      return;
    }
    const existingRow = Number(existing.queueSheetRow || 0) || Number.MAX_SAFE_INTEGER;
    const nextRow = Number(record.queueSheetRow || 0) || Number.MAX_SAFE_INTEGER;
    if (nextRow < existingRow) {
      byKey.set(key, record);
    }
  });

  return Array.from(byKey.values());
}

async function getPigGraphicsRequests(filterMode = "all", { includeCompleted = false } = {}) {
  const cacheKey = `graphics-requests:${cleanSheetWhitespace(filterMode).toLowerCase() || "all"}:${includeCompleted ? "with-completed" : "open-only"}`;
  return getCachedQueueSnapshot(cacheKey, async () => {
    const range = `'${graphicsQueueSheetName.replace(/'/g, "''")}'!A2:I`;
    const [rows, completionRows, reworkRequests, canonicalBookAuthorMap] = await Promise.all([
      fetchSheetValuesServer(range),
      readPigCompletedGraphicsRows(),
      getPigReworkRequests(filterMode),
      getCanonicalGraphicsBookAuthorMap()
    ]);
    const completedLookup = buildCompletedRequestLookup(completionRows);
    let records = rows
      .map((row, index) => buildGraphicsRequestRecordFromQueueRow(row, index, canonicalBookAuthorMap))
      .filter(Boolean)
      .filter(record => {
        if (includeCompleted) return true;
        const requestId = cleanSheetWhitespace(record.graphicsRequestId);
        const sourceRow = record.queueSheetRow ? String(record.queueSheetRow) : "";
        const recordId = cleanSheetWhitespace(record.recordId);
        return requestId
          && !completedLookup.requestIds.has(requestId)
          && (!sourceRow || !completedLookup.sourceSheetRows.has(sourceRow))
          && (!recordId || !completedLookup.sourceRecordIds.has(recordId));
      });

    const queueLedgerRequests = records
      .map(buildGraphicsHandoffLedgerRequest)
      .filter(request => cleanSheetWhitespace(request.graphicsRequestId));
    if (queueLedgerRequests.length) {
      const ledgerByRequestId = await getRuntimeGraphicsHandoffState(
        queueLedgerRequests.map(request => request.graphicsRequestId)
      );
      const newRequests = queueLedgerRequests.filter(request =>
        !ledgerByRequestId[cleanSheetWhitespace(request.graphicsRequestId)]
      );
      if (newRequests.length) {
        await syncWeaverRuntimeDb("upsert_handoff_requests", { requests: newRequests }).catch(() => null);
        Object.assign(ledgerByRequestId, await getRuntimeGraphicsHandoffState(
          newRequests.map(request => request.graphicsRequestId)
        ));
      }
      records = records.filter(record => {
        const ledger = ledgerByRequestId[cleanSheetWhitespace(record.graphicsRequestId)];
        if (!ledger) return true;
        const handoffStatus = cleanSheetWhitespace(ledger.handoffStatus).toLowerCase();
        const pigStatus = cleanSheetWhitespace(ledger.pigStatus).toLowerCase();
        const qcStatus = cleanSheetWhitespace(ledger.qcStatus).toLowerCase();
        return (
          (handoffStatus === "requested" || handoffStatus === "claimed" || handoffStatus === "rejected")
          && !["generated", "exported", "uploaded", "failed"].includes(pigStatus)
          && (qcStatus === "not_sent" || qcStatus === "needs_revision")
        );
      });
    }

    if (cleanSheetWhitespace(filterMode).toLowerCase() === "current_titles") {
      const allowed = await getReviewQueueIncludeSet();
      records = records.filter(record => allowed.has(normalizeBookKey(record.bookTitle)));
    }

    return [...dedupeGraphicsQueueRecords(records), ...reworkRequests];
  });
}

async function getPigGraphicsRequestBooks(filterMode = "all") {
  const records = await getPigGraphicsRequests(filterMode);
  return summarizeBooks(records);
}

function summarizeGraphicsHandoffBooks(records = []) {
  const byKey = new Map();

  records.forEach(record => {
    const bookTitle = cleanSheetWhitespace(record.bookTitle);
    const bookKey = normalizeBookKey(bookTitle);
    if (!bookKey) return;
    if (!byKey.has(bookKey)) {
      byKey.set(bookKey, {
        bookTitle,
        bookKey,
        count: 0,
        actionableCount: 0,
        reworkCount: 0
      });
    }

    const summary = byKey.get(bookKey);
    summary.bookTitle = choosePreferredBookTitle(summary.bookTitle, bookTitle);
    summary.count += 1;
    summary.actionableCount += 1;
    if (
      cleanSheetWhitespace(record.queueView).toLowerCase() === "rework"
      || cleanSheetWhitespace(record.sourceSystem || record.source).toLowerCase() === "weaver_qc_rework"
    ) {
      summary.reworkCount += 1;
    }
  });

  return Array.from(byKey.values())
    .map(summary => {
      const nextAction = summary.reworkCount > 0 && summary.reworkCount === summary.actionableCount
        ? "rework"
        : "generate";
      const statusLabel = nextAction === "rework"
        ? `${summary.actionableCount} rework`
        : `${summary.actionableCount} open`;
      return {
        ...summary,
        nextAction,
        statusLabel
      };
    })
    .sort((left, right) => left.bookTitle.localeCompare(right.bookTitle));
}

const COVERAGE_NEEDS_DEFAULT_TARGET_COUNT = 10;
const CURRENT_TITLES_QI_TARGET = 25;
let poetryPleaseQiCoverageCache = null;

function normalizeQiCoverageKey(value = "") {
  return cleanSheetWhitespace(value)
    .normalize("NFKD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, " ")
    .trim();
}

async function fetchPoetryPleaseQiCoverageCounts() {
  if (poetryPleaseQiCoverageCache?.expiresAt > Date.now()) return poetryPleaseQiCoverageCache.value;
  if (!poetryPleaseApiKey) return { ok: false, countsByBookKey: new Map(), error: "missing_poetry_please_api_key" };
  try {
    const url = new URL(`${poetryPleaseApiUrl.replace(/\/$/, "")}/internal/coverageCounts`);
    url.searchParams.set("lane", "QI");
    const response = await fetch(url, {
      headers: { Accept: "application/json", "x-api-key": poetryPleaseApiKey },
      signal: AbortSignal.timeout(12000)
    });
    const payload = await response.json().catch(() => ({}));
    if (!response.ok || !payload.ok) throw new Error(payload.error || `coverageCounts failed with ${response.status}`);
    const countsByBookKey = new Map();
    (Array.isArray(payload.counts) ? payload.counts : []).forEach(entry => {
      const count = Number(entry.count);
      if (!Number.isFinite(count) || count < 0) return;
      for (const value of [entry.bookKey, entry.bookTitle]) {
        const key = normalizeQiCoverageKey(value);
        if (key) countsByBookKey.set(key, count);
      }
    });
    const result = { ok: true, countsByBookKey, snapshotMeta: payload.snapshotMeta || null };
    poetryPleaseQiCoverageCache = { expiresAt: Date.now() + 60_000, value: result };
    return result;
  } catch (error) {
    console.warn("[current_titles] Poetry Please QI coverage unavailable:", error.message);
    return { ok: false, countsByBookKey: new Map(), error: error.message };
  }
}

function applyCurrentTitlesQiHold(records = [], filterMode = "all", coverage = null) {
  const heldView = filterMode === "current_titles_held";
  return records.flatMap(record => {
    const isCurrentTitleQi = cleanSheetWhitespace(record.queueView).toLowerCase() === "current_titles"
      && cleanSheetWhitespace(record.contentType || record.imageType).toUpperCase() === "QI";
    if (!isCurrentTitleQi) return heldView ? [] : [record];
    const bookKey = normalizeQiCoverageKey(record.bookTitle);
    const count = coverage?.ok && bookKey ? coverage.countsByBookKey.get(bookKey) : undefined;
    const claimed = cleanSheetWhitespace(record.handoffStatus).toLowerCase() === "claimed";
    const held = Number.isFinite(count) && count >= CURRENT_TITLES_QI_TARGET && !claimed;
    if (heldView !== held) return [];
    return [{
      ...record,
      coverageTargetCount: CURRENT_TITLES_QI_TARGET,
      coverageApprovedCount: Number.isFinite(count) ? count : null,
      coverageCountSource: Number.isFinite(count) ? "poetry_please" : (coverage?.ok ? "book_not_in_coverage_feed" : "coverage_unavailable"),
      coverageHold: held,
      coverageHoldReason: held ? `${count}/${CURRENT_TITLES_QI_TARGET} QI in Poetry Please; held from Current Titles` : "",
      statusLabel: held
        ? `Held at ${count}/${CURRENT_TITLES_QI_TARGET} QI · deliberate extra graphic`
        : (!coverage?.ok ? `${record.statusLabel} · QI coverage unavailable; hold inactive`
          : (!Number.isFinite(count) ? `${record.statusLabel} · QI count unverified; hold inactive` : record.statusLabel))
    }];
  });
}
const COVERAGE_NEEDS_CONTENT_TYPES = ["INT", "FPI"];
const COVERAGE_NEEDS_CACHE_TTL_MS = 60_000;
let poetryPleaseCoverageCache = null;
const COVERAGE_NEEDS_EXCLUDED_BOOK_KEYS = new Set([
  "short form contest may 2026",
  "smoke test ledger 1778781334"
]);

function isExcludedCoverageNeedsBook(bookTitle = "") {
  const key = normalizeBookKey(bookTitle);
  return Boolean(key && (
    COVERAGE_NEEDS_EXCLUDED_BOOK_KEYS.has(key)
      || key.startsWith("smoke test ledger ")
  ));
}

function parseOptionalRating(value) {
  if (value === null || value === undefined || value === "") return null;
  const rating = Number(value);
  return Number.isFinite(rating) ? rating : null;
}

function getCoveragePriority(record = {}, bookSummary = {}) {
  const excerptRating = parseOptionalRating(record.excerptRating);
  const poemRating = parseOptionalRating(record.poemRating);
  if (isCoverageReworkRecord(record)) {
    return {
      priorityTier: 0,
      priorityScore: 100000 + Number(bookSummary.remainingActionableNeeded || 0)
    };
  }
  if (excerptRating !== null && poemRating !== null) {
    return {
      priorityTier: 1,
      priorityScore: excerptRating + poemRating
    };
  }
  if (excerptRating !== null) {
    return {
      priorityTier: 2,
      priorityScore: excerptRating
    };
  }
  return {
    priorityTier: 3,
    priorityScore: 0
  };
}

function isCoverageReworkRecord(record = {}) {
  return cleanSheetWhitespace(record.queueView).toLowerCase() === "rework"
    || cleanSheetWhitespace(record.nextAction).toLowerCase() === "rework"
    || cleanSheetWhitespace(record.source || record.sourceSystem).toLowerCase() === "weaver_qc_rework";
}

function getCoverageRequestId(record = {}) {
  return cleanSheetWhitespace(record.graphicsRequestId)
    || buildWeaverGraphicsRequestId({
      recordId: record.recordId,
      author: record.author,
      poemTitle: record.poemTitle,
      bookTitle: record.bookTitle,
      quoteText: record.quoteText || record.text
    });
}

function buildCoverageQueueRecord(record = {}, bookSummary = {}) {
  const priority = getCoveragePriority(record, bookSummary);
  const isRework = isCoverageReworkRecord(record);
  return {
    queueView: "coverage_needs",
    isActionable: true,
    nextAction: isRework ? "rework" : "generate",
    statusLabel: isRework ? "Needs rework" : "Needs coverage",
    bookTitle: cleanSheetWhitespace(record.bookTitle),
    graphicsRequestId: getCoverageRequestId(record),
    excerptId: cleanSheetWhitespace(record.recordId || record.sourceRecordId),
    poemId: cleanSheetWhitespace(record.poemId),
    quoteText: String(record.quoteText || record.text || ""),
    text: String(record.quoteText || record.text || ""),
    author: String(record.author || ""),
    poemTitle: String(record.poemTitle || ""),
    bookKey: bookSummary.bookKey || normalizeBookKey(record.bookTitle),
    approvedCount: bookSummary.approvedCount || 0,
    intCount: bookSummary.intCount ?? null,
    fpiCount: bookSummary.fpiCount ?? null,
    combinedCount: bookSummary.combinedCount ?? null,
    coverageCountSource: bookSummary.coverageCountSource || "weaver_fallback",
    coverageCountsAuthoritative: Boolean(bookSummary.coverageCountsAuthoritative),
    coverageFallbackReason: bookSummary.coverageFallbackReason || "",
    weaverCompletedQiCount: bookSummary.weaverCompletedQiCount || 0,
    pendingQcCount: bookSummary.pendingQcCount || 0,
    inProgressCount: bookSummary.inProgressCount || 0,
    reworkCount: bookSummary.reworkCount || 0,
    target: bookSummary.targetCount || COVERAGE_NEEDS_DEFAULT_TARGET_COUNT,
    targetCount: bookSummary.targetCount || COVERAGE_NEEDS_DEFAULT_TARGET_COUNT,
    remaining: bookSummary.remainingApprovedNeeded || 0,
    complete: Boolean(bookSummary.complete),
    remainingActionableNeeded: bookSummary.remainingActionableNeeded || 0,
    remainingGenerationNeeded: bookSummary.remainingGenerationNeeded || 0,
    actionableReworkCount: bookSummary.actionableReworkCount || 0,
    acceptableContentTypes: [...COVERAGE_NEEDS_CONTENT_TYPES],
    coverageLabel: "INT / FPI coverage",
    queueLabel: "INT / FPI coverage",
    priorityTier: priority.priorityTier,
    priorityScore: priority.priorityScore,
    excerptRating: parseOptionalRating(record.excerptRating),
    poemRating: parseOptionalRating(record.poemRating),
    coverageStatus: isRework ? "rework" : "candidate",
    countsTowardCoverage: false,
    reworkReason: cleanSheetWhitespace(record.reworkReason || record.rejectReason),
    revisionOf: cleanSheetWhitespace(record.revisionOf),
    previousAssetUrl: cleanSheetWhitespace(record.previousAssetUrl || record.assetUrl),
    previousAssetPreviewUrl: cleanSheetWhitespace(record.previousAssetPreviewUrl || record.assetPreviewUrl),
    queueSheetRow: record.queueSheetRow || record.sourceSheetRow || "",
    sourceSheetRow: record.sourceSheetRow || record.queueSheetRow || "",
    recordId: cleanSheetWhitespace(record.recordId),
    source: cleanSheetWhitespace(record.source || "weaver_graphics_queue")
  };
}

function isApprovedCoverageGraphic(record = {}) {
  return normalizeGraphicsQcDecision(record.graphicsQcDecision) === "APPROVE";
}

function isPendingCoverageQcGraphic(record = {}) {
  return !normalizeGraphicsQcDecision(record.graphicsQcDecision);
}

function isCoverageInProgressLedgerState(record = {}) {
  const pigStatus = cleanSheetWhitespace(record.pigStatus || record.ledgerPigStatus).toLowerCase();
  const handoffStatus = cleanSheetWhitespace(record.handoffStatus || record.ledgerHandoffStatus).toLowerCase();
  return ["claimed", "generated", "exported", "uploaded"].includes(pigStatus)
    || ["claimed"].includes(handoffStatus);
}

function normalizeCoverageBookKey(value) {
  return cleanSheetWhitespace(value).toLowerCase();
}

function getCoverageRecordBookKey(record = {}) {
  return normalizeCoverageBookKey(record.bookKey) || normalizeBookKey(record.bookTitle);
}

async function fetchPoetryPleaseIntFpiCoverageCounts() {
  if (poetryPleaseCoverageCache?.expiresAt > Date.now()) {
    return {
      ...poetryPleaseCoverageCache.value,
      source: "poetry_please_cache",
      cached: true
    };
  }
  if (!poetryPleaseApiKey) {
    return {
      countsByBookKey: new Map(),
      ok: false,
      lane: "INT_FPI",
      defaultTarget: COVERAGE_NEEDS_DEFAULT_TARGET_COUNT,
      error: "missing_poetry_please_api_key"
    };
  }
  try {
    const url = new URL(`${poetryPleaseApiUrl.replace(/\/$/, "")}/internal/coverageCounts`);
    url.searchParams.set("lane", "INT_FPI");
    const response = await fetch(url, {
      headers: {
        Accept: "application/json",
        "x-api-key": poetryPleaseApiKey
      },
      signal: AbortSignal.timeout(12000)
    });
    const result = await response.json().catch(() => ({}));
    if (!response.ok || !result.ok) {
      throw new Error(result.error || `coverageCounts failed with ${response.status}`);
    }
    const countsByBookKey = new Map();
    (Array.isArray(result.counts) ? result.counts : []).forEach(entry => {
      const bookKey = normalizeCoverageBookKey(entry.bookKey);
      if (!bookKey) return;
      const intCount = Math.max(0, Number(entry.intCount || 0));
      const fpiCount = Math.max(0, Number(entry.fpiCount || 0));
      const combinedCount = Math.max(0, Number(entry.combinedCount ?? (intCount + fpiCount)));
      const target = Math.max(0, Number(entry.target ?? result.target ?? COVERAGE_NEEDS_DEFAULT_TARGET_COUNT));
      countsByBookKey.set(bookKey, {
        bookKey: cleanSheetWhitespace(entry.bookKey),
        bookTitle: cleanSheetWhitespace(entry.bookTitle),
        intCount,
        fpiCount,
        combinedCount,
        target,
        remaining: Math.max(0, Number(entry.remaining ?? (target - combinedCount))),
        complete: entry.complete === true || combinedCount >= target
      });
    });
    const coverage = {
      countsByBookKey,
      ok: true,
      source: "poetry_please",
      lane: "INT_FPI",
      defaultTarget: Math.max(0, Number(result.target ?? COVERAGE_NEEDS_DEFAULT_TARGET_COUNT)),
      entryCount: countsByBookKey.size,
      snapshotMeta: result.snapshotMeta || null
    };
    poetryPleaseCoverageCache = {
      expiresAt: Date.now() + COVERAGE_NEEDS_CACHE_TTL_MS,
      value: coverage
    };
    return coverage;
  } catch (error) {
    console.warn("[coverage_needs] Poetry Please INT/FPI count fallback:", error.message);
    return {
      countsByBookKey: new Map(),
      ok: false,
      lane: "INT_FPI",
      defaultTarget: COVERAGE_NEEDS_DEFAULT_TARGET_COUNT,
      error: error.message
    };
  }
}

function buildCoverageBookSummaries({ openRecords = [], pendingQcRecords = [], completedRecords = [], reworkRecords = [], ledgerByRequestId = {}, poetryPleaseCoverage = {} } = {}) {
  const byKey = new Map();
  const ensure = record => {
    const title = cleanSheetWhitespace(record?.bookTitle || record);
    const key = typeof record === "string" ? normalizeBookKey(title) : getCoverageRecordBookKey(record);
    if (!key) return null;
    if (isExcludedCoverageNeedsBook(title)) return null;
    if (!byKey.has(key)) {
      byKey.set(key, {
        bookTitle: title,
        bookKey: key,
        targetCount: poetryPleaseCoverage.defaultTarget || COVERAGE_NEEDS_DEFAULT_TARGET_COUNT,
        approvedCount: 0,
        weaverCompletedQiCount: 0,
        pendingQcCount: 0,
        inProgressCount: 0,
        reworkCount: 0,
        candidateCount: 0
      });
    }
    const summary = byKey.get(key);
    summary.bookTitle = choosePreferredBookTitle(summary.bookTitle, title);
    return summary;
  };

  const completedRequestIds = new Set();
  completedRecords.forEach(record => {
    if (!isApprovedCoverageGraphic(record)) return;
    const requestId = getCoverageRequestId(record);
    if (completedRequestIds.has(requestId)) return;
    completedRequestIds.add(requestId);
    const summary = ensure(record);
    if (summary) summary.weaverCompletedQiCount += 1;
  });

  const activeByRequestId = new Map();
  const setActiveState = (record, state, priority) => {
    const requestId = getCoverageRequestId(record);
    const existing = activeByRequestId.get(requestId);
    if (!existing || priority > existing.priority) {
      activeByRequestId.set(requestId, { record, state, priority });
    }
  };
  openRecords.forEach(record => {
    const ledger = ledgerByRequestId[getCoverageRequestId(record)] || {};
    setActiveState(record, isCoverageInProgressLedgerState(ledger) ? "in_progress" : "candidate", 1);
  });
  pendingQcRecords.forEach(record => {
    if (isPendingCoverageQcGraphic(record)) setActiveState(record, "pending_qc", 2);
  });
  reworkRecords.forEach(record => setActiveState(record, "rework", 3));
  activeByRequestId.forEach(({ record, state }) => {
    const summary = ensure(record);
    if (!summary) return;
    if (state === "pending_qc") summary.pendingQcCount += 1;
    else if (state === "in_progress") summary.inProgressCount += 1;
    else if (state === "rework") summary.reworkCount += 1;
    else summary.candidateCount += 1;
  });

  return Array.from(byKey.values()).map(summary => {
    const coverageEntry = poetryPleaseCoverage.countsByBookKey?.get(summary.bookKey);
    const endpointSucceeded = Boolean(poetryPleaseCoverage.ok);
    const hasCanonicalMatch = Boolean(coverageEntry);
    const coverageCountsAuthoritative = endpointSucceeded && hasCanonicalMatch;
    summary.targetCount = coverageEntry?.target || poetryPleaseCoverage.defaultTarget || COVERAGE_NEEDS_DEFAULT_TARGET_COUNT;
    summary.intCount = coverageCountsAuthoritative ? coverageEntry.intCount : null;
    summary.fpiCount = coverageCountsAuthoritative ? coverageEntry.fpiCount : null;
    summary.combinedCount = coverageCountsAuthoritative ? coverageEntry.combinedCount : null;
    summary.approvedCount = coverageCountsAuthoritative
      ? summary.combinedCount
      : summary.weaverCompletedQiCount;
    const remainingApprovedNeeded = coverageCountsAuthoritative
      ? coverageEntry.remaining
      : Math.max(0, summary.targetCount - summary.approvedCount);
    const remainingActionableNeeded = coverageCountsAuthoritative
      ? Math.max(
        0,
        remainingApprovedNeeded - summary.pendingQcCount - summary.inProgressCount
      )
      : 0;
    const actionableReworkCount = Math.min(summary.reworkCount, remainingActionableNeeded);
    const remainingGenerationNeeded = Math.max(0, remainingActionableNeeded - actionableReworkCount);
    const nextAction = actionableReworkCount > 0
      ? "rework"
      : (remainingGenerationNeeded > 0 ? "generate" : "hold");
    return {
      bookTitle: summary.bookTitle,
      bookKey: summary.bookKey,
      target: summary.targetCount,
      targetCount: summary.targetCount,
      approvedCount: summary.approvedCount,
      intCount: summary.intCount,
      fpiCount: summary.fpiCount,
      combinedCount: summary.combinedCount,
      complete: coverageCountsAuthoritative ? Boolean(coverageEntry.complete) : remainingApprovedNeeded === 0,
      acceptableContentTypes: [...COVERAGE_NEEDS_CONTENT_TYPES],
      coverageLabel: "INT / FPI coverage",
      coverageCountSource: coverageCountsAuthoritative ? "poetry_please" : "weaver_completed_int_only_fallback",
      coverageCountsAuthoritative,
      coverageFallbackReason: coverageCountsAuthoritative
        ? ""
        : (endpointSucceeded ? "canonical_book_key_not_found" : (poetryPleaseCoverage.error || "coverage_endpoint_failed")),
      weaverCompletedQiCount: summary.weaverCompletedQiCount,
      pendingQcCount: summary.pendingQcCount,
      inProgressCount: summary.inProgressCount,
      reworkCount: summary.reworkCount,
      actionableReworkCount,
      remaining: remainingApprovedNeeded,
      remainingApprovedNeeded,
      remainingActionableNeeded,
      remainingGenerationNeeded,
      statusLabel: `${summary.approvedCount} approved + ${summary.pendingQcCount} pending / ${summary.targetCount}`,
      nextAction
    };
  }).filter(summary => summary.remainingApprovedNeeded > 0);
}

async function getAllRuntimeHandoffQueueRecords(filter = "all") {
  const records = [];
  let cursor = 0;
  for (let page = 0; page < 10; page += 1) {
    const result = await syncWeaverRuntimeDb("get_handoff_queue", {
      filter,
      limit: 500,
      cursor
    });
    const pageRecords = Array.isArray(result?.records) ? result.records : [];
    records.push(...pageRecords);
    const nextCursor = Number(result?.nextCursor);
    if (!Number.isFinite(nextCursor) || nextCursor <= cursor || pageRecords.length === 0) break;
    cursor = nextCursor;
  }
  return records;
}

async function getCoverageNeedsView(filterMode = "coverage_needs") {
  const [handoffRecords, pendingQcResult, poetryPleaseCoverage] = await Promise.all([
    getAllRuntimeHandoffQueueRecords("all"),
    syncWeaverRuntimeDb("get_pending_graphics_qc", { includeCleanup: false }),
    fetchPoetryPleaseIntFpiCoverageCounts()
  ]);
  const pendingQcRecords = Array.isArray(pendingQcResult?.records) ? pendingQcResult.records : [];
  const reworkRecords = handoffRecords.filter(isCoverageReworkRecord);
  const openRecords = handoffRecords.filter(record => !isCoverageReworkRecord(record));
  const ledgerByRequestId = Object.fromEntries(
    handoffRecords.map(record => [getCoverageRequestId(record), record])
  );
  const books = buildCoverageBookSummaries({
    openRecords,
    pendingQcRecords,
    completedRecords: [],
    reworkRecords,
    ledgerByRequestId,
    poetryPleaseCoverage
  }).sort((left, right) => {
    if (left.nextAction === "rework" && right.nextAction !== "rework") return -1;
    if (left.nextAction !== "rework" && right.nextAction === "rework") return 1;
    return right.remainingActionableNeeded - left.remainingActionableNeeded
      || left.bookTitle.localeCompare(right.bookTitle);
  });
  const bookByKey = Object.fromEntries(books.map(book => [book.bookKey, book]));
  const freshCandidates = openRecords
    .filter(record => {
      const summary = bookByKey[getCoverageRecordBookKey(record)];
      if (!summary || summary.remainingGenerationNeeded <= 0) return false;
      const ledger = ledgerByRequestId[getCoverageRequestId(record)] || {};
      return !isCoverageInProgressLedgerState(ledger);
    })
    .map(record => buildCoverageQueueRecord(record, bookByKey[getCoverageRecordBookKey(record)]))
    .sort((left, right) => left.priorityTier - right.priorityTier
      || right.priorityScore - left.priorityScore
      || Number(left.queueSheetRow || left.sourceSheetRow || 0) - Number(right.queueSheetRow || right.sourceSheetRow || 0));
  const freshSlotsByBookKey = new Map(books.map(book => [book.bookKey, book.remainingGenerationNeeded]));
  const freshRecords = freshCandidates.filter(record => {
    const slots = Number(freshSlotsByBookKey.get(record.bookKey) || 0);
    if (slots <= 0) return false;
    freshSlotsByBookKey.set(record.bookKey, slots - 1);
    return true;
  });
  const reworkSlotsByBookKey = new Map(books.map(book => [book.bookKey, book.actionableReworkCount]));
  const reworkQueueRecords = reworkRecords
    .filter(record => bookByKey[getCoverageRecordBookKey(record)])
    .map(record => buildCoverageQueueRecord(record, bookByKey[getCoverageRecordBookKey(record)]))
    .sort((left, right) => left.priorityTier - right.priorityTier
      || right.priorityScore - left.priorityScore
      || Number(left.queueSheetRow || left.sourceSheetRow || 0) - Number(right.queueSheetRow || right.sourceSheetRow || 0))
    .filter(record => {
      const slots = Number(reworkSlotsByBookKey.get(record.bookKey) || 0);
      if (slots <= 0) return false;
      reworkSlotsByBookKey.set(record.bookKey, slots - 1);
      return true;
    });
  const records = [...reworkQueueRecords, ...freshRecords]
    .sort((left, right) => left.priorityTier - right.priorityTier
      || right.priorityScore - left.priorityScore
      || right.remainingActionableNeeded - left.remainingActionableNeeded
      || Number(left.queueSheetRow || left.sourceSheetRow || 0) - Number(right.queueSheetRow || right.sourceSheetRow || 0)
      || cleanSheetWhitespace(left.graphicsRequestId).localeCompare(cleanSheetWhitespace(right.graphicsRequestId)));

  return {
    ok: true,
    filter: "coverage_needs",
    poetryPleaseCoverage: {
      ok: Boolean(poetryPleaseCoverage.ok),
      source: poetryPleaseCoverage.source || "weaver_fallback",
      lane: "INT_FPI",
      label: "INT / FPI coverage",
      target: poetryPleaseCoverage.defaultTarget || COVERAGE_NEEDS_DEFAULT_TARGET_COUNT,
      entryCount: poetryPleaseCoverage.entryCount || 0,
      cached: Boolean(poetryPleaseCoverage.cached),
      fallbackActive: !poetryPleaseCoverage.ok || books.some(book => !book.coverageCountsAuthoritative),
      fallbackBookCount: books.filter(book => !book.coverageCountsAuthoritative).length,
      error: poetryPleaseCoverage.error || "",
      snapshotMeta: poetryPleaseCoverage.snapshotMeta || null
    },
    books,
    records
  };
}

function summarizePigCompletionsByRequest(rows = []) {
  const byRequestId = new Map();

  rows.forEach((row, index) => {
    const completion = buildPigQcRecordFromSheetRow(row, index);
    if (!completion) return;
    const requestId = cleanSheetWhitespace(completion.graphicsRequestId);
    if (!requestId) return;

    if (!byRequestId.has(requestId)) {
      byRequestId.set(requestId, {
        count: 0,
        latestCompletedAt: "",
        latestAssetUrl: "",
        latestAssetPreviewUrl: "",
        latestCompletionId: ""
      });
    }

    const summary = byRequestId.get(requestId);
    summary.count += 1;
    const completedAt = cleanSheetWhitespace(completion.completedAt);
    if (!summary.latestCompletedAt || (completedAt && completedAt > summary.latestCompletedAt)) {
      summary.latestCompletedAt = completedAt;
      summary.latestAssetUrl = cleanSheetWhitespace(completion.assetLinkUrl);
      summary.latestAssetPreviewUrl = cleanSheetWhitespace(completion.assetPreviewUrl);
      summary.latestCompletionId = cleanSheetWhitespace(completion.pigCompletionId);
    }
  });

  return byRequestId;
}

function buildPigGraphicsRequestSummary(group) {
  const excerpts = group.records.map(record => ({
    queueSheetRow: record.queueSheetRow,
    recordId: record.recordId,
    poemTitle: record.poemTitle,
    author: record.author,
    quoteText: record.quoteText,
    notes: record.notes,
    rejectReason: record.rejectReason || "",
    metadataIssue: record.metadataIssue || "",
    aestheticIssue: record.aestheticIssue || "",
    qcNote: record.qcNote || ""
  }));

  return {
    graphicsRequestId: group.graphicsRequestId,
    bookTitle: group.bookTitle,
    poemTitle: group.poemTitle,
    author: group.author,
    excerptCount: group.records.length,
    queueRowCount: group.records.length,
    queueSheetRows: group.records.map(record => record.queueSheetRow).filter(Boolean),
    requestStatus: group.requestStatus,
    completionCount: group.completionCount,
    latestCompletedAt: group.latestCompletedAt,
    assetUrl: group.assetUrl,
    assetPreviewUrl: group.assetPreviewUrl,
    latestCompletionId: group.latestCompletionId,
    rejectReason: group.rejectReason || "",
    metadataIssue: group.metadataIssue || "",
    aestheticIssue: group.aestheticIssue || "",
    qcNote: group.qcNote || "",
    sourceRequestId: group.sourceRequestId || "",
    sourceCompletionId: group.sourceCompletionId || "",
    source: "weaver_graphics_queue",
    excerpts
  };
}

async function getPigGraphicsRequestSummaries(filterMode = "all", bookTitle = "") {
  const [records, completionRows] = await Promise.all([
    getPigGraphicsRequests(filterMode),
    readPigCompletedGraphicsRows()
  ]);
  const completionSummaryByRequestId = summarizePigCompletionsByRequest(completionRows);
  const requestedKey = normalizeBookKey(bookTitle);
  const grouped = new Map();

  records.forEach(record => {
    if (requestedKey && normalizeBookKey(record.bookTitle) !== requestedKey) {
      return;
    }

    const requestId = cleanSheetWhitespace(record.graphicsRequestId);
    if (!requestId) return;

    if (!grouped.has(requestId)) {
      grouped.set(requestId, {
        graphicsRequestId: requestId,
        bookTitle: record.bookTitle,
        poemTitle: record.poemTitle,
        author: record.author,
        rejectReason: record.rejectReason || "",
        metadataIssue: record.metadataIssue || "",
        aestheticIssue: record.aestheticIssue || "",
        qcNote: record.qcNote || "",
        sourceRequestId: record.sourceRequestId || "",
        sourceCompletionId: record.sourceCompletionId || "",
        records: []
      });
    }

    const group = grouped.get(requestId);
    group.bookTitle = choosePreferredBookTitle(group.bookTitle, record.bookTitle);
    group.rejectReason = group.rejectReason || record.rejectReason || "";
    group.metadataIssue = group.metadataIssue || record.metadataIssue || "";
    group.aestheticIssue = group.aestheticIssue || record.aestheticIssue || "";
    group.qcNote = group.qcNote || record.qcNote || "";
    group.sourceRequestId = group.sourceRequestId || record.sourceRequestId || "";
    group.sourceCompletionId = group.sourceCompletionId || record.sourceCompletionId || "";
    group.records.push(record);
  });

  return Array.from(grouped.values())
    .map(group => {
      const completion = completionSummaryByRequestId.get(group.graphicsRequestId);
      return buildPigGraphicsRequestSummary({
        ...group,
        requestStatus: group.records.some(record => cleanSheetWhitespace(record.source).toLowerCase() === "weaver_qc_rework")
          ? "rework_requested"
          : (completion ? "completed_returned" : "open"),
        completionCount: completion?.count || 0,
        latestCompletedAt: completion?.latestCompletedAt || "",
        assetUrl: completion?.latestAssetUrl || "",
        assetPreviewUrl: completion?.latestAssetPreviewUrl || "",
        latestCompletionId: completion?.latestCompletionId || ""
      });
    })
    .sort((left, right) => left.bookTitle.localeCompare(right.bookTitle) || left.poemTitle.localeCompare(right.poemTitle));
}

async function getGraphicsBooksFromSheets(mode) {
  const resolvedMode = cleanSheetWhitespace(mode).toLowerCase() || "queue";
  let books = [];

  if (resolvedMode === "qc") {
    const pendingRecords = await getPendingGraphicsQcRecords({ includeCleanup: false });
    books = summarizeBooks(pendingRecords.map(record => ({ bookTitle: record.bookTitle })));
  } else if (resolvedMode === "cleanup") {
    const pendingRecords = await getPendingGraphicsQcRecords({ includeCleanup: true });
    books = summarizeBooks(pendingRecords.map(record => ({ bookTitle: record.bookTitle })));
  } else if (resolvedMode === "mismatch") {
    const mismatchRecords = await getPigMismatchRecords("all");
    books = summarizeBooks(mismatchRecords.map(record => ({ bookTitle: record.bookTitle })));
  } else if (resolvedMode === "handoff") {
    const handoffRecords = await getPoetryPleaseHandoffRecords();
    books = summarizeBooks(handoffRecords.map(record => ({ bookTitle: record.bookTitle })));
  } else if (resolvedMode === "handoff_retry") {
    const failedHandoffRecords = await getFailedPoetryPleaseHandoffRecords();
    books = summarizeBooks(failedHandoffRecords.map(record => ({ bookTitle: record.bookTitle })));
  } else if (resolvedMode === "rework") {
    const reworkRecords = await getManualGraphicsReworkCandidates();
    books = summarizeBooks(reworkRecords.map(record => ({ bookTitle: record.bookTitle })));
  } else if (resolvedMode === "coverage") {
    const rows = await getSourceSheetValuesCached();
    books = summarizeBooks(rows
      .map(row => buildCoverageRecordFromSourceRow(row))
      .filter(Boolean)
      .map(record => ({ bookTitle: record.bookTitle })));
  } else {
    const openRequests = await getPigGraphicsRequests("all");
    books = summarizeBooks(openRequests.map(record => ({ bookTitle: record.bookTitle })));
  }

  return {
    ok: true,
    version: `${appVersion}-service-account`,
    mode: resolvedMode,
    books
  };
}

function buildCoverageRecordFromSourceRow(row) {
  const config = SHEET_SOURCE_CONFIG.columnMap;
  const bookTitle = cleanSheetWhitespace(
    row[config.correctedBookTitle - 1]
    || row[config.validationCanonicalBook - 1]
    || row[config.bookTitle - 1]
    || row[7]
    || row[13]
  );
  const excerptText = String(
    row[config.correctedExcerpt - 1]
    || row[config.excerpt - 1]
    || row[6]
    || row[12]
    || ""
  ).trim();
  if (!bookTitle || !excerptText || isSheetYes(row[config.exclude - 1])) {
    return null;
  }

  return {
    timestamp: cleanSheetWhitespace(row[0]),
    email: cleanSheetWhitespace(row[1]).toLowerCase(),
    author: resolveGraphicsAuthor(
      row[config.correctedAuthor - 1]
      || row[config.validationCanonicalAuthor - 1]
      || row[config.author - 1]
      || row[3]
      || row[9]
      || "",
      bookTitle
    ),
    poemTitle: cleanSheetWhitespace(
      row[config.correctedTitle - 1]
      || row[config.validationMatchedPoemTitle - 1]
      || row[config.title - 1]
      || row[5]
      || row[11]
    ),
    bookTitle,
    excerptText
  };
}

async function getBookCoverageFromSheets(bookTitle) {
  const requestedKey = normalizeBookKey(bookTitle);
  const rows = (await getSourceSheetValuesCached())
    .map(row => buildCoverageRecordFromSourceRow(row))
    .filter(record => record && normalizeBookKey(record.bookTitle) === requestedKey);

  const preferredBookTitle = rows.reduce(
    (current, record) => choosePreferredBookTitle(current, record.bookTitle),
    cleanSheetWhitespace(bookTitle)
  );

  let catalogPoems = [];
  try {
    const catalogResult = await getExcerptGatheringPoemsForBook(preferredBookTitle);
    catalogPoems = Array.isArray(catalogResult?.poems) ? catalogResult.poems : [];
  } catch (_error) {
    catalogPoems = [];
  }

  const poemStats = new Map();
  const contributorStats = new Map();

  rows.forEach(record => {
    const poemKey = normalizeBookKey(record.poemTitle || "__untitled__");
    if (!poemStats.has(poemKey)) {
      poemStats.set(poemKey, {
        poemTitle: record.poemTitle || "Untitled poem",
        excerptCount: 0,
        totalWords: 0,
        contributors: new Set()
      });
    }
    const poem = poemStats.get(poemKey);
    poem.excerptCount += 1;
    poem.totalWords += String(record.excerptText || "").trim().split(/\s+/).filter(Boolean).length;
    if (record.email) poem.contributors.add(record.email);

    const contributorKey = record.email || "__unknown__";
    if (!contributorStats.has(contributorKey)) {
      contributorStats.set(contributorKey, {
        email: record.email || "Unknown",
        excerptCount: 0,
        poems: new Set(),
        totalWords: 0,
        firstTimestamp: "",
        lastTimestamp: ""
      });
    }
    const contributor = contributorStats.get(contributorKey);
    contributor.excerptCount += 1;
    contributor.totalWords += String(record.excerptText || "").trim().split(/\s+/).filter(Boolean).length;
    contributor.poems.add(record.poemTitle || "Untitled poem");
    if (record.timestamp && (!contributor.firstTimestamp || record.timestamp < contributor.firstTimestamp)) {
      contributor.firstTimestamp = record.timestamp;
    }
    if (record.timestamp && (!contributor.lastTimestamp || record.timestamp > contributor.lastTimestamp)) {
      contributor.lastTimestamp = record.timestamp;
    }
  });

  const catalogTitles = catalogPoems
    .map(poem => cleanSheetWhitespace(poem.title))
    .filter(Boolean);
  const coveredCatalogKeys = new Set(Array.from(poemStats.values()).map(poem => normalizeBookKey(poem.poemTitle)));
  const missingPoems = catalogTitles.filter(title => !coveredCatalogKeys.has(normalizeBookKey(title)));

  return {
    ok: true,
    version: `${appVersion}-service-account`,
    bookTitle: preferredBookTitle,
    summary: {
      totalExcerpts: rows.length,
      totalCatalogPoems: catalogTitles.length,
      poemsWithExcerpts: poemStats.size,
      poemsWithoutExcerpts: missingPoems.length,
      contributors: contributorStats.size
    },
    topPoems: Array.from(poemStats.values())
      .map(poem => ({
        poemTitle: poem.poemTitle,
        excerptCount: poem.excerptCount,
        contributorCount: poem.contributors.size,
        averageWords: poem.excerptCount ? Math.round(poem.totalWords / poem.excerptCount) : 0
      }))
      .sort((left, right) => right.excerptCount - left.excerptCount || left.poemTitle.localeCompare(right.poemTitle))
      .slice(0, 12),
    missingPoems: missingPoems.slice(0, 30),
    contributors: Array.from(contributorStats.values())
      .map(person => ({
        email: person.email,
        excerptCount: person.excerptCount,
        uniquePoems: person.poems.size,
        averageWords: person.excerptCount ? Math.round(person.totalWords / person.excerptCount) : 0,
        firstTimestamp: person.firstTimestamp,
        lastTimestamp: person.lastTimestamp
      }))
      .sort((left, right) => right.excerptCount - left.excerptCount || left.email.localeCompare(right.email))
  };
}

async function getGraphicsRecordsForBookFromSheets(bookTitle, mode) {
  const qcSweepBatchSize = 5;
  const requestedKey = normalizeBookKey(bookTitle);
  const resolvedMode = cleanSheetWhitespace(mode).toLowerCase() || "queue";
  const isQcSweep = ["qc", "cleanup"].includes(resolvedMode) && cleanSheetWhitespace(bookTitle) === "__qc_sweep__";
  let preferredBookTitle = cleanSheetWhitespace(bookTitle);
  let records = [];

  if (resolvedMode === "coverage") {
    const coverage = await getBookCoverageFromSheets(bookTitle);
    return {
      ok: true,
      version: coverage.version,
      mode: resolvedMode,
      bookTitle: coverage.bookTitle,
      records: [],
      coverage
    };
  }

  if (resolvedMode === "qc") {
    records = await getPendingGraphicsQcRecords({ includeCleanup: false });
    if (isQcSweep) {
      records = records
        .slice()
        .sort((left, right) => {
          const leftTime = Date.parse(left.completedAt || left.graphicsQcUpdatedAt || "") || 0;
          const rightTime = Date.parse(right.completedAt || right.graphicsQcUpdatedAt || "") || 0;
          if (leftTime !== rightTime) {
            return leftTime - rightTime;
          }
          return Number(left.sheetRow || 0) - Number(right.sheetRow || 0);
        })
        .slice(0, qcSweepBatchSize);
      preferredBookTitle = "QC Sweep";
    } else {
      records = records.filter(record => normalizeBookKey(record.bookTitle) === requestedKey);
    }
  } else if (resolvedMode === "cleanup") {
    records = await getPendingGraphicsQcRecords({ includeCleanup: true });
    if (isQcSweep) {
      records = records
        .slice()
        .sort((left, right) => {
          const leftTime = Date.parse(left.completedAt || left.graphicsQcUpdatedAt || "") || 0;
          const rightTime = Date.parse(right.completedAt || right.graphicsQcUpdatedAt || "") || 0;
          if (leftTime !== rightTime) {
            return leftTime - rightTime;
          }
          return Number(left.sheetRow || 0) - Number(right.sheetRow || 0);
        })
        .slice(0, qcSweepBatchSize);
      preferredBookTitle = "QC Sweep";
    } else {
      records = records.filter(record => normalizeBookKey(record.bookTitle) === requestedKey);
    }
  } else if (resolvedMode === "mismatch") {
    records = (await getPigMismatchRecords("all"))
      .filter(record => normalizeBookKey(record.bookTitle) === requestedKey);
  } else if (resolvedMode === "handoff") {
    records = await getPoetryPleaseHandoffRecords(bookTitle);
  } else if (resolvedMode === "handoff_retry") {
    records = await getFailedPoetryPleaseHandoffRecords(bookTitle);
  } else if (resolvedMode === "rework") {
    records = await getManualGraphicsReworkCandidates(bookTitle);
  } else {
    records = (await getPigGraphicsRequests("all"))
      .filter(record => normalizeBookKey(record.bookTitle) === requestedKey);
  }

  if (["qc", "cleanup"].includes(resolvedMode)) {
    // Recheck quarantined sidecars against their exact persisted completion.
    // This refreshes the read model only; it does not save a QC decision.
    for (let offset = 0; offset < records.length; offset += 4) {
      const refreshed = await Promise.all(records.slice(offset, offset + 4).map(refreshEditableProjectForQc));
      records.splice(offset, refreshed.length, ...refreshed);
    }
  }

  preferredBookTitle = records.reduce(
    (current, record) => choosePreferredBookTitle(current, record.bookTitle),
    preferredBookTitle
  );

  return {
    ok: true,
    version: `${appVersion}-service-account`,
    mode: resolvedMode,
    bookTitle: preferredBookTitle,
    records
  };
}

async function upsertPigCompletedGraphics(completions) {
  if (!Array.isArray(completions) || !completions.length) {
    return { ok: false, error: "No completed graphics provided." };
  }

  const validatedCompletions = [];
  const editableProjectValidationWarnings = [];
  for (const completion of completions) {
    assertPigCompletionFileAsset(completion);
    try {
      validatedCompletions.push(await validateCompletionEditableProjectIdentity(completion));
    } catch (error) {
      const hasPngCompletion = Boolean(
        cleanSheetWhitespace(completion.assetUrl || completion.assetFileId || completion.driveFileId)
      );
      if (!hasPngCompletion) {
        throw error;
      }
      const warning = editableProjectValidationWarning(error, completion);
      editableProjectValidationWarnings.push(warning);
      validatedCompletions.push({
        ...completion,
        candidatePigProjectId: cleanSheetWhitespace(completion.pigProjectId),
        candidateEditableProjectFileId: cleanSheetWhitespace(
          completion.editableProjectFileId || completion.projectFileId
        ),
        candidateEditableProjectUrl: cleanSheetWhitespace(completion.editableProjectUrl),
        pigProjectId: "",
        editableProjectFileId: "",
        editableProjectUrl: "",
        editableProjectAvailable: false,
        editableProjectValidationStatus: warning.httpStatus ? "drive_inaccessible" : "identity_conflict",
        editableProjectValidationError: warning
      });
    }
  }

  const rows = await readPigCompletedGraphicsRows();
  const existingById = new Map();
  rows.forEach((row, index) => {
    const completionId = cleanSheetWhitespace(row[PIG_COMPLETION_COLUMNS.completionId - 1]);
    if (!completionId) return;
    existingById.set(completionId, { row, rowNumber: index + 2 });
  });

  const updates = [];
  const appendRows = [];

  validatedCompletions.forEach(completion => {
    const completionId = buildPigCompletionId(completion);
    const existing = existingById.get(completionId);
    const rowValues = buildPigCompletionRowValues({ ...completion, completionId }, existing?.row || []);
    if (existing) {
      updates.push({
        range: `'${pigCompletedGraphicsSheetName.replace(/'/g, "''")}'!A${existing.rowNumber}:U${existing.rowNumber}`,
        values: [rowValues]
      });
      return;
    }
    appendRows.push(rowValues);
  });

  let runtimeDb = { ok: false, skipped: true };
  try {
    runtimeDb = await syncWeaverRuntimeDb("upsert_completions", { completions: validatedCompletions });
  } catch (error) {
    runtimeDb = { ok: false, error: error.message };
  }
  if (!runtimeDb?.ok) {
    throw new Error(runtimeDb?.error || "Runtime DB ledger write failed.");
  }

  const sheetSync = { ok: true, wroteUpdates: updates.length, wroteAppends: appendRows.length };
  try {
    if (updates.length) {
      await batchUpdateSheetValuesServer(updates);
    }
    if (appendRows.length) {
      await appendSheetValuesServer(`'${pigCompletedGraphicsSheetName.replace(/'/g, "''")}'!A:U`, appendRows);
    }
  } catch (error) {
    sheetSync.ok = false;
    sheetSync.error = error.message;
  }

  const repairStatusSync = [];
  for (const repairReturn of (runtimeDb.repairReturns || [])) {
    try {
      repairStatusSync.push(await returnRepairToPoetryPlease(repairReturn));
    } catch (error) {
      repairStatusSync.push({
        repairRequestId: cleanSheetWhitespace(repairReturn.repairRequestId),
        ok: false,
        httpStatus: Number(error?.responseStatus || 0),
        error: error.message
      });
    }
  }

  return {
    ok: true,
    version: `${appVersion}-service-account`,
    savedCount: completions.length,
    editableProjectValidationWarnings,
    runtimeDb,
    sheetSync,
    repairStatusSync
  };
}

function buildReviewWriteRanges(update) {
  const sourceRow = parseInt(update?.sourceRow, 10);
  if (!sourceRow || sourceRow < SHEET_SOURCE_CONFIG.startRow) {
    return [];
  }

  const reviewDecision = normalizeReviewDecisionValue(update.reviewDecision || update.approval);
  if (!reviewDecision) {
    return [];
  }
  const needsCorrection = reviewDecision === "NEEDS_CORRECTION";
  const useForQi = reviewDecision === "ACCEPT" && isTruthyParam(update.useForQi || update.graphicsQi);
  const useForInt = reviewDecision === "ACCEPT" && isTruthyParam(update.useForInt || update.photos);
  const correctedAuthor = String(update.correctedAuthor || "").trim();
  const correctedTitle = String(update.correctedTitle || "").trim();
  const correctedBookTitle = String(update.correctedBookTitle || "").trim();
  const correctedExcerpt = String(update.correctedExcerpt || "");
  const hasDuplicateGroupId = Object.prototype.hasOwnProperty.call(update || {}, "duplicateGroupId");
  const duplicateGroupId = hasDuplicateGroupId ? String(update.duplicateGroupId || "").trim() : "";
  const correctionNote = needsCorrection || duplicateGroupId.startsWith("queue-exact:")
    ? String(update.correctionNote || "").trim()
    : "";
  const hasExcluded = Object.prototype.hasOwnProperty.call(update || {}, "excluded");

  const writes = [
    { column: SHEET_SOURCE_CONFIG.columnMap.approved, value: useForQi ? "Y" : "N" },
    { column: SHEET_SOURCE_CONFIG.columnMap.statusIndicator, value: needsCorrection ? "NEEDS_CORRECTION" : "" },
    { column: SHEET_SOURCE_CONFIG.columnMap.correctionNote, value: correctionNote },
    { column: SHEET_SOURCE_CONFIG.columnMap.excerptReviewDecision, value: reviewDecision === "RETURN_TO_REVIEW" ? "" : reviewDecision },
    { column: SHEET_SOURCE_CONFIG.columnMap.useForInt, value: useForInt ? "Y" : "" },
    { column: SHEET_SOURCE_CONFIG.columnMap.correctedAuthor, value: correctedAuthor },
    { column: SHEET_SOURCE_CONFIG.columnMap.correctedTitle, value: correctedTitle },
    { column: SHEET_SOURCE_CONFIG.columnMap.correctedBookTitle, value: correctedBookTitle },
    { column: SHEET_SOURCE_CONFIG.columnMap.correctedExcerpt, value: correctedExcerpt }
  ];

  if (hasDuplicateGroupId) {
    writes.push({
      column: SHEET_SOURCE_CONFIG.columnMap.duplicateGroupId,
      value: duplicateGroupId
    });
  }
  if (hasExcluded) {
    writes.push({
      column: SHEET_SOURCE_CONFIG.columnMap.exclude,
      value: isTruthyParam(update.excluded) ? "Y" : ""
    });
  }

  return writes.map(write => ({
    range: `'${sourceSheetName.replace(/'/g, "''")}'!${toA1Column(write.column)}${sourceRow}`,
    values: [[write.value]]
  }));
}

async function saveReviewsToSheets(updates) {
  const validUpdates = Array.isArray(updates) ? updates : [];
  if (!validUpdates.length) {
    return { ok: false, error: "No updates provided." };
  }
  validateReviewBatchTargets(validUpdates);
  const enrichedUpdates = await Promise.all(validUpdates.map(enrichAcceptedExcerptUpdate));
  const requests = enrichedUpdates.flatMap(buildReviewWriteRanges);
  const runtimeRecords = enrichedUpdates.map(update => buildExcerptRuntimeRecord(update, { sourceRow: update.sourceRow }));
  await batchUpdateSheetValuesServer(requests);
  await verifySavedReviewUpdates(enrichedUpdates);
  const runtimeDb = await shadowExcerptRecordsToRuntime(runtimeRecords);
  const excerptHandoffs = runtimeDb?.ok
    ? await syncAcceptedExcerptHandoffs(enrichedUpdates, {alreadyEnriched:true})
    : { ok: false, error: "Source-sheet decisions saved, but the source ledger did not synchronize. Delivery was not queued; reconcile the saved sources before retrying." };
  return {
    ok: true,
    version: `${appVersion}-service-account`,
    savedCount: validUpdates.length,
    runtimeDb,
    excerptHandoffs
  };
}

async function saveSingleReviewToSheets(update) {
  validateReviewBatchTargets([update]);
  const enrichedUpdate = await enrichAcceptedExcerptUpdate(update);
  const requests = buildReviewWriteRanges(enrichedUpdate);
  const runtimeRecord = buildExcerptRuntimeRecord(enrichedUpdate, { sourceRow: enrichedUpdate.sourceRow });
  await batchUpdateSheetValuesServer(requests);
  await verifySavedReviewUpdates([enrichedUpdate]);
  const runtimeDb = await shadowExcerptRecordsToRuntime([runtimeRecord]);
  const excerptHandoffs = runtimeDb?.ok
    ? await syncAcceptedExcerptHandoffs([enrichedUpdate], {alreadyEnriched:true})
    : { ok: false, error: "Source-sheet decision saved, but the source ledger did not synchronize. Delivery was not queued; reconcile the saved source before retrying." };
  return {
    ok: true,
    version: `${appVersion}-service-account`,
    sourceRow: parseInt(update.sourceRow, 10) || 0,
    recordId: String(update.recordId || ""),
    runtimeDb,
    excerptHandoffs
  };
}

async function verifySavedReviewUpdates(updates) {
  await Promise.all(updates.map(async update => {
    const values = await fetchSheetValuesServer(
      `'${sourceSheetName.replace(/'/g, "''")}'!A${update.sourceRow}:BK${update.sourceRow}`
    );
    const row = values?.[0];
    const identity = row && [24, 25, 26, 27, 28].map(index => String(row[index] || ""));
    if (!row || JSON.stringify(identity) !== JSON.stringify(update.sourceIdentityBeforeSave)) {
      throw new Error("The source identity changed during save. Some decisions may already be saved; delivery was not queued. Refresh and reconcile before submitting again.");
    }
    for (const write of buildReviewWriteRanges(update)) {
      const letters = write.range.match(/!([A-Z]+)\d+$/)?.[1];
      const column = Array.from(letters || "").reduce((n, letter) => n * 26 + letter.charCodeAt(0) - 64, 0);
      if (!column || String(row[column - 1] ?? "") !== String(write.values[0][0] ?? "")) {
        throw new Error("The saved review values could not be verified. Some decisions may already be saved; delivery was not queued. Refresh and reconcile before submitting again.");
      }
    }
  }));
}

function validateReviewBatchTargets(updates) {
  const rows = new Set(), ids = new Set();
  for (const update of updates) {
    const row = Number(update?.sourceRow);
    const id = cleanSheetWhitespace(update?.recordId);
    if (!Number.isSafeInteger(row) || row < SHEET_SOURCE_CONFIG.startRow
        || !normalizeReviewDecisionValue(update?.reviewDecision || update?.approval)) {
      throw new Error("Invalid review target or decision. Refresh the queue before submitting; no decisions were written.");
    }
    if (normalizeReviewDecisionValue(update.reviewDecision || update.approval) === "NEEDS_CORRECTION"
        && !cleanSheetWhitespace(update.correctionNote)) {
      throw new Error("Needs correction requires a correction note. No decisions were written.");
    }
    if (rows.has(row) || id && ids.has(id)) {
      throw new Error("A review source occurs more than once in this batch; no decisions were written.");
    }
    rows.add(row);
    if (id) ids.add(id);
  }
}

function verifyReviewSourceIdentity(update, row, record) {
  if (isTruthyParam(row[SHEET_SOURCE_CONFIG.columnMap.exclude - 1])) {
    throw new Error("This source is excluded from review. Refresh the queue; no decisions were written.");
  }
  const expectedId = cleanSheetWhitespace(update.recordId);
  const actualId = cleanSheetWhitespace(row[SHEET_SOURCE_CONFIG.columnMap.recordId - 1]);
  if (actualId) {
    if (!expectedId || expectedId !== actualId) {
      throw new Error("The review row now belongs to a different source. Refresh the queue; no decisions were written.");
    }
  }
  // Older rows have no durable ID. Their displayed source content must still
  // match; a row number alone cannot identify the excerpt after a sheet sort.
  const snapshot = update.expectedSource;
  const currentDecision = normalizeReviewDecisionValue(getSheetExcerptReviewDecision(row));
  if (normalizeReviewDecisionValue(update.reviewDecision || update.approval) === "RETURN_TO_REVIEW"
      && currentDecision !== "NEEDS_CORRECTION") {
    throw new Error("Only a current correction record can return to review. Refresh the queue; no decisions were written.");
  }
  if (snapshot && Object.prototype.hasOwnProperty.call(snapshot, "reviewDecision")
      && currentDecision !== normalizeReviewDecisionValue(snapshot.reviewDecision)
      && currentDecision !== normalizeReviewDecisionValue(update.reviewDecision || update.approval)) {
    throw new Error("Another decision was saved for this source. Refresh the queue; no decisions were written.");
  }
  const normalized = value => String(value || "").replace(/\r\n/g, "\n").trim();
  if (!actualId && (expectedId && expectedId !== `weaver:row-${update.sourceRow}` || !snapshot)
      || snapshot && (!normalized(snapshot.excerptText)
      || ["author", "title", "bookTitle", "excerptText"].some(key =>
        !Object.prototype.hasOwnProperty.call(snapshot, key)
        || normalized(snapshot[key]) !== normalized(record[key])))) {
    throw new Error("The displayed review source changed or needs a fresh load. Refresh the queue; no decisions were written.");
  }
}

async function enrichAcceptedExcerptUpdate(update) {
  const normalized = update && typeof update === "object" ? { ...update } : {};
  const sourceRow = parseInt(normalized?.sourceRow, 10);
  if (!sourceRow || sourceRow < SHEET_SOURCE_CONFIG.startRow) {
    return normalized;
  }
  // Save paths must load publishing metadata themselves, including after a cold start.
  await getPublishingBooksByKey();
  const range = `'${sourceSheetName.replace(/'/g, "''")}'!A${sourceRow}:BM${sourceRow}`;
  const values = await fetchSheetValuesServer(range);
  const row = Array.isArray(values) ? values[0] : null;
  if (!row) {
    throw new Error("The review source is no longer available. Refresh the queue; no decisions were written.");
  }
  const noteMeta = parseIntakeMetadataFromNotes(row[8] || "");
  const canonicalBookAuthorMap = await getCanonicalGraphicsBookAuthorMap().catch(() => new Map());
  const index = sourceRow - SHEET_SOURCE_CONFIG.startRow;
  const record = buildPendingRecordFromSheetRow(row, index, canonicalBookAuthorMap)
    || buildCorrectionRecordFromSheetRow(row, index, canonicalBookAuthorMap) || {
    sourceRow,
    recordId: (row[SHEET_SOURCE_CONFIG.columnMap.recordId - 1] || "").toString(),
    author: resolveGraphicsAuthor(row[SHEET_SOURCE_CONFIG.columnMap.author - 1] || "", cleanSheetWhitespace(row[SHEET_SOURCE_CONFIG.columnMap.bookTitle - 1] || ""), canonicalBookAuthorMap),
    title: (row[SHEET_SOURCE_CONFIG.columnMap.title - 1] || "").toString(),
    bookTitle: cleanSheetWhitespace(row[SHEET_SOURCE_CONFIG.columnMap.bookTitle - 1] || ""),
    excerptText: (row[SHEET_SOURCE_CONFIG.columnMap.excerpt - 1] || "").toString()
  };

  verifyReviewSourceIdentity(normalized, row, record);
  // Used only for the immediate readback, never stored in the source payload.
  Object.defineProperty(normalized, "sourceIdentityBeforeSave", {
    value: [24, 25, 26, 27, 28].map(index => String(row[index] || "")), enumerable: false
  });
  if (normalizeReviewDecisionValue(normalized.reviewDecision || normalized.approval) !== "ACCEPT") {
    normalized.useForQi = normalized.graphicsQi = false;
    normalized.useForInt = normalized.photos = false;
  }

  normalized.recordId = cleanSheetWhitespace(normalized.recordId) || record.recordId || "";
  normalized.intakeMode = cleanSheetWhitespace(row[2]).toLowerCase() === "add a quote from a video" ? "video" : "book";
  normalized.mode = normalized.intakeMode;
  normalized.email = normalized.submittedBy = cleanSheetWhitespace(row[1]);
  for (const field of ["correctedAuthor", "correctedTitle", "correctedBookTitle", "correctedExcerpt"]) {
    if (!Object.prototype.hasOwnProperty.call(normalized, field)) normalized[field] = record[field] || "";
  }
  normalized.author = record.rawAuthor ?? record.author ?? "";
  normalized.title = normalized.poemTitle = record.rawTitle ?? record.title ?? "";
  normalized.bookTitle = record.rawBookTitle ?? record.bookTitle ?? "";
  normalized.excerptText = record.rawExcerptText ?? record.excerptText ?? "";
  normalized.poemKey = cleanSheetWhitespace(row[SHEET_SOURCE_CONFIG.columnMap.poemKey - 1]);
  normalized.contentType = normalizeExcerptContentType(normalized.contentType || noteMeta.contentType || record.contentType || "EXC");
  const effectiveBook = cleanSheetWhitespace(normalized.correctedBookTitle) || normalized.bookTitle;
  const originalBook = Object.prototype.hasOwnProperty.call(record, "rawBookTitle")
    ? cleanSheetWhitespace(record.rawBookTitle) : normalized.bookTitle;
  const bookChanged = effectiveBook !== originalBook;
  const bookMeta = resolvePublishingBookMeta(effectiveBook, effectiveBook);
  normalized.bookShortener = (bookChanged ? "" : cleanSheetWhitespace(normalized.bookShortener) || noteMeta.bookShortener || cleanSheetWhitespace(record.bookShortener)) || cleanSheetWhitespace(bookMeta?.bookShortener);
  normalized.releaseCatalog = (bookChanged ? "" : cleanSheetWhitespace(normalized.releaseCatalog) || noteMeta.releaseCatalog || cleanSheetWhitespace(record.releaseCatalog)) || cleanSheetWhitespace(bookMeta?.releaseCatalog);
  normalized.socialMediaHandle = cleanSheetWhitespace(normalized.socialMediaHandle || normalized.instagramHandle || normalized.igHandle)
    || noteMeta.socialMediaHandle
    || cleanSheetWhitespace(record.socialMediaHandle)
    || "";
  normalized.sourceEvent = cleanSheetWhitespace(normalized.sourceEvent) || noteMeta.sourceEvent || cleanSheetWhitespace(record.sourceEvent);
  normalized.sourceVideoUrl = cleanSheetWhitespace(normalized.sourceVideoUrl) || noteMeta.sourceVideoUrl || cleanSheetWhitespace(record.sourceVideoUrl);
  normalized.sourceVideoFileId = cleanSheetWhitespace(normalized.sourceVideoFileId) || extractGoogleDriveFileId(normalized.sourceVideoUrl);
  normalized.curationRating = normalizeCurationRating(normalized.curationRating || noteMeta.curationRating || record.curationRating);
  normalized.curationLegacyScore = normalizeOptionalCurationScore(
    normalized.curationLegacyScore ?? noteMeta.curationLegacyScore ?? record.curationLegacyScore
  );
  normalized.curationNotes = String(normalized.curationNotes || noteMeta.curationNotes || record.curationNotes || "");
  return normalized;
}

function buildAcceptedExcerptHandoff(update) {
  const reviewDecision = normalizeReviewDecisionValue(update?.reviewDecision || update?.approval);
  if (reviewDecision !== "ACCEPT" && reviewDecision !== "ACCEPT_SKIP_GRAPHIC") {
    return null;
  }

  const sourceRow = parseInt(update?.sourceRow, 10);
  const sourceRecordId = String(update?.recordId || "").trim() || (sourceRow ? `weaver:row-${sourceRow}` : "");
  const excerptText = String(update?.correctedExcerpt || update?.excerptText || "").trim();
  if (!sourceRecordId || !excerptText) {
    return null;
  }

  const now = new Date().toISOString();
  const contentType = normalizeExcerptContentType(update?.contentType || "EXC");
  return {
    recordId: `weaver-${contentType.toLowerCase()}-${sourceRecordId}`,
    contentType,
    sourceSystem: "weaver",
    sourceRecordId,
    author: String(update?.correctedAuthor || update?.author || "").trim(),
    ...resolveExcerptPoemKey(update?.poemKey || update?.poem_key,
      update?.poemKeySource || update?.poem_key_source, excerptText),
    bookTitle: String(update?.correctedBookTitle || update?.bookTitle || "").trim(),
    poemTitle: String(update?.correctedTitle || update?.poemTitle || update?.title || "").trim(),
    excerpt: excerptText,
    handoffStatus: "queued",
    handoffMode: "auto",
    approvedAt: now,
    updatedAt: now,
    bookShortener: cleanSheetWhitespace(update?.bookShortener),
    bookLink: cleanSheetWhitespace(update?.bookLink),
    releaseCatalog: cleanSheetWhitespace(update?.releaseCatalog),
    socialMediaHandle: cleanSheetWhitespace(update?.socialMediaHandle || update?.instagramHandle || update?.igHandle),
    instagramHandle: cleanSheetWhitespace(update?.socialMediaHandle || update?.instagramHandle || update?.igHandle),
    igHandle: cleanSheetWhitespace(update?.socialMediaHandle || update?.instagramHandle || update?.igHandle),
    driveLink: cleanSheetWhitespace(update?.driveLink),
    sourceUrl: cleanSheetWhitespace(update?.sourceUrl),
    pageNumber: cleanSheetWhitespace(update?.pageNumber),
    payload: {
      sourceRow: sourceRow || 0,
      sourceRecordId,
      reviewDecision: normalizeDecision(update?.reviewDecision || update?.approval) || "accept",
      sourceEvent: cleanSheetWhitespace(update?.sourceEvent),
      sourceVideoUrl: cleanSheetWhitespace(update?.sourceVideoUrl),
      sourceVideoFileId: cleanSheetWhitespace(update?.sourceVideoFileId)
        || extractGoogleDriveFileId(update?.sourceVideoUrl),
      curationRating: normalizeCurationRating(update?.curationRating),
      curationLegacyScore: normalizeOptionalCurationScore(update?.curationLegacyScore),
      curationNotes: String(update?.curationNotes || "")
    }
  };
}

function buildExcerptHandoffFromApprovedExportRecord(record, options = {}) {
  const sourceRecordId = cleanSheetWhitespace(record?.sourceRecordId);
  const excerptText = normalizeExcerptTransferText(record?.excerptText);
  if (!sourceRecordId || !cleanSheetWhitespace(excerptText)) {
    return null;
  }

  const approvedAt =
    cleanSheetWhitespace(record?.sourceApprovedAt) ||
    cleanSheetWhitespace(record?.sourceUpdatedAt) ||
    (typeof options?.missingTimestamp === "string" ? options.missingTimestamp : new Date().toISOString());
  const updatedAt =
    cleanSheetWhitespace(record?.sourceUpdatedAt) ||
    approvedAt;
  const sheetHandoffStatus = normalizeExcerptHandoffStatus(record?.poetryPleaseStatus);
  const sheetHandoffNote = String(record?.poetryPleaseNote || "");
  const itemIdMatch = sheetHandoffNote.match(/item=([^\s]+)/);

  return {
    recordId: `weaver-${normalizeExcerptContentType(record?.contentType).toLowerCase()}-${sourceRecordId}`,
    contentType: normalizeExcerptContentType(record?.contentType),
    sourceSystem: "weaver",
    sourceRecordId,
    author: cleanSheetWhitespace(record?.author),
    ...resolveExcerptPoemKey(record?.poemKey || record?.poem_key,
      record?.poemKeySource || record?.poem_key_source, excerptText),
    bookTitle: cleanSheetWhitespace(record?.bookTitle),
    poemTitle: cleanSheetWhitespace(record?.poemTitle),
    excerpt: excerptText,
    handoffStatus: sheetHandoffStatus || "queued",
    handoffMode: "backfill",
    handedOffAt: cleanSheetWhitespace(record?.poetryPleaseUpdatedAt),
    poetryPleaseItemId: itemIdMatch ? cleanSheetWhitespace(itemIdMatch[1]) : "",
    errorMessage: sheetHandoffStatus === "failed" ? sheetHandoffNote : "",
    approvedAt,
    updatedAt,
    bookShortener: cleanSheetWhitespace(record?.bookShortener),
    bookLink: cleanSheetWhitespace(record?.bookLink),
    releaseCatalog: cleanSheetWhitespace(record?.releaseCatalog),
    socialMediaHandle: cleanSheetWhitespace(record?.socialMediaHandle || record?.instagramHandle || record?.igHandle),
    instagramHandle: cleanSheetWhitespace(record?.socialMediaHandle || record?.instagramHandle || record?.igHandle),
    igHandle: cleanSheetWhitespace(record?.socialMediaHandle || record?.instagramHandle || record?.igHandle),
    driveLink: cleanSheetWhitespace(record?.driveLink),
    sourceUrl: cleanSheetWhitespace(record?.sourceUrl),
    pageNumber: cleanSheetWhitespace(record?.pageNumber),
    payload: {
      sourceRow: parseInt(record?.sourceRow, 10) || 0,
      sourceRecordId,
      reviewDecision: "accept",
      sourceEvent: cleanSheetWhitespace(record?.sourceEvent),
      sourceVideoUrl: cleanSheetWhitespace(record?.sourceVideoUrl),
      sourceVideoFileId: cleanSheetWhitespace(record?.sourceVideoFileId)
        || extractGoogleDriveFileId(record?.sourceVideoUrl),
      curationRating: normalizeCurationRating(record?.curationRating || record?.curation?.rating),
      curationLegacyScore: normalizeOptionalCurationScore(record?.curationLegacyScore ?? record?.curation?.legacyScore),
      curationNotes: String(record?.curationNotes || record?.curation?.notes || "")
    }
  };
}

async function syncAcceptedExcerptHandoffs(updates, {alreadyEnriched = false} = {}) {
  const normalizedUpdates = alreadyEnriched ? updates : await Promise.all((Array.isArray(updates) ? updates : []).map(enrichAcceptedExcerptUpdate));
  const handoffs = normalizedUpdates
    .map(buildAcceptedExcerptHandoff)
    .filter(Boolean);
  if (!handoffs.length) {
    return { ok: true, savedCount: 0, records: [] };
  }

  const videoHandoffs = handoffs.filter(record => record.contentType === "EXC" && record.payload?.sourceVideoFileId);
  const immediate = handoffs.filter(record => !videoHandoffs.includes(record));
  let queued = {ok:true,records:[],savedCount:0};
  if (videoHandoffs.length) {
    try { queued = await syncWeaverRuntimeDb("queue_video_excerpt_deliveries", {handoffs:videoHandoffs}); }
    catch(error) { return {ok:false,records:[],queuedVideoCount:0,error:`Approvals saved; delivery queue unavailable: ${error.message}`}; }
    if (!queued.ok) return {ok:false,records:queued.records||[],error:"Some approvals saved but their delivery queue changed; check delivery status before retrying",queuedVideoCount:queued.savedCount||0};
    if (!immediate.length) return {ok:!queued.needsReviewCount,savedCount:queued.records.length,records:queued.records,
      error:queued.needsReviewCount ? "Current approval or prior delivery needs reconciliation; no automatic resend" : "",
      queuedVideoCount:queued.records.filter(r=>["queued","waiting_video","sending"].includes(r.delivery?.state)).length,
      poetryPlease:{ok:true,skipped:true,reason:"scheduled_video_excerpt_delivery"}};
  }
  try {
    const result = await syncWeaverRuntimeDb("upsert_excerpt_handoffs", { handoffs:immediate });
    const records = Array.isArray(result?.records) ? result.records : [];
    let poetryPlease = { ok: true, skipped: true, reason: "no_records" };
    try {
      poetryPlease = await handoffApprovedExcerptsToPoetryPlease(records);
    } catch (error) {
      poetryPlease = { ok: false, error: error.message };
    }

    if (records.length) {
      const statusResult = await updateExcerptHandoffStatuses(records, poetryPlease);
      return {
        ok: Boolean(result?.ok) && !queued.needsReviewCount,
        error: queued.needsReviewCount ? "Some video approvals need delivery reconciliation; no automatic resend" : "",
        savedCount: statusResult.savedCount + queued.records.length,
        records: [...queued.records, ...statusResult.records],
        queuedVideoCount: queued.records.filter(r=>["queued","waiting_video","sending"].includes(r.delivery?.state)).length,
        poetryPlease
      };
    }

    return {
      ok: Boolean(result?.ok),
      savedCount: records.length || handoffs.length,
      records,
      poetryPlease
    };
  } catch (error) {
    return {
      ok: false,
      error: error.message,
      savedCount: 0,
      records: []
    };
  }
}

function normalizeGraphicsQcDecision(value) {
  const normalized = String(value || "").trim().toLowerCase();
  if (normalized === "approve") return "APPROVE";
  if (normalized === "replace" || normalized === "replace_here") return "APPROVE";
  if (normalized === "mismatch" || normalized === "mismatched_graphic") return "REJECT";
  if (normalized === "correct" || normalized === "recreate" || normalized === "correct_and_recreate") {
    return "REJECT";
  }
  if (normalized === "reject") return "REJECT";
  return "";
}

async function buildReplacementGraphicCompletion(update) {
  const replacementAssetUrl = cleanSheetWhitespace(update?.replacementAssetUrl);
  const folderId = extractGoogleDriveFolderId(replacementAssetUrl);
  const fileId = extractGoogleDriveFileId(replacementAssetUrl);
  if (!folderId && !fileId) {
    throw new Error("Replacement graphic must be a Google Drive image file or folder link.");
  }

  let file = null;
  if (folderId) {
    const files = await listDriveFolderImageFiles(folderId);
    file = chooseMatchingDriveFolderImageFile(files, update) || chooseBestDriveFolderImageFile(files);
    if (!file) {
      throw new Error("No image files were found in that Google Drive folder.");
    }
  } else {
    try {
      file = await getDriveFileMetadata(fileId);
      if (!String(file?.mimeType || "").startsWith("image/")) {
        throw new Error("Replacement graphic link must point to an image file in Google Drive.");
      }
    } catch (_error) {
      file = {
        id: fileId,
        name: "",
        mimeType: "image/*",
        webViewLink: replacementAssetUrl,
        thumbnailLink: ""
      };
    }
  }

  const resolvedFileId = cleanSheetWhitespace(file?.id);
  const assetUrl = cleanSheetWhitespace(file?.webViewLink) || `https://drive.google.com/file/d/${encodeURIComponent(resolvedFileId)}/view`;
  const assetPreviewUrl = cleanSheetWhitespace(file?.thumbnailLink) || `https://drive.google.com/thumbnail?id=${encodeURIComponent(resolvedFileId)}&sz=w1600`;
  const fileName = cleanSheetWhitespace(file?.name);

  return {
    completionId: cleanSheetWhitespace(update?.pigCompletionId),
    requestId: cleanSheetWhitespace(update?.graphicsRequestId),
    author: String(update?.author || ""),
    poemTitle: String(update?.poemTitle || ""),
    bookTitle: String(update?.bookTitle || ""),
    quoteText: String(update?.quoteText || ""),
    sourceRecordId: cleanSheetWhitespace(update?.recordId).replace(/^pig:/i, ""),
    sourceSheetRow: parseInt(update?.sheetRow, 10) || "",
    assetUrl,
    assetPreviewUrl,
    productionNotes: fileName
      ? `Replacement graphic approved in Weaver (${fileName}).`
      : "Replacement graphic approved in Weaver.",
    completedAt: new Date().toISOString(),
    sourceTool: "Weaver replacement"
  };
}

function normalizeGraphicsQcRejectReason(value) {
  const normalized = String(value || "").trim().toLowerCase();
  if (normalized === "mismatch" || normalized === "mismatched_graphic") return "mismatched_graphic";
  if (normalized === "correct" || normalized === "recreate" || normalized === "correct_and_recreate") {
    return "correct_and_recreate";
  }
  if (normalized === "reject" || normalized === "final_reject") return "final_reject";
  return "";
}

function parseGraphicsQcStructuredNoteServer(note) {
  const parsed = {
    rejectReason: "",
    metadataIssue: "",
    aestheticIssue: "",
    details: ""
  };
  const text = String(note || "").trim();
  if (!text) return parsed;

  const lines = text.split(/\r?\n/).map(line => line.trim()).filter(Boolean);
  const detailLines = [];

  lines.forEach(line => {
    if (line === "Details:") return;
    if (line.startsWith("Reject reason: ")) {
      const label = line.slice("Reject reason: ".length).trim();
      const match = Array.from(GRAPHICS_QC_REJECT_REASON_LABELS.entries()).find(([, value]) => value === label);
      if (match) {
        parsed.rejectReason = match[0];
        return;
      }
    }
    if (line.startsWith("Metadata issue: ")) {
      parsed.metadataIssue = line.slice("Metadata issue: ".length).trim();
      return;
    }
    if (line.startsWith("Aesthetic issue: ")) {
      parsed.aestheticIssue = line.slice("Aesthetic issue: ".length).trim();
      return;
    }
    if (line.startsWith("Details: ")) {
      detailLines.push(line.slice("Details: ".length).trim());
      return;
    }
    detailLines.push(line);
  });

  parsed.details = detailLines.join("\n").trim();
  return parsed;
}

function getGraphicsQcRejectReason(record = {}) {
  const parsed = parseGraphicsQcStructuredNoteServer(record.graphicsQcNote || "");
  if (parsed.rejectReason) {
    return parsed.rejectReason;
  }
  return normalizeGraphicsQcRejectReason(record.rejectReason || record.graphicsQcDecision || "");
}

function normalizeEditableIdentityText(value) {
  return String(value || "").replace(/\s+/g, " ").trim().toLowerCase();
}

function cleanEditableIdentityValue(value) {
  const cleaned = cleanSheetWhitespace(value);
  return /^(none|null|undefined)$/i.test(cleaned) ? "" : cleaned;
}

function editableIdentityTextHash(value) {
  return createHash("sha256").update(normalizeEditableIdentityText(value)).digest("hex");
}

function getEditableIdentityValues(record = {}) {
  const payload = record.sourcePayload && typeof record.sourcePayload === "object"
    ? record.sourcePayload
    : {};
  const sourceIdentity = record.sourceIdentity && typeof record.sourceIdentity === "object"
    ? record.sourceIdentity
    : (payload.sourceIdentity && typeof payload.sourceIdentity === "object" ? payload.sourceIdentity : {});
  const contentId = cleanEditableIdentityValue(
    sourceIdentity.contentId
      || sourceIdentity.imageId
      || record.contentId
      || record.imageId
      || record.sourceRecordId
      || payload.contentId
      || payload.imageId
      || payload.sourceRecordId
  );
  const quoteText = String(payload.quoteText || record.quoteText || "");
  return {
    graphicsRequestId: cleanEditableIdentityValue(
      sourceIdentity.graphicsRequestId
        || record.graphicsRequestId
        || payload.graphicsRequestId
        || payload.requestId
    ),
    contentId,
    imageId: cleanEditableIdentityValue(sourceIdentity.imageId || record.imageId || payload.imageId || contentId),
    quoteText,
    textHash: cleanEditableIdentityValue(sourceIdentity.textHash || record.textHash || payload.textHash)
      || (quoteText ? editableIdentityTextHash(quoteText) : "")
  };
}

function editableProjectValidationWarning(error, completion = {}) {
  const details = error?.details && typeof error.details === "object" ? error.details : {};
  return {
    failingService: cleanSheetWhitespace(details.failingService || "weaver_editable_project_validation"),
    operation: cleanSheetWhitespace(details.operation || "validate_editable_project_identity"),
    fileId: cleanSheetWhitespace(
      details.fileId || completion.editableProjectFileId || completion.projectFileId
    ),
    httpStatus: Number(details.httpStatus || 0),
    message: String(error?.message || "Editable project validation failed.").slice(0, 500)
  };
}

async function driveAccessFailure(response, fileId, operation) {
  const body = await response.text().catch(() => "");
  const error = new Error(`Editable project ${fileId} could not be opened (${response.status}).`);
  error.details = {
    failingService: "google_drive",
    operation,
    fileId,
    httpStatus: response.status,
    responseBody: body.slice(0, 500)
  };
  return error;
}

async function validateCompletionEditableProjectIdentity(completion = {}) {
  const pigProjectId = cleanEditableIdentityValue(completion.pigProjectId);
  const editableProjectFileId = cleanEditableIdentityValue(
    completion.editableProjectFileId || completion.projectFileId
  );
  const editableProjectUrl = cleanEditableIdentityValue(completion.editableProjectUrl);
  const suppliedIdentityCount = [pigProjectId, editableProjectFileId, editableProjectUrl].filter(Boolean).length;
  if (!suppliedIdentityCount) {
    return completion;
  }
  if (suppliedIdentityCount !== 3) {
    throw new Error("Editable completion identity requires pigProjectId, editableProjectFileId, and editableProjectUrl.");
  }

  const response = await fetchDriveFileResponse(editableProjectFileId);
  if (!response.ok) {
    throw await driveAccessFailure(
      response,
      editableProjectFileId,
      "drive.files.get?alt=media&supportsAllDrives=true"
    );
  }
  const project = await response.json().catch(() => null);
  if (!project || typeof project !== "object") {
    throw new Error(`Editable project ${editableProjectFileId} is not valid JSON.`);
  }
  const projectIds = [project.pigProjectId, project.id]
    .map(cleanEditableIdentityValue)
    .filter(Boolean);
  if (!projectIds.length || projectIds.some(projectId => projectId !== pigProjectId)) {
    throw new Error(`Editable project ${editableProjectFileId} project ID conflicts with completion ${completion.completionId || ""}.`);
  }

  const expected = getEditableIdentityValues(completion);
  const selectedRecord = project.selectedRecord && typeof project.selectedRecord === "object"
    ? project.selectedRecord
    : {};
  const sourceRecord = project.sourceRecord && typeof project.sourceRecord === "object"
    ? project.sourceRecord
    : {};
  // PP-selected projects keep the canonical excerpt ID in textId/id/recordId.
  // sourceRecordId may instead name the original source row (a different ID
  // namespace), so use it only when no canonical record identity is present.
  const projectContentId = cleanEditableIdentityValue(
    project.sourceIdentity?.contentId || project.sourceIdentity?.imageId
      || selectedRecord.contentId || selectedRecord.imageId
      || sourceRecord.contentId || sourceRecord.imageId
      || selectedRecord.textId || sourceRecord.textId
      || project.sourceIdentity?.recordId || selectedRecord.id || sourceRecord.id
      || selectedRecord.sourceRecordId || selectedRecord.recordId || sourceRecord.sourceRecordId
  );
  const projectRecordId = cleanEditableIdentityValue(
    project.sourceIdentity?.recordId || selectedRecord.id || selectedRecord.recordId
  );
  const projectSourceType = cleanEditableIdentityValue(
    project.sourceIdentity?.sourceType || selectedRecord.sourceType
  );
  const impliedPigRequestId = expected.graphicsRequestId.startsWith("pig:record-")
    && projectRecordId && projectSourceType.startsWith("poetry_please_")
    ? `pig:record-${projectRecordId}` : "";
  const projectIdentity = getEditableIdentityValues({
    ...sourceRecord,
    ...selectedRecord,
    sourceIdentity: { ...project.sourceIdentity, contentId: projectContentId },
    graphicsRequestId: project.sourceIdentity?.graphicsRequestId
      || selectedRecord.graphicsRequestId
      || sourceRecord.graphicsRequestId,
    contentId: projectContentId,
    imageId: selectedRecord.imageId || sourceRecord.imageId || projectContentId,
    quoteText: project.controlValues?.poemText
      || project.sourceIdentity?.normalizedText
      || selectedRecord.quoteText
      || selectedRecord.text
      || sourceRecord.quoteText
      || project.poemText
  });
  const expectedRequestId = expected.graphicsRequestId;
  const projectRequestIds = [
    project.sourceIdentity?.graphicsRequestId,
    selectedRecord.graphicsRequestId,
    sourceRecord.graphicsRequestId,
    impliedPigRequestId
  ].map(cleanEditableIdentityValue).filter(Boolean);
  if (expectedRequestId && projectRequestIds.some(requestId => requestId !== expectedRequestId)) {
    throw new Error(`Editable project ${editableProjectFileId} request identity conflicts with ${expectedRequestId}.`);
  }

  const expectedContentIds = new Set([expected.contentId, expected.imageId].filter(Boolean));
  // Legacy sheet completions use the request wrapper as their content ID.
  const legacyContentId = expectedRequestId.startsWith("pig:record-")
    ? expectedRequestId.slice("pig:record-".length) : "";
  if (legacyContentId && projectRequestIds.length
      && projectRequestIds.every(value => value === expectedRequestId)
      && expectedContentIds.has(expectedRequestId)) {
    expectedContentIds.add(legacyContentId);
  }
  const projectContentIds = [projectIdentity.contentId, projectIdentity.imageId].filter(Boolean);
  if (expectedContentIds.size && projectContentIds.length
      && !projectContentIds.some(value => expectedContentIds.has(value))) {
    throw new Error(`Editable project ${editableProjectFileId} content identity conflicts with completion ${completion.completionId || ""}.`);
  }
  const requestMatches = Boolean(
    expectedRequestId && projectRequestIds.length && projectRequestIds.every(value => value === expectedRequestId)
  );
  const contentMatches = projectContentIds.some(value => expectedContentIds.has(value));
  const textMatches = Boolean(
    expected.quoteText
      && projectIdentity.quoteText
      && normalizeEditableIdentityText(expected.quoteText) === normalizeEditableIdentityText(projectIdentity.quoteText)
  );
  if (expected.quoteText && projectIdentity.quoteText && !textMatches && !requestMatches) {
    throw new Error(`Editable project ${editableProjectFileId} text conflicts with completion ${completion.completionId || ""}.`);
  }
  if (!requestMatches && !contentMatches && !textMatches) {
    throw new Error(`Editable project ${editableProjectFileId} has no verified identity match for this completion.`);
  }

  return {
    ...completion,
    editableProjectAvailable: true,
    sourceIdentity: {
      graphicsRequestId: expected.graphicsRequestId,
      contentId: expected.contentId,
      imageId: expected.imageId,
      textHash: expected.textHash
    },
    textHash: expected.textHash,
    editableProjectValidationStatus: "verified",
    editableProjectValidationError: {}
  };
}

async function refreshEditableProjectForQc(record = {}) {
  if (!["identity_conflict", "drive_inaccessible"].includes(record.editableProjectValidationStatus)
    || !record.pigCompletionId || !record.graphicsRequestId) return record;
  try {
    const validated = await validateEditableProjectForRework(record);
    if (!validated.editableProjectAvailable || validated.editableProjectValidationStatus !== "verified") return record;
    return { ...validated, editableProjectValidationError: {} };
  } catch (error) {
    return { ...record, editableProjectAvailable: false,
      editableProjectValidationError: editableProjectValidationWarning(error, {
        editableProjectFileId: record.editableProjectValidationError?.fileId
      }) };
  }
}

async function validateEditableProjectForRework(update = {}) {
  const completionId = cleanSheetWhitespace(update.pigCompletionId || update.graphicsCompletionId);
  const graphicsRequestId = cleanSheetWhitespace(update.graphicsRequestId);
  if (!completionId || !graphicsRequestId) {
    throw new Error("Rework validation requires graphicsRequestId and pigCompletionId.");
  }
  const result = await syncWeaverRuntimeDb("get_graphics_completion", { completionId });
  const completion = result?.record && typeof result.record === "object" ? result.record : {};
  if (!cleanSheetWhitespace(completion.id)) {
    throw new Error(`Completion ${completionId} was not found in Firestore.`);
  }
  if (cleanSheetWhitespace(completion.graphicsRequestId) !== graphicsRequestId) {
    throw new Error(`Completion ${completionId} belongs to a different graphicsRequestId.`);
  }

  const payload = completion.sourcePayload && typeof completion.sourcePayload === "object"
    ? completion.sourcePayload
    : {};
  const pigProjectId = cleanSheetWhitespace(completion.pigProjectId || payload.pigProjectId
    || completion.candidatePigProjectId || payload.candidatePigProjectId);
  const editableProjectFileId = cleanSheetWhitespace(
    completion.editableProjectFileId || payload.editableProjectFileId || payload.projectFileId
      || completion.candidateEditableProjectFileId || payload.candidateEditableProjectFileId
  );
  const editableProjectUrl = cleanSheetWhitespace(completion.editableProjectUrl || payload.editableProjectUrl
    || completion.candidateEditableProjectUrl || payload.candidateEditableProjectUrl);
  const lifecycleIdentity = getEditableIdentityValues(completion);
  if (!pigProjectId || !editableProjectFileId || !editableProjectUrl) {
    return {
      ...update,
      pigProjectId: "",
      editableProjectFileId: "",
      editableProjectUrl: "",
      editableProjectAvailable: false,
      contentId: lifecycleIdentity.contentId,
      imageId: lifecycleIdentity.imageId,
      sourceIdentity: lifecycleIdentity,
      textHash: lifecycleIdentity.textHash
    };
  }

  await validateCompletionEditableProjectIdentity({
    ...completion,
    completionId,
    graphicsRequestId,
    requestId: graphicsRequestId,
    pigProjectId,
    editableProjectFileId,
    editableProjectUrl
  });

  return {
    ...update,
    pigProjectId,
    editableProjectFileId,
    editableProjectUrl,
    editableProjectAvailable: true,
    contentId: lifecycleIdentity.contentId,
    imageId: lifecycleIdentity.imageId,
    sourceIdentity: lifecycleIdentity,
    textHash: lifecycleIdentity.textHash,
    editableProjectValidationStatus: "verified"
  };
}

async function hydrateApprovedFirestoreGraphicRecord(update) {
  const completionId = cleanSheetWhitespace(update.pigCompletionId);
  const requestId = cleanSheetWhitespace(update.graphicsRequestId);
  const result = await syncWeaverRuntimeDb("get_graphics_completion", { completionId });
  const completion = result?.record && typeof result.record === "object" ? result.record : {};
  const payload = completion.sourcePayload && typeof completion.sourcePayload === "object"
    ? completion.sourcePayload
    : {};
  if (!completionId || !requestId || !cleanSheetWhitespace(completion.id)
    || cleanSheetWhitespace(completion.graphicsRequestId) !== requestId
    || !cleanSheetWhitespace(payload.assetUrl)) {
    throw new Error(`Approved graphic ${completionId || requestId} is missing its matching P.I.G. completion.`);
  }
  // A PNG can pass QC even when its editable sidecar belongs to another request.
  // Only hand off a project link that was verified for this completion.
  let projectLink = completion;
  if (completion.editableProjectValidationStatus !== "verified") {
    try {
      projectLink = await validateEditableProjectForRework(update);
    } catch (_) {
      projectLink = {};
    }
  }
  const verifiedProject = projectLink.editableProjectAvailable === true;
  return {
    ...payload,
    ...update,
    pigCompletionId: completionId,
    graphicsRequestId: requestId,
    sourceRecordId: cleanSheetWhitespace(payload.sourceRecordId || update.sourceRecordId),
    assetLinkUrl: cleanSheetWhitespace(payload.assetUrl),
    assetPreviewUrl: cleanSheetWhitespace(payload.assetPreviewUrl),
    assetSet: Array.isArray(payload.assetSet) ? payload.assetSet : [],
    pigProjectId: verifiedProject ? cleanSheetWhitespace(projectLink.pigProjectId) : "",
    editableProjectFileId: verifiedProject ? cleanSheetWhitespace(projectLink.editableProjectFileId) : "",
    projectFileId: "",
    editableProjectUrl: verifiedProject ? cleanSheetWhitespace(projectLink.editableProjectUrl) : "",
    editableProjectAvailable: verifiedProject,
    syntheticTest: payload.syntheticTest === true,
  };
}

function validateGraphicsQcRejection(update) {
  const parsed = parseGraphicsQcStructuredNoteServer(update.qcNote || "");
  const reason = normalizeGraphicsQcRejectReason(parsed.rejectReason || update.rejectReason);
  const metadata = cleanSheetWhitespace(update.metadataIssue || parsed.metadataIssue);
  const aesthetic = cleanSheetWhitespace(update.aestheticIssue || parsed.aestheticIssue);
  const hasMetadata = !!metadata && metadata !== "No metadata correction";
  const hasAesthetic = !!aesthetic && aesthetic !== "No aesthetic adjustment";
  const defaults = [
    "Mismatched graphic: the image and excerpt are not the same piece.",
    "Correct and recreate: choose the metadata and/or aesthetic issue, then add any needed details.",
    "Final reject: this graphic should not move forward.",
    "Manual replacement approved in Weaver."
  ];
  const details = defaults.includes(parsed.details) ? "" : parsed.details;
  if (!reason || (reason === "mismatched_graphic" && !details)
      || (reason === "correct_and_recreate" && ((!hasMetadata && !hasAesthetic)
        || ((hasMetadata || aesthetic.toLowerCase() === "other") && !details)))) {
    throw new Error("Add the required QC repair details. Generated reason text does not count as repair instructions. No decisions were saved.");
  }
}

function validateGraphicsQcBatch(updates) {
  const targets = new Set();
  const completions = new Set();
  return updates.map(update => {
    const storageTarget = cleanSheetWhitespace(update?.storageTarget).toLowerCase().replace(/^sheet_cleanup$/, "cleanup_sheet");
    const completionId = cleanSheetWhitespace(update?.pigCompletionId);
    const requestId = cleanSheetWhitespace(update?.graphicsRequestId);
    const replacementDecision = cleanSheetWhitespace(update?.qcDecision).toLowerCase();
    if (["replace", "replace_here"].includes(replacementDecision) && storageTarget !== "pig_sheet") {
      throw new Error("Replacement graphics currently only work for returned P.I.G. graphics. No decisions were saved.");
    }
    const rowNumber = Number(update?.sheetRow);
    if (!["firestore", "pig_sheet", "cleanup_sheet"].includes(storageTarget) || !requestId || !normalizeGraphicsQcDecision(update?.qcDecision)) {
      throw new Error("Every QC decision needs a valid queue, request identity and decision. Refresh the queue before retrying.");
    }
    if ((storageTarget !== "cleanup_sheet" && !completionId) ||
        (storageTarget !== "firestore" && (!Number.isInteger(rowNumber) || rowNumber < 2))) {
      throw new Error("Every QC decision needs its exact completion or sheet row. Refresh the queue before retrying.");
    }
    if (normalizeGraphicsQcDecision(update.qcDecision) === "REJECT") validateGraphicsQcRejection(update);
    const target = `${storageTarget}:${storageTarget === "firestore" ? completionId : rowNumber}`;
    const completion = completionId || `cleanup:${requestId}`;
    if (targets.has(target) || completions.has(completion)) {
      throw new Error("The same graphics QC target was submitted more than once. No decisions were saved.");
    }
    targets.add(target);
    completions.add(completion);
    return { ...update, storageTarget };
  });
}

function attributeGraphicsQcUpdates(updates, principal) {
  const reviewedBy = cleanSheetWhitespace(principal?.email).toLowerCase();
  if (!reviewedBy) throw adminAuthError("administrator_authentication_required");
  return updates.map(update => ({ ...update, reviewedBy }));
}

async function saveGraphicsQcToSheets(updates) {
  if (!Array.isArray(updates) || !updates.length) {
    return { ok: false, error: "No graphics QC updates provided." };
  }
  updates = validateGraphicsQcBatch(updates);

  const storageTargets = new Set(
    updates.map(update => cleanSheetWhitespace(update?.storageTarget).toLowerCase())
  );
  if (storageTargets.has("sheet_cleanup") || storageTargets.has("cleanup_sheet")) {
    await ensureCleanupQcColumnsServer();
  }
  if (storageTargets.has("pig_sheet")) {
    await ensurePigCompletedGraphicsSheetServer();
  }

  const cleanupRequests = [];
  const pigRequests = [];
  const approvedPigSheetRows = [];
  const approvedFirestoreRecords = [];
  const replacementCompletions = [];
  const matchedUpdates = [];
  let savedCount = 0;

  for (const update of updates) {
    const decision = normalizeGraphicsQcDecision(update?.qcDecision);
    const note = String(update?.qcNote || "").trim();
    const updatedAt = decision ? new Date().toISOString() : "";
    const rowNumber = parseInt(update?.sheetRow, 10) || 0;
    const storageTarget = cleanSheetWhitespace(update?.storageTarget).toLowerCase();
    const completionId = cleanSheetWhitespace(update?.pigCompletionId);

    if (storageTarget === "firestore") {
      if (!completionId || !decision) continue;
      let normalizedUpdate = {
        ...update,
        qcDecision: decision.toLowerCase(),
        graphicsQcDecision: decision,
        graphicsQcNote: note,
        graphicsQcUpdatedAt: updatedAt
      };
      if (decision === "REJECT" && getGraphicsQcRejectReason(normalizedUpdate) === "correct_and_recreate") {
        normalizedUpdate = await validateEditableProjectForRework(normalizedUpdate);
      }
      matchedUpdates.push(normalizedUpdate);
      if (decision === "APPROVE") {
        approvedFirestoreRecords.push(await hydrateApprovedFirestoreGraphicRecord(normalizedUpdate));
      }
      savedCount++;
      continue;
    }

    if (!rowNumber) continue;

    const replacementDecision = String(update?.qcDecision || "").trim().toLowerCase();
    if (replacementDecision === "replace" || replacementDecision === "replace_here") {
      if (cleanSheetWhitespace(update?.storageTarget).toLowerCase() !== "pig_sheet") {
        throw new Error("Replacement graphics currently only work for returned P.I.G. graphics.");
      }
      if (!cleanSheetWhitespace(update?.pigCompletionId)) {
        throw new Error("Replacement graphics need an existing P.I.G. completion id.");
      }
      replacementCompletions.push(await buildReplacementGraphicCompletion(update));
    }

    if (storageTarget === "pig_sheet") {
      if (decision === "APPROVE") {
        approvedPigSheetRows.push(rowNumber);
      }
      pigRequests.push(
        {
          range: `'${pigCompletedGraphicsSheetName.replace(/'/g, "''")}'!M${rowNumber}`,
          values: [[decision]]
        },
        {
          range: `'${pigCompletedGraphicsSheetName.replace(/'/g, "''")}'!N${rowNumber}`,
          values: [[note]]
        },
        {
          range: `'${pigCompletedGraphicsSheetName.replace(/'/g, "''")}'!O${rowNumber}`,
          values: [[updatedAt]]
        }
      );
    } else {
      cleanupRequests.push(
        {
          range: `'${graphicsCleanupSheetName.replace(/'/g, "''")}'!J${rowNumber}`,
          values: [[decision]]
        },
        {
          range: `'${graphicsCleanupSheetName.replace(/'/g, "''")}'!K${rowNumber}`,
          values: [[note]]
        },
        {
          range: `'${graphicsCleanupSheetName.replace(/'/g, "''")}'!L${rowNumber}`,
          values: [[updatedAt]]
        }
      );
    }
    matchedUpdates.push({ ...update, qcDecision: decision.toLowerCase() });
    savedCount++;
  }

  if (!matchedUpdates.length) {
    return { ok: false, error: "No matching graphics QC rows found." };
  }

  if (replacementCompletions.length) {
    await upsertPigCompletedGraphics(replacementCompletions);
  }

  let runtimeDb = { ok: false, skipped: true };
  if (matchedUpdates.length) {
    try {
      runtimeDb = await syncWeaverRuntimeDb("insert_qc_reviews", { reviews: matchedUpdates });
    } catch (error) {
      runtimeDb = { ok: false, error: error.message };
    }
    if (!runtimeDb?.ok) {
      throw new Error(runtimeDb?.error || "Runtime DB QC ledger write failed.");
    }
    if (Number(runtimeDb?.written) !== matchedUpdates.length) {
      throw new Error("QC ledger did not confirm every submitted review. Some may have saved; refresh and check their status before retrying.");
    }
  }
  const sheetSync = { ok: true, cleanupWrites: cleanupRequests.length, pigWrites: pigRequests.length };
  try {
    if (cleanupRequests.length) {
      await batchUpdateSheetValuesServer(cleanupRequests);
    }
    if (pigRequests.length) {
      await batchUpdateSheetValuesServer(pigRequests);
    }
  } catch (error) {
    sheetSync.ok = false;
    sheetSync.error = error.message;
  }

  let poetryPlease = { ok: true, skipped: true, reason: "no_new_approvals" };
  if ((approvedPigSheetRows.length || approvedFirestoreRecords.length) && sheetSync.ok) {
    const approvedRowSet = new Set(approvedPigSheetRows.map(value => String(value)));
    const approvedSheetRecords = approvedPigSheetRows.length ? (await readPigCompletedGraphicsRows())
      .map((row, index) => buildPigQcRecordFromSheetRow(row, index))
      .filter(record => record && approvedRowSet.has(String(record.sheetRow)))
      .filter(record => normalizeGraphicsQcDecision(record.graphicsQcDecision) === "APPROVE")
      .map(buildPoetryPleaseGraphicRecord)
      .filter(Boolean) : [];
    const approvedRecords = [
      ...approvedSheetRecords,
      ...approvedFirestoreRecords.map(buildPoetryPleaseGraphicRecord).filter(Boolean)
    ];

    try {
      poetryPlease = await handoffApprovedGraphicsToPoetryPlease(approvedRecords);
    } catch (error) {
      poetryPlease = {
        ok: false,
        error: error.message,
        responseStatus: error.responseStatus || 0,
        responseBody: error.responseBody || null,
        requestBody: error.requestBody || null
      };
    }

    const handoffUpdatedAt = new Date().toISOString();
    const handoffStatus = poetryPlease.ok ? "HANDED_OFF" : "FAILED";
    const handoffNote = poetryPlease.ok
      ? `created=${Number(poetryPlease.createdCount || 0)} updated=${Number(poetryPlease.updatedCount || 0)} errors=${Number(poetryPlease.errorCount || 0)}`
      : String(poetryPlease.error || poetryPlease.reason || "handoff_failed");

    const handoffRequests = approvedPigSheetRows.flatMap(rowNumber => ([
      {
        range: `'${pigCompletedGraphicsSheetName.replace(/'/g, "''")}'!Q${rowNumber}`,
        values: [[handoffStatus]]
      },
      {
        range: `'${pigCompletedGraphicsSheetName.replace(/'/g, "''")}'!R${rowNumber}`,
        values: [[handoffUpdatedAt]]
      },
      {
        range: `'${pigCompletedGraphicsSheetName.replace(/'/g, "''")}'!S${rowNumber}`,
        values: [[handoffNote]]
      }
    ]));
    if (handoffRequests.length) {
      await batchUpdateSheetValuesServer(handoffRequests);
    }

    try {
      await syncWeaverRuntimeDb("insert_poetry_please_handoffs", {
        handoffs: approvedRecords.map(record => ({
          graphicsCompletionId: record.sourceCompletionId,
          handoffStatus,
          handedOffAt: handoffUpdatedAt,
          handoffMode: "auto",
          payload: {
            qcApprovedAt: record.qcApprovedAt,
            sourceRequestId: record.sourceRequestId,
            createdCount: Number(poetryPlease.createdCount || 0),
            updatedCount: Number(poetryPlease.updatedCount || 0),
            errorCount: Number(poetryPlease.errorCount || 0),
            results: poetryPlease.results || [],
            responseStatus: poetryPlease.responseStatus || 0,
            responseBody: poetryPlease.responseBody || null,
            requestBody: poetryPlease.requestBody || null,
            note: handoffNote
          }
        }))
      });
    } catch {
      // Leave the sheet as source of truth if DB handoff shadow write fails.
    }
  }

  return {
    ok: true,
    version: `${appVersion}-service-account`,
    savedCount,
    runtimeDb,
    poetryPlease,
    sheetSync
  };
}

function runCatalogValidation(records) {
  return new Promise((resolve, reject) => {
    const child = spawn("python3", [path.join(__dirname, "catalog_validate.py")], {
      env: {
        ...process.env
      }
    });
    let stdout = "";
    let stderr = "";

    child.stdout.on("data", chunk => {
      stdout += chunk.toString();
    });
    child.stderr.on("data", chunk => {
      stderr += chunk.toString();
    });
    child.on("error", reject);
    child.on("close", code => {
      if (code !== 0) {
        reject(new Error(stderr || `catalog_validate.py exited with code ${code}`));
        return;
      }
      try {
        resolve(JSON.parse(stdout));
      } catch (error) {
        reject(error);
      }
    });

    child.stdin.write(JSON.stringify({ records }));
    child.stdin.end();
  });
}

function runCatalogPoemLookup(bookTitle, poemTitle, excerptText, poemKey = "") {
  return new Promise((resolve, reject) => {
    const child = spawn("python3", [path.join(__dirname, "catalog_poem_text.py")], {
      env: {
        ...process.env
      }
    });
    let stdout = "";
    let stderr = "";

    child.stdout.on("data", chunk => {
      stdout += chunk.toString();
    });
    child.stderr.on("data", chunk => {
      stderr += chunk.toString();
    });
    child.on("error", reject);
    child.on("close", code => {
      if (code !== 0) {
        reject(new Error(stderr || `catalog_poem_text.py exited with code ${code}`));
        return;
      }
      try {
        resolve(JSON.parse(stdout));
      } catch (error) {
        reject(error);
      }
    });

    child.stdin.write(JSON.stringify({ bookTitle, poemTitle, excerptText, poemKey }));
    child.stdin.end();
  });
}

function runLibraryExcerptLookup(entryId) {
  return new Promise((resolve, reject) => {
    const child = spawn("python3", [path.join(__dirname, "excerpt_library_text.py")], {
      env: {
        ...process.env
      }
    });
    let stdout = "";
    let stderr = "";

    child.stdout.on("data", chunk => {
      stdout += chunk.toString();
    });
    child.stderr.on("data", chunk => {
      stderr += chunk.toString();
    });
    child.on("error", reject);
    child.on("close", code => {
      if (code !== 0) {
        reject(new Error(stderr || `excerpt_library_text.py exited with code ${code}`));
        return;
      }
      try {
        resolve(JSON.parse(stdout));
      } catch (error) {
        reject(error);
      }
    });

    child.stdin.write(JSON.stringify({ entryId }));
    child.stdin.end();
  });
}

function runGraphicsAssetLookup(records) {
  return new Promise((resolve, reject) => {
    const child = spawn("python3", [path.join(__dirname, "graphics_qi_lookup.py")], {
      env: {
        ...process.env
      }
    });
    let stdout = "";
    let stderr = "";

    child.stdout.on("data", chunk => {
      stdout += chunk.toString();
    });
    child.stderr.on("data", chunk => {
      stderr += chunk.toString();
    });
    child.on("error", reject);
    child.on("close", code => {
      if (code !== 0) {
        reject(new Error(stderr || `graphics_qi_lookup.py exited with code ${code}`));
        return;
      }
      try {
        resolve(JSON.parse(stdout));
      } catch (error) {
        reject(error);
      }
    });

    child.stdin.write(JSON.stringify({ records }));
    child.stdin.end();
  });
}

function syncWeaverRuntimeDb(action, payload) {
  return new Promise((resolve, reject) => {
    const child = spawn("python3", [path.join(__dirname, "weaver_runtime_sync.py")], {
      env: {
        ...process.env
      }
    });
    let stdout = "";
    let stderr = "";

    child.stdout.on("data", chunk => {
      stdout += chunk.toString();
    });
    child.stderr.on("data", chunk => {
      stderr += chunk.toString();
    });
    child.on("error", reject);
    child.on("close", code => {
      if (code !== 0 && !stdout.trim()) {
        reject(new Error(stderr || `weaver_runtime_sync.py exited with code ${code}`));
        return;
      }
      try {
        resolve(JSON.parse(stdout || "{}"));
      } catch (error) {
        reject(error);
      }
    });

    child.stdin.write(JSON.stringify({
      action,
      ...payload
    }));
    child.stdin.end();
  });
}

async function serveFile(res, filePath) {
  try {
    const data = await readFile(filePath);
    const ext = path.extname(filePath).toLowerCase();
    const headers = {
      "Content-Type": contentTypes[ext] || "application/octet-stream"
    };

    if (ext === ".html") {
      headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0";
    } else if (ext === ".js" || ext === ".css") {
      headers["Cache-Control"] = "no-cache, must-revalidate, max-age=0";
    }

    res.writeHead(200, headers);
    res.end(data);
  } catch {
    res.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
    res.end("Not found");
  }
}

const server = http.createServer(async (req, res) => {
  const url = new URL(req.url || "/", `http://${req.headers.host}`);

  if(url.pathname.startsWith('/api/curate/')||url.pathname.startsWith('/api/admin/curation/')||url.pathname==='/api/reviewer/me') {
    res.setHeader('Cache-Control','no-store');
    try {
      if(url.pathname==='/api/curate/config'&&req.method==='GET'){
        const config=JSON.parse(process.env.WEAVER_CURATION_FIREBASE_CONFIG||'null');
        const providers=String(process.env.WEAVER_CURATION_PROVIDERS||'').split(',').filter(value=>['google.com','emailLink'].includes(value));
        return sendJson(res,200,{ok:true,enabled:Boolean(config?.apiKey),firebase:config,providers,emailLinkConfigured:providers.includes('emailLink'),emailSignInEnabled:process.env.WEAVER_CURATOR_SIGNIN_EMAIL_ENABLED==='true'});
      }
      if(url.pathname==='/api/curate/unsubscribe'&&req.method==='POST') {
        const body=JSON.parse(await readRequestBody(req)||'{}');
        return sendJson(res,200,await volunteerCuration.unsubscribe(body.token));
      }
      if(url.pathname.startsWith('/api/admin/curation/')){
        const actor=await verifyAdministrativeCaller(req);
        const body=req.method==='POST'?JSON.parse(await readRequestBody(req)||'{}'):{};
        if(url.pathname==='/api/admin/curation/events'&&req.method==='GET')return sendJson(res,200,{ok:true,events:await curationStore.list('curationEvents')});
        if(url.pathname==='/api/admin/curation/events'&&req.method==='POST')return sendJson(res,200,await volunteerCuration.setEvent(actor,body.eventId,body.open));
        if(url.pathname==='/api/admin/curation/mail/preview'&&req.method==='POST')return sendJson(res,200,await volunteerCuration.previewMail(body));
        if(url.pathname==='/api/admin/curation/mail/send'&&req.method==='POST')return sendJson(res,200,await volunteerCuration.sendMail(actor,body));
        return sendJson(res,404,{ok:false,error:'Unknown curation action'});
      }
      if(url.pathname==='/api/reviewer/me') {
        const actor=await verifyAdministrativeCaller(req);
        const body=req.method==='POST'?JSON.parse(await readRequestBody(req)||'{}'):{};
        if(!['GET','POST'].includes(req.method))return sendJson(res,405,{ok:false,error:'Method not allowed'});
        return sendJson(res,200,await volunteerCuration.profile(actor,req.method==='POST'?body.scale:undefined));
      }
      const actor=await verifyVolunteerCaller(req);
      if(url.pathname==='/api/curate/me'&&['GET','POST'].includes(req.method)){
        const body=req.method==='POST'?JSON.parse(await readRequestBody(req)||'{}'):{};
        return sendJson(res,200,await volunteerCuration.profile(actor,req.method==='POST'?body.scale:undefined));
      }
      await refreshFootageEventSets();
      if(url.pathname==='/api/curate/events'&&req.method==='GET')return sendJson(res,200,await volunteerCuration.events(actor));
      if(/^\/api\/curate\/events\/[^/]+$/.test(url.pathname)&&req.method==='GET')return sendJson(res,200,await volunteerCuration.event(actor,decodeURIComponent(url.pathname.split('/').at(-1))));
      if(url.pathname==='/api/curate/votes'&&req.method==='POST')return sendJson(res,200,await volunteerCuration.vote(actor,JSON.parse(await readRequestBody(req)||'{}')));
      return sendJson(res,404,{ok:false,error:'Unknown curation action'});
    }catch(error){return sendJson(res,Number(error.statusCode||503),{ok:false,error:error.message});}
  }

  if (isAdministrativeMutationRequest(req, url)) {
    try {
      req.weaverAdmin = await verifyAdministrativeCaller(req);
      console.log("[admin-auth]", {
        email: req.weaverAdmin.email,
        method: req.method,
        path: url.pathname
      });
    } catch (error) {
      return sendJson(res, Number(error.statusCode || 401), {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/internal/catalog-intake/tick" && req.method === "POST") {
    try {
      await verifyVideoPipelineCaller(req);
      const body=JSON.parse(await readRequestBody(req)||'{}');
      if(!body||typeof body!=='object'||Array.isArray(body)||Object.keys(body).some(k=>k!=='dryRun')||body.dryRun!==undefined&&typeof body.dryRun!=='boolean')return sendJson(res,400,{ok:false,error:'Only the dryRun boolean is accepted'});
      const result=await runCatalogIntake({enabled:catalogIntakeEnabled,dryRun:body.dryRun===true,
        store:catalogIntakeStore,loadFeed:()=>getCatalogApprovedExcerptExport(),receiver:catalogIntakeClient});
      console.log('[catalog-intake]',JSON.stringify(result));return sendJson(res,200,result);
    }catch(error){return sendJson(res,Number(error.statusCode||503),{ok:false,error:error.message});}
  }
  if (url.pathname === "/api/internal/video-pipeline/tick" && req.method === "POST") {
    try {
      await verifyVideoPipelineCaller(req);
      await refreshFootageEventSets();
      const payload = JSON.parse(await readRequestBody(req)||"{}");
      return sendJson(res,200,await runVideoPipeline({dryRun:payload.dryRun===true,trigger:"scheduled"}));
    } catch(error) { return sendJson(res,Number(error.statusCode||500),{ok:false,error:error.message}); }
  }
  if (url.pathname === "/api/admin/video-pipeline/run" && req.method === "POST") {
    try {
      await refreshFootageEventSets();
      const payload = JSON.parse(await readRequestBody(req)||"{}");
      return sendJson(res,200,await runVideoPipeline({dryRun:payload.dryRun===true,trigger:"administrator"}));
    } catch(error) {return sendJson(res,500,{ok:false,error:error.message});}
  }
  if (url.pathname === "/api/intake/video-pipeline" && req.method === "GET") {
    try {return sendJson(res,200,await getPublicVideoPipeline(url.searchParams.get("prioritySetId")||""));}
    catch(error){return sendJson(res,503,{ok:false,error:error.message});}
  }
  if (url.pathname === "/health") {
    return sendJson(res, 200, { ok: true, service: "weaver-web" });
  }

  if (url.pathname === "/health/config") {
    return sendJson(res, 200, {
      ok: true,
      service: "weaver-web",
      revision: process.env.K_REVISION || "local",
      authorities: {
        excerptContent: "excerpt_database",
        graphicsLifecycle: "firestore",
        sourceIntake: excerptStorageMode === "sheet" ? "google_sheets" : "weaver_firestore_with_sheet_compatibility",
        downstreamContent: "poetry_please"
      },
      excerptStorage: {
        mode: excerptStorageMode,
        firestoreCollection: "excerptRecords",
        sheetCompatibilityEnabled: true
      },
      firestore: {
        backend: process.env.WEAVER_LEDGER_BACKEND || "sqlite_local",
        projectId: process.env.WEAVER_FIRESTORE_PROJECT_ID || "",
        databaseId: process.env.WEAVER_FIRESTORE_DATABASE_ID || ""
      },
      graphicsQc: {
        activeReadBackend: cleanSheetWhitespace(process.env.WEAVER_GRAPHICS_QC_READ_BACKEND).toLowerCase() === "firestore"
          ? "firestore_queue_cards"
          : "sheets_firestore_composite",
        firestoreReadModel: "structured_query_paginated",
        cleanupReadBackend: cleanSheetWhitespace(process.env.WEAVER_GRAPHICS_CLEANUP_READ_BACKEND).toLowerCase() === "firestore"
          ? "firestore_queue_cards"
          : "sheets_drive_composite"
      },
      routes: {
        approvedExcerptExport: "POST /api/excerpts/approved/export",
        graphicsRequestUpsert: "POST /graphics-handoff/requests",
        graphicsQueue: "GET /graphics-handoff/queue",
        graphicsCompletion: "POST /api/pig/completed-graphics",
        graphicsQcDecision: "POST /api/save-graphics-qc",
        graphicsHandoffRetry: "POST /api/graphics/handoffs/retry",
        stalledPigRecovery: "GET|POST /api/graphics/stalled-pig-recovery",
        repairQueue: "GET /api/repair-requests",
        repairSync: "POST /api/repair-requests/sync",
        repairReconcile: "POST /api/repair-requests/reconcile"
      },
      administratorAuthentication: {
        provider: "google_oauth_access_token",
        enforcedForAdminMutations: true,
        allowedEmailDomains: Array.from(weaverAdminEmailDomains),
        explicitEmailCount: weaverAdminEmails.size
      }
    });
  }

  if (url.pathname === "/api/bootstrap") {
    const reviewQueueIncludeTitles = await getReviewQueueIncludeTitles();
    const { releaseCatalogOptions, releaseCatalogByTitle } = await getReleaseCatalogMetadata();
    return sendJson(res, 200, {
      appName: "Weaver",
      appVersion,
      googleOAuthClientId: defaultGoogleOAuthClientId,
      graphicsExportEnabled: true,
      sheetReadFallbackEnabled: false,
      spreadsheetId,
      sourceSheetName,
      reviewQueueIncludeTitles,
      releaseCatalogOptions,
      releaseCatalogByTitle,
      reviewApiMode: "cloud-run-sheet-proxy",
      contributorInvites: CONTRIBUTOR_INVITES.map(invite => ({
        email: invite.email,
        role: invite.role,
        allowedBooks: Array.isArray(invite.allowedBooks) ? invite.allowedBooks.slice() : []
      })),
      sections: [
        { id: "gathering", label: "Excerpt gathering" },
        { id: "review", label: "Review queue" },
        { id: "corrections", label: "Needs correction" },
        { id: "graphics", label: "Graphics creation queue" }
      ]
    });
  }

  if (url.pathname === "/api/catalog/validate" && req.method === "POST") {
    try {
      const body = await readRequestBody(req);
      const parsed = JSON.parse(body || "{}");
      const records = Array.isArray(parsed.records) ? parsed.records : [];
      const result = await runCatalogValidation(records);
      return sendJson(res, 200, result);
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/intake/options" && req.method === "GET") {
    try {
      const result = await getExcerptGatheringOptionsFromSheets();
      if (result.catalogLookupStatus === "cached_fallback") {
        result.catalogRequestId = getRequestCorrelationId(req);
        console.warn(JSON.stringify({ event: "book_catalog_fallback",
          requestId: result.catalogRequestId, operation: "intake_options" }));
      }
      return sendJson(res, 200, result);
    } catch (error) {
      return sendBookIntakeError(req, res, "intake_options", error);
    }
  }

  if (url.pathname === "/api/intake/catalog/poems" && req.method === "GET") {
    try {
      const result = await getExcerptGatheringPoemsForBook(url.searchParams.get("bookTitle") || "");
      if (result.ok === false && /temporarily unavailable/i.test(result.error || "")) {
        return sendBookIntakeError(req, res, "catalog_poems", new Error(result.error), 503);
      }
      return sendJson(res, 200, result);
    } catch (error) {
      return sendBookIntakeError(req, res, "catalog_poems", error);
    }
  }

  if (url.pathname === "/api/footage/events" || url.pathname.startsWith("/api/footage/events/")) {
    try {
      if (process.env.WEAVER_FOOTAGE_BRIDGE_ENABLED !== "true") return sendJson(res, 503, {ok:false,error:"Footage bridge is not enabled."});
      const caller = await verifyFootageHelperCaller(req, {
        audience: process.env.WEAVER_HELPER_TOKEN_AUDIENCE,
        emails: process.env.WEAVER_HELPER_ALLOWED_EMAILS
      });
      if (req.method === "POST" && ["/api/footage/events", "/api/footage/events/preview"].includes(url.pathname)) {
        const manifest = validateEventManifest(JSON.parse(await readRequestBody(req) || "{}")).manifest;
        await refreshFootageEventSets();
        const target = await resolveEventTarget(manifest, PRIORITY_VIDEO_SETS,
          async set => (await listVideoSetFiles(set)).filter(f => isPriorityVideoFileIncluded(f,set)), footageFileId);
        const receipt = await prepareEventIntake(manifest, getDriveFileMetadata, target);
        if (url.pathname.endsWith("/preview")) return sendJson(res,200,{ok:true,receipt:{...receipt,preview:true}});
        const saved = await syncWeaverRuntimeDb("save_footage_event", {record:{...receipt,submittedBy:caller.email}});
        if (!saved?.ok) return sendJson(res, saved?.conflict ? 409 : 500, {ok:false,error:saved?.error || "Receipt was not saved."});
        const set = footageEventAsSet(saved.record);
        if (saved.record.acceptedCount > 0 && set) PRIORITY_VIDEO_SETS.set(receipt.eventId,set);
        else if (saved.record.mode !== "existing_event") PRIORITY_VIDEO_SETS.delete(receipt.eventId);
        return sendJson(res, 200, {ok:true,receipt:await currentEventReceipt(saved.record,getDriveFileMetadata,verifyFootageReceiptQueue,getFootageEventProgress)});
      }
      if (req.method === "GET" && url.pathname.startsWith("/api/footage/events/")) {
        const eventId = decodeURIComponent(url.pathname.slice("/api/footage/events/".length));
        if (!/^inventory-[a-f0-9]{32}$/.test(eventId)) return sendJson(res,400,{ok:false,error:"Invalid event ID."});
        const result = await syncWeaverRuntimeDb("get_footage_events", {eventId});
        if (!result?.ok) throw new Error(result?.error || "Receipt lookup failed.");
        if (!result.records?.length) return sendJson(res,404,{ok:false,error:"Event has not been sent to Weaver."});
        await refreshFootageEventSets();
        return sendJson(res,200,{ok:true,receipt:await currentEventReceipt(result.records[0],getDriveFileMetadata,verifyFootageReceiptQueue,getFootageEventProgress)});
      }
      return sendJson(res,405,{ok:false,error:"Method not allowed."});
    } catch(error) {
      return sendJson(res,Number(error.statusCode || 400),{ok:false,error:error.message});
    }
  }
  if ((url.pathname.startsWith("/api/intake/") && /(?:video|curation)/.test(url.pathname))
      || url.pathname.startsWith("/api/admin/video-curation")) {
    try { await refreshFootageEventSets(); }
    catch(error) { return sendJson(res,503,{ok:false,error:error.message}); }
  }

  if (url.pathname.startsWith('/api/admin/review-assignments/')) {
    res.setHeader('Cache-Control','no-store');
    try {
      const admin=req.weaverAdmin||await verifyAdministrativeCaller(req);
      await refreshFootageEventSets();
      const action=url.pathname.split('/').at(-1);
      if(req.method==='GET'&&action==='options') return sendJson(res,200,{ok:true,target:5,mailConfigured:Boolean(process.env.MANDRILL_AUTHOR_INVITE_API_KEY),events:[...PRIORITY_VIDEO_SETS.values()].map(s=>({id:s.id,label:s.label})).sort((a,b)=>a.label.localeCompare(b.label))});
      if(req.method==='GET'&&action==='progress') return sendJson(res,200,{ok:true,schemaVersion:1,generatedAt:new Date().toISOString(),batches:await reviewAssignmentService.progress()});
      if(req.method!=='POST'||!['preview','commit','send-unsent'].includes(action)) return sendJson(res,405,{ok:false,error:'Unsupported assignment operation.'});
      const body=await readRequestBody(req);if(body.length>12000) return sendJson(res,413,{ok:false,error:'Assignment request is too large.'});
      const payload=JSON.parse(body||'{}');
      const result=action==='preview'?await reviewAssignmentService.preview(payload):action==='commit'?await reviewAssignmentService.commit(payload,admin.email):await reviewAssignmentService.sendUnsent(payload.batchId);
      return sendJson(res,200,{ok:true,...(action==='send-unsent'?{batch:result}:result)});
    }catch(error){return sendJson(res,Number(error.statusCode||400),{ok:false,error:error.message});}
  }

  if (url.pathname === "/api/intake/priority-video-sets" && req.method === "GET") {
    try {
      return sendJson(res, 200, await getPriorityVideoSetAvailability(url.searchParams.get("reviewerEmail") || ""));
    } catch (error) {
      return sendJson(res, 500, { ok: false, error: error.message });
    }
  }

  if (url.pathname === "/api/intake/video-work" && req.method === "GET") {
    res.setHeader('Cache-Control','no-store');
    try { return sendJson(res,200,await getVideoEventWork()); }
    catch(error){return sendJson(res,503,{ok:false,error:error.message});}
  }

  if (url.pathname === "/api/intake/video-library" && req.method === "GET") {
    try { return sendJson(res,200,await loadVideoReviewLibrary(url.searchParams.get("reviewerEmail")||"",url.searchParams.get("prioritySetId")||"")); }
    catch(error){ return sendJson(res,500,{ok:false,error:error.message}); }
  }

  if (url.pathname === "/api/intake/video-playlist" && req.method === "GET") {
    try {
      const prioritySetId = url.searchParams.get("prioritySetId") || "";
      const result = prioritySetId
        ? await loadPriorityVideoSet(prioritySetId, url.searchParams.get("reviewerEmail") || "")
        : await loadVideoPlaylistFromFormUrl(url.searchParams.get("formUrl") || "");
      return sendJson(res, 200, result);
    } catch (error) {
      return sendJson(res, 500, { ok: false, error: error.message });
    }
  }

  if (url.pathname === "/api/intake/video-progress" && req.method === "GET") {
    try {
      await verifyProgressExportCaller(req, verifyAdministrativeCaller);
      return sendJson(res, 200, await loadPriorityVideoProgress());
    } catch (error) {
      return sendJson(res, Number(error.statusCode || 500), {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/intake/video-progress/export" && req.method === "GET") {
    try {
      await verifyProgressExportCaller(req, verifyAdministrativeCaller);
      const reviewerEmail = cleanSheetWhitespace(url.searchParams.get("reviewerEmail")).toLowerCase();
      const prioritySetId = cleanSheetWhitespace(url.searchParams.get("prioritySetId"));
      if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(reviewerEmail)) {
        return sendJson(res, 400, { ok: false, error: "valid_reviewer_email_required" });
      }
      if (prioritySetId && !PRIORITY_VIDEO_SETS.has(prioritySetId)) {
        return sendJson(res, 400, { ok: false, error: "unknown_priority_set" });
      }
      return sendJson(res, 200, await loadPriorityVideoAssignmentExport(reviewerEmail, prioritySetId));
    } catch (error) {
      return sendJson(res, Number(error.statusCode || 500), { ok: false, error: error.message });
    }
  }

  if (url.pathname === "/api/admin/video-curation-candidates/receiver" && req.method === "GET") {
    try {
      await verifyAdministrativeCaller(req);
      return sendJson(res, 200, await inspectVideoReceiverState(
        cleanSheetWhitespace(url.searchParams.get("prioritySetId")),
        cleanSheetWhitespace(url.searchParams.get("sourceFileId"))));
    } catch (error) {
      return sendJson(res, Number(error.statusCode || 502), { ok: false, error: error.message });
    }
  }

  if (url.pathname === "/api/admin/video-curation-candidates" && req.method === "GET") {
    try {
      await verifyAdministrativeCaller(req);
      return sendJson(res, 200, await getVideoCurationCandidates());
    } catch (error) {
      return sendJson(res, Number(error.statusCode || 500), { ok: false, error: error.message });
    }
  }

  if (url.pathname === "/api/admin/video-media-resolutions" && req.method === "GET") {
    try { await verifyAdministrativeCaller(req); return sendJson(res,200,{ok:true,records:await videoResolutionService.read()}); }
    catch(error){return sendJson(res,Number(error.statusCode||503),{ok:false,error:error.message});}
  }
  if (["/api/admin/video-media-links","/api/admin/video-media-scope"].includes(url.pathname) && req.method === "POST") {
    try {
      const admin=req.weaverAdmin||await verifyAdministrativeCaller(req),payload=JSON.parse(await readRequestBody(req)||"{}");
      const result=url.pathname.endsWith("media-links")?await videoResolutionService.saveLinks(payload,admin.email):await videoResolutionService.saveScope(payload,admin.email);
      invalidateQueueSnapshots();return sendJson(res,200,result);
    }catch(error){return sendJson(res,Number(error.statusCode||409),{ok:false,error:error.message});}
  }

  if (url.pathname === "/api/admin/video-curation-gates" && req.method === "POST") {
    try {
      const admin = req.weaverAdmin || await verifyAdministrativeCaller(req);
      const payload = JSON.parse(await readRequestBody(req) || "{}");
      return sendJson(res, 200, await saveVideoCurationGate(payload, admin.email));
    } catch (error) {
      return sendJson(res, Number(error.statusCode || 500), { ok: false, error: error.message });
    }
  }

  if (url.pathname === "/api/admin/video-curation-gates/identity" && req.method === "POST") {
    try {
      const admin = req.weaverAdmin || await verifyAdministrativeCaller(req);
      const payload = JSON.parse(await readRequestBody(req) || "{}");
      return sendJson(res, 200, await resolveVideoCurationIdentity(payload, admin.email));
    } catch (error) {
      return sendJson(res, Number(error.statusCode || 409), { ok: false, error: error.message });
    }
  }

  if (url.pathname === "/api/admin/video-curation-gates/handoff" && req.method === "POST") {
    try {
      await verifyAdministrativeCaller(req);
      const payload = JSON.parse(await readRequestBody(req) || "{}");
      const result = await handoffVideoCurationGate(payload);
      return sendJson(res, result.ok ? 200 : 502, result);
    } catch (error) {
      return sendJson(res, Number(error.statusCode || 500), { ok: false, error: error.message });
    }
  }

  if (url.pathname === "/api/admin/video-curation-gates/context" && req.method === "POST") {
    try {
      await verifyAdministrativeCaller(req);
      const payload = JSON.parse(await readRequestBody(req) || "{}");
      return sendJson(res, 200, await deliverVideoReviewContext(payload));
    } catch (error) {
      return sendJson(res, Number(error.statusCode || 502), { ok: false, error: error.message });
    }
  }

  if (url.pathname === "/api/admin/video-curation-gates/receipt" && req.method === "POST") {
    try {
      const admin = req.weaverAdmin || await verifyAdministrativeCaller(req);
      const payload = JSON.parse(await readRequestBody(req) || "{}");
      return sendJson(res, 200, await refreshVideoCurationReceipt(payload, admin.email));
    } catch (error) {
      return sendJson(res, Number(error.statusCode || 400), { ok: false, error: error.message });
    }
  }

  if (url.pathname === "/api/intake/video-review" && req.method === "POST") {
    try {
      // Authenticate before parsing input or invoking any storage/pipeline work.
      const principal = await verifyVideoReviewer(req);
      const body = await readRequestBody(req);
      const parsed = JSON.parse(body || "{}");
      const result = principal.kind==='curator'?await volunteerCuration.vote(principal,parsed)
        :await acceptVideoReview(req, parsed, {verify:async()=>principal,save:savePriorityVideoReview});
      return sendJson(res, 200, result);
    } catch (error) {
      return sendJson(res, Number(error.statusCode || 400), { ok: false, error: error.message });
    }
  }

  if (url.pathname === "/api/intake/submit" && req.method === "POST") {
    try {
      const body = await readRequestBody(req);
      const parsed = JSON.parse(body || "{}");
      assertContributorIntakeAccess(parsed);
      const result = await appendExcerptGatheringRow(parsed);
      invalidateQueueSnapshots();
      return sendJson(res, 200, result);
    } catch (error) {
      return sendBookIntakeError(req, res, "intake_submit", error);
    }
  }

  if (url.pathname === "/api/review/pending-records" && req.method === "GET") {
    try {
      const result = await getPendingRecordsFromSheets();
      return sendJson(res, 200, result);
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/excerpts/approved" && req.method === "GET") {
    try {
      const format = url.searchParams.get("format") || "";
      if (format && format !== "catalog-v2") throw adminAuthError("Unsupported excerpt export format", 400);
      const result = await (format === "catalog-v2" ? getCatalogApprovedExcerptExport : getApprovedExcerptsExportFromSheets)({
        since: url.searchParams.get("since") || ""
      });
      return sendJson(res, 200, result);
    } catch (error) {
      return sendJson(res, error.statusCode || 500, {
        ok: false,
        error: error.message,
        ...(error.coverage ? { sourceCoverage: error.coverage } : {})
      });
    }
  }

  if (url.pathname === "/api/excerpts/approved/export" && req.method === "POST") {
    try {
      const body = await readRequestBody(req);
      const parsed = JSON.parse(body || "{}");
      const format = parsed.format || "";
      if (format && format !== "catalog-v2") throw adminAuthError("Unsupported excerpt export format", 400);
      const result = await (format === "catalog-v2" ? getCatalogApprovedExcerptExport : getApprovedExcerptsExportFromSheets)({
        since: parsed.since || ""
      });
      if (format !== "catalog-v2" && cleanSheetWhitespace(parsed.sourceImportId)) {
        result.sourceImportId = cleanSheetWhitespace(parsed.sourceImportId);
      }
      return sendJson(res, 200, result);
    } catch (error) {
      return sendJson(res, error.statusCode || 500, {
        ok: false,
        error: error.message,
        ...(error.coverage ? { sourceCoverage: error.coverage } : {})
      });
    }
  }

  if (url.pathname === "/api/excerpts/handoffs" && req.method === "GET") {
    try {
      const statuses = (url.searchParams.get("status") || "")
        .split(",")
        .map(value => value.trim())
        .filter(Boolean);
      const recordIds = (url.searchParams.get("recordIds") || "")
        .split(",")
        .map(value => value.trim())
        .filter(Boolean);
      const result = await getExcerptHandoffRecords({ recordIds, statuses });
      return sendJson(res, 200, result);
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/excerpts/handoffs/receipt" && req.method === "GET") {
    try {
      const actor = await verifyAdministrativeCaller(req);
      return sendJson(res, 200, await inspectExcerptHandoffReceipt(cleanSheetWhitespace(url.searchParams.get("recordId")), actor.email));
    } catch (error) {
      return sendJson(res, error.statusCode || error.status || 409, { ok: false, error: error.message });
    }
  }

  if (url.pathname === "/api/excerpts/handoffs/reconcile" && req.method === "POST") {
    try {
      const actor = req.weaverAdmin || await verifyAdministrativeCaller(req);
      const parsed = JSON.parse(await readRequestBody(req) || "{}");
      return sendJson(res, 200, await inspectExcerptHandoffReceipt(cleanSheetWhitespace(parsed.recordId), actor.email, true));
    } catch (error) {
      return sendJson(res, error.statusCode || error.status || 409, { ok: false, error: error.message });
    }
  }

  if (url.pathname === "/api/excerpts/handoffs/retry" && req.method === "POST") {
    try {
      const body = await readRequestBody(req);
      const parsed = JSON.parse(body || "{}");
      const recordIds = Array.isArray(parsed.recordIds) ? parsed.recordIds : [];
      const statuses = Array.isArray(parsed.statuses) ? parsed.statuses : ["queued", "failed"];
      const actor = req.weaverAdmin || await verifyAdministrativeCaller(req);
      const result = await retryExcerptHandoffs({ recordIds, statuses, checkedBy:actor.email });
      return sendJson(res, 200, result);
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/excerpts/handoffs/backfill-approved" && req.method === "POST") {
    try {
      const body = await readRequestBody(req);
      const parsed = JSON.parse(body || "{}");
      const since = cleanSheetWhitespace(parsed.since);
      const sourceRecordIds = Array.isArray(parsed.sourceRecordIds) ? parsed.sourceRecordIds : [];
      const result = await backfillApprovedExcerptHandoffs({ since, sourceRecordIds });
      return sendJson(res, 200, result);
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/review/excerpts" && req.method === "GET") {
    try {
      const result = await getPendingExcerptsForBookFromSheets(url.searchParams.get("bookTitle") || "");
      return sendJson(res, 200, result);
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/review/video-excerpt-progress" && req.method === "GET") {
    try {
      return sendJson(res, 200, await getVideoExcerptApprovalProgressFromSheets());
    } catch (error) {
      return sendJson(res, 500, { ok: false, error: error.message });
    }
  }

  if (url.pathname === "/api/review/correction-books" && req.method === "GET") {
    try {
      const result = await getCorrectionBooksFromSheets();
      return sendJson(res, 200, result);
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/review/corrections" && req.method === "GET") {
    try {
      const result = await getCorrectionsForBookFromSheets(url.searchParams.get("bookTitle") || "");
      return sendJson(res, 200, result);
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/review/graphics-books" && req.method === "GET") {
    try {
      const result = await getGraphicsBooksFromSheets(url.searchParams.get("mode") || "");
      return sendJson(res, 200, result);
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/review/graphics-records" && req.method === "GET") {
    try {
      const result = await getGraphicsRecordsForBookFromSheets(
        url.searchParams.get("bookTitle") || "",
        url.searchParams.get("mode") || ""
      );
      return sendJson(res, 200, result);
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/pig/graphics-request-books" && req.method === "GET") {
    try {
      const filterMode = url.searchParams.get("filter") || "all";
      const books = await getPigGraphicsRequestBooks(filterMode);
      return sendJson(res, 200, {
        ok: true,
        version: `${appVersion}-service-account`,
        filter: cleanSheetWhitespace(filterMode).toLowerCase() || "all",
        books
      });
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/pig/graphics-requests" && req.method === "GET") {
    try {
      const filterMode = url.searchParams.get("filter") || "all";
      const requestedBookTitle = url.searchParams.get("bookTitle") || "";
      const requests = await getPigGraphicsRequestSummaries(filterMode, requestedBookTitle);
      return sendJson(res, 200, {
        ok: true,
        version: `${appVersion}-service-account`,
        filter: cleanSheetWhitespace(filterMode).toLowerCase() || "all",
        requests
      });
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/pig/graphics-request-records" && req.method === "GET") {
    try {
      const filterMode = url.searchParams.get("filter") || "all";
      const requestedBookTitle = url.searchParams.get("bookTitle") || "";
      let requests = await getPigGraphicsRequests(filterMode);
      if (cleanSheetWhitespace(requestedBookTitle)) {
        const requestedKey = normalizeBookKey(requestedBookTitle);
        requests = requests.filter(record => normalizeBookKey(record.bookTitle) === requestedKey);
      }
      return sendJson(res, 200, {
        ok: true,
        version: `${appVersion}-service-account`,
        filter: cleanSheetWhitespace(filterMode).toLowerCase() || "all",
        requests
      });
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/graphics-handoff/requests" && req.method === "POST") {
    try {
      const body = await readRequestBody(req);
      const parsed = JSON.parse(body || "{}");
      const requests = Array.isArray(parsed.requests)
        ? parsed.requests
        : (parsed.graphicsRequestId || parsed.request ? [parsed.request || parsed] : []);
      const result = await syncWeaverRuntimeDb("upsert_handoff_requests", { requests });
      console.log("[graphics-handoff] upsert", {
        count: Number(result.count || 0),
        requestIds: (result.records || []).map(record => record.graphicsRequestId)
      });
      return sendJson(res, result.ok ? 200 : 400, result);
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/graphics-handoff/queue" && req.method === "GET") {
    const requestId = getRequestCorrelationId(req);
    const startedAt = performance.now();
    const limit = parseInt(url.searchParams.get("limit") || "100", 10) || 100;
    const cursor = Math.max(0, parseInt(url.searchParams.get("cursor") || "0", 10) || 0);
      const filterMode = url.searchParams.get("filter") || "all";
      const normalizedFilterMode = cleanSheetWhitespace(filterMode).toLowerCase() || "all";
      const contentTypeFilter = cleanSheetWhitespace(url.searchParams.get("contentType")).toUpperCase();
      try {
      if (contentTypeFilter && !["QI", "FPI"].includes(contentTypeFilter)) {
        throw new Error("contentType must be QI or FPI");
      }
      const refreshSource = ["1", "true", "yes"].includes(cleanSheetWhitespace(url.searchParams.get("refresh")).toLowerCase());
      if ((!refreshSource || ["current_titles", "current_titles_held", "all"].includes(normalizedFilterMode)) && normalizedFilterMode !== "coverage_needs") {
        const ledgerStartedAt = performance.now();
        const [ledgerResult, qiCoverage] = await Promise.all([syncWeaverRuntimeDb("get_handoff_queue", {
          limit,
          cursor,
          filter: normalizedFilterMode === "current_titles_held" ? "current_titles" : normalizedFilterMode,
          contentType: contentTypeFilter
        }), ["current_titles", "current_titles_held", "all"].includes(normalizedFilterMode)
          ? fetchPoetryPleaseQiCoverageCounts()
          : Promise.resolve(null)]);
        const dbElapsedMs = performance.now() - ledgerStartedAt;
        const records = applyCurrentTitlesQiHold(
          Array.isArray(ledgerResult?.records) ? ledgerResult.records : [], normalizedFilterMode, qiCoverage
        );
        const result = {
          ok: Boolean(ledgerResult?.ok),
          filter: normalizedFilterMode,
          contentType: contentTypeFilter,
          source: "firestore",
          nextCursor: cleanSheetWhitespace(ledgerResult?.nextCursor),
          qiCoverage: qiCoverage ? { ok: qiCoverage.ok, target: CURRENT_TITLES_QI_TARGET, error: qiCoverage.error || "", snapshotMeta: qiCoverage.snapshotMeta || null } : null,
          records
        };
        const serializeStartedAt = performance.now();
        const responseBody = JSON.stringify(result, null, 2);
        const serializeElapsedMs = performance.now() - serializeStartedAt;
        const totalElapsedMs = performance.now() - startedAt;
        console.log("[graphics-handoff/queue]", {
          requestId,
          url: req.url,
          filter: normalizedFilterMode,
          limit,
          cursor,
          source: "firestore",
          statusCode: result.ok ? 200 : 400,
          recordCount: records.length,
          handlerElapsedMs: Number(totalElapsedMs.toFixed(1)),
          dbElapsedMs: Number(dbElapsedMs.toFixed(1)),
          serializationElapsedMs: Number(serializeElapsedMs.toFixed(1))
        });
        res.writeHead(result.ok ? 200 : 400, {
          "Content-Type": "application/json; charset=utf-8",
          "X-Request-Id": requestId,
          "Server-Timing": [
            "queue_build;dur=0.0",
            `db;dur=${dbElapsedMs.toFixed(1)}`,
            `serialize;dur=${serializeElapsedMs.toFixed(1)}`,
            `total;dur=${totalElapsedMs.toFixed(1)}`
          ].join(", "),
          "X-Weaver-Timings": `queue_build=0.0;db=${dbElapsedMs.toFixed(1)};serialize=${serializeElapsedMs.toFixed(1)};total=${totalElapsedMs.toFixed(1)}`
        });
        res.end(responseBody);
        return;
      }
        const queueBuildStartedAt = performance.now();
      const coverageNeeds = normalizedFilterMode === "coverage_needs"
        ? await getCoverageNeedsView(filterMode)
        : null;
      const actionableRecords = coverageNeeds
        ? coverageNeeds.records
        : (normalizedFilterMode === "rework"
          ? await getPigReworkRequests(filterMode)
          : await getPigGraphicsRequests(filterMode));
      const queueBuildElapsedMs = performance.now() - queueBuildStartedAt;
      const laneRecords = contentTypeFilter
        ? actionableRecords.filter(record => cleanSheetWhitespace(record.contentType || record.imageType).toUpperCase() === contentTypeFilter)
        : actionableRecords;
      const selectedRecords = laneRecords.slice(0, limit);
      const queueLedgerRequests = selectedRecords
        .map(buildGraphicsHandoffLedgerRequest)
        .filter(request => cleanSheetWhitespace(request.graphicsRequestId));
      const ledgerSyncStartedAt = performance.now();
      let records = [];
      if (coverageNeeds) {
        records = selectedRecords.map(record => ({
          ...record,
          handoffLedger: true
        }));
      } else if (normalizedFilterMode === "rework") {
        records = selectedRecords.map(record => ({
          ...record,
          handoffLedger: true
        }));
      } else if (queueLedgerRequests.length) {
        await syncWeaverRuntimeDb("upsert_handoff_requests", { requests: queueLedgerRequests }).catch(() => null);
        const ledgerResult = await syncWeaverRuntimeDb("get_handoff_requests", {
          graphicsRequestIds: queueLedgerRequests.map(request => request.graphicsRequestId)
        }).catch(() => ({ ok: false, records: [] }));
        const ledgerByRequestId = Object.fromEntries(
          (Array.isArray(ledgerResult?.records) ? ledgerResult.records : [])
            .map(record => [cleanSheetWhitespace(record.graphicsRequestId), record])
            .filter(([graphicsRequestId]) => graphicsRequestId)
        );
        records = queueLedgerRequests.map(request => {
          const existing = ledgerByRequestId[request.graphicsRequestId];
          if (existing) {
            return {
              ...existing,
              handoffLedger: true
            };
          }
          return {
            graphicsRequestId: request.graphicsRequestId,
            sourceSystem: request.sourceSystem,
            sourceStatus: request.sourceStatus,
            sourcePayload: request.sourcePayload,
            handoffStatus: "requested",
            pigStatus: "not_started",
            qcStatus: "not_sent",
            handoffLedger: true
          };
        });
      }
      const dbElapsedMs = performance.now() - ledgerSyncStartedAt;
      const result = {
        ok: true,
        filter: normalizedFilterMode,
        contentType: contentTypeFilter,
        poetryPleaseCoverage: coverageNeeds?.poetryPleaseCoverage || null,
        records
      };
      const serializeStartedAt = performance.now();
      const responseBody = JSON.stringify(result, null, 2);
      const serializeElapsedMs = performance.now() - serializeStartedAt;
      const totalElapsedMs = performance.now() - startedAt;
      const recordCount = Array.isArray(result?.records) ? result.records.length : 0;
      console.log("[graphics-handoff/queue]", {
        requestId,
        url: req.url,
        filter: normalizedFilterMode,
        limit,
        statusCode: result.ok ? 200 : 400,
        recordCount,
        handlerElapsedMs: Number(totalElapsedMs.toFixed(1)),
        queueBuildElapsedMs: Number(queueBuildElapsedMs.toFixed(1)),
        dbElapsedMs: Number(dbElapsedMs.toFixed(1)),
        serializationElapsedMs: Number(serializeElapsedMs.toFixed(1))
      });
      res.writeHead(result.ok ? 200 : 400, {
        "Content-Type": "application/json; charset=utf-8",
        "X-Request-Id": requestId,
        "Server-Timing": [
          `queue_build;dur=${queueBuildElapsedMs.toFixed(1)}`,
          `db;dur=${dbElapsedMs.toFixed(1)}`,
          `serialize;dur=${serializeElapsedMs.toFixed(1)}`,
          `total;dur=${totalElapsedMs.toFixed(1)}`
        ].join(", "),
        "X-Weaver-Timings": `queue_build=${queueBuildElapsedMs.toFixed(1)};db=${dbElapsedMs.toFixed(1)};serialize=${serializeElapsedMs.toFixed(1)};total=${totalElapsedMs.toFixed(1)}`
      });
      res.end(responseBody);
      return;
    } catch (error) {
      const totalElapsedMs = performance.now() - startedAt;
      console.error("[graphics-handoff/queue]", {
        requestId,
        url: req.url,
        filter: normalizedFilterMode,
        limit,
        handlerElapsedMs: Number(totalElapsedMs.toFixed(1)),
        error: error.message
      });
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/graphics-handoff/books" && req.method === "GET") {
    const requestId = getRequestCorrelationId(req);
    const startedAt = performance.now();
      const filterMode = url.searchParams.get("filter") || "all";
      const normalizedFilterMode = cleanSheetWhitespace(filterMode).toLowerCase() || "all";
      try {
      const refreshSource = ["1", "true", "yes"].includes(cleanSheetWhitespace(url.searchParams.get("refresh")).toLowerCase());
      if ((!refreshSource || ["current_titles", "current_titles_held", "all"].includes(normalizedFilterMode)) && normalizedFilterMode !== "coverage_needs") {
        const ledgerStartedAt = performance.now();
        const [firstPage, qiCoverage] = await Promise.all([syncWeaverRuntimeDb("get_handoff_queue", {
          limit: 500,
          cursor: 0,
          filter: normalizedFilterMode === "current_titles_held" ? "current_titles" : normalizedFilterMode
        }), ["current_titles", "current_titles_held", "all"].includes(normalizedFilterMode)
          ? fetchPoetryPleaseQiCoverageCounts()
          : Promise.resolve(null)]);
        const ledgerRecords = Array.isArray(firstPage?.records) ? [...firstPage.records] : [];
        let nextCursor = cleanSheetWhitespace(firstPage?.nextCursor);
        while (nextCursor) {
          const page = await syncWeaverRuntimeDb("get_handoff_queue", {
            limit: 500,
            cursor: Number(nextCursor),
            filter: normalizedFilterMode === "current_titles_held" ? "current_titles" : normalizedFilterMode
          });
          if (!page?.ok || !Array.isArray(page.records)) {
            throw new Error(page?.error || "Graphics handoff book list page failed");
          }
          ledgerRecords.push(...page.records);
          const followingCursor = cleanSheetWhitespace(page.nextCursor);
          if (followingCursor && Number(followingCursor) <= Number(nextCursor)) {
            throw new Error("Graphics handoff book list cursor did not advance");
          }
          nextCursor = followingCursor;
        }
        const dbElapsedMs = performance.now() - ledgerStartedAt;
        const records = applyCurrentTitlesQiHold(
          ledgerRecords, normalizedFilterMode, qiCoverage
        );
        const books = summarizeGraphicsHandoffBooks(records);
        const result = {
          ok: Boolean(firstPage?.ok),
          filter: normalizedFilterMode,
          source: "firestore",
          poetryPleaseCoverage: null,
          qiCoverage: qiCoverage ? { ok: qiCoverage.ok, target: CURRENT_TITLES_QI_TARGET, error: qiCoverage.error || "" } : null,
          books
        };
        const serializeStartedAt = performance.now();
        const responseBody = JSON.stringify(result, null, 2);
        const serializeElapsedMs = performance.now() - serializeStartedAt;
        const totalElapsedMs = performance.now() - startedAt;
        console.log("[graphics-handoff/books]", {
          requestId,
          url: req.url,
          filter: result.filter,
          source: "firestore",
          statusCode: result.ok ? 200 : 400,
          bookCount: books.length,
          handlerElapsedMs: Number(totalElapsedMs.toFixed(1)),
          dbElapsedMs: Number(dbElapsedMs.toFixed(1)),
          serializationElapsedMs: Number(serializeElapsedMs.toFixed(1))
        });
        res.writeHead(result.ok ? 200 : 400, {
          "Content-Type": "application/json; charset=utf-8",
          "X-Request-Id": requestId,
          "Server-Timing": [
            "queue_build;dur=0.0",
            `db;dur=${dbElapsedMs.toFixed(1)}`,
            `serialize;dur=${serializeElapsedMs.toFixed(1)}`,
            `total;dur=${totalElapsedMs.toFixed(1)}`
          ].join(", "),
          "X-Weaver-Timings": `queue_build=0.0;db=${dbElapsedMs.toFixed(1)};serialize=${serializeElapsedMs.toFixed(1)};total=${totalElapsedMs.toFixed(1)}`
        });
        res.end(responseBody);
        return;
      }
        const queueBuildStartedAt = performance.now();
      const coverageNeeds = normalizedFilterMode === "coverage_needs"
        ? await getCoverageNeedsView(filterMode)
        : null;
      const actionableRecords = coverageNeeds
        ? coverageNeeds.records
        : (normalizedFilterMode === "rework"
          ? await getPigReworkRequests(filterMode)
          : await getPigGraphicsRequests(filterMode));
      const queueBuildElapsedMs = performance.now() - queueBuildStartedAt;
      const dbStartedAt = performance.now();
      const books = coverageNeeds
        ? coverageNeeds.books
        : summarizeGraphicsHandoffBooks(actionableRecords);
      const dbElapsedMs = performance.now() - dbStartedAt;
      const result = {
        ok: true,
        filter: normalizedFilterMode,
        poetryPleaseCoverage: coverageNeeds?.poetryPleaseCoverage || null,
        books
      };
      const serializeStartedAt = performance.now();
      const responseBody = JSON.stringify(result, null, 2);
      const serializeElapsedMs = performance.now() - serializeStartedAt;
      const totalElapsedMs = performance.now() - startedAt;
      console.log("[graphics-handoff/books]", {
        requestId,
        url: req.url,
        filter: result.filter,
        statusCode: 200,
        bookCount: books.length,
        handlerElapsedMs: Number(totalElapsedMs.toFixed(1)),
        queueBuildElapsedMs: Number(queueBuildElapsedMs.toFixed(1)),
        dbElapsedMs: Number(dbElapsedMs.toFixed(1)),
        serializationElapsedMs: Number(serializeElapsedMs.toFixed(1))
      });
      res.writeHead(200, {
        "Content-Type": "application/json; charset=utf-8",
        "X-Request-Id": requestId,
        "Server-Timing": [
          `queue_build;dur=${queueBuildElapsedMs.toFixed(1)}`,
          `db;dur=${dbElapsedMs.toFixed(1)}`,
          `serialize;dur=${serializeElapsedMs.toFixed(1)}`,
          `total;dur=${totalElapsedMs.toFixed(1)}`
        ].join(", "),
        "X-Weaver-Timings": `queue_build=${queueBuildElapsedMs.toFixed(1)};db=${dbElapsedMs.toFixed(1)};serialize=${serializeElapsedMs.toFixed(1)};total=${totalElapsedMs.toFixed(1)}`
      });
      res.end(responseBody);
      return;
    } catch (error) {
      const totalElapsedMs = performance.now() - startedAt;
      console.error("[graphics-handoff/books]", {
        requestId,
        url: req.url,
        filter: cleanSheetWhitespace(filterMode).toLowerCase() || "all",
        handlerElapsedMs: Number(totalElapsedMs.toFixed(1)),
        error: error.message
      });
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/graphics-handoff/status" && req.method === "GET") {
    try {
      const result = await syncWeaverRuntimeDb("get_handoff_queue", { limit: 25 });
      return sendJson(res, result.ok ? 200 : 400, {
        ok: result.ok,
        version: `${appVersion}-service-account`,
        openCount: Array.isArray(result.records) ? result.records.length : 0,
        sample: result.records || []
      });
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  const handoffMatch = url.pathname.match(/^\/graphics-handoff\/([^/]+)(?:\/(claim))?$/);
  if (handoffMatch && req.method === "GET" && !handoffMatch[2]) {
    try {
      const result = await syncWeaverRuntimeDb("get_handoff_request", {
        graphicsRequestId: decodeURIComponent(handoffMatch[1])
      });
      return sendJson(res, result.ok ? 200 : 404, result);
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (handoffMatch && req.method === "POST" && handoffMatch[2] === "claim") {
    try {
      const body = await readRequestBody(req);
      const parsed = JSON.parse(body || "{}");
      const graphicsRequestId = decodeURIComponent(handoffMatch[1]);
      const result = await syncWeaverRuntimeDb("claim_handoff_request", {
        graphicsRequestId,
        claimedBy: parsed.claimedBy || parsed.worker || "P.I.G."
      });
      console.log("[graphics-handoff] claim", { graphicsRequestId, ok: result.ok });
      return sendJson(res, result.ok ? 200 : 400, result);
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (handoffMatch && req.method === "PATCH" && !handoffMatch[2]) {
    try {
      const body = await readRequestBody(req);
      const parsed = JSON.parse(body || "{}");
      const graphicsRequestId = decodeURIComponent(handoffMatch[1]);
      const result = await syncWeaverRuntimeDb("patch_handoff_request", {
        graphicsRequestId,
        update: parsed.update && typeof parsed.update === "object" ? parsed.update : parsed
      });
      console.log("[graphics-handoff] update", {
        graphicsRequestId,
        handoffStatus: result.record?.handoffStatus,
        pigStatus: result.record?.pigStatus,
        qcStatus: result.record?.qcStatus
      });
      return sendJson(res, result.ok ? 200 : 400, result);
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/poetry-please/qc-approved-graphics/books" && req.method === "GET") {
    try {
      const books = await getPoetryPleaseApprovedGraphicBooks();
      return sendJson(res, 200, {
        ok: true,
        version: `${appVersion}-service-account`,
        books
      });
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/poetry-please/qc-approved-graphics" && req.method === "GET") {
    try {
      const bookTitle = url.searchParams.get("bookTitle") || "";
      const records = await getPoetryPleaseApprovedGraphics(bookTitle);
      return sendJson(res, 200, {
        ok: true,
        version: `${appVersion}-service-account`,
        records
      });
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/graphics/rework-request" && req.method === "POST") {
    try {
      const body = await readRequestBody(req);
      const parsed = JSON.parse(body || "{}");
      const records = Array.isArray(parsed.records) ? parsed.records : [];
      const note = String(parsed.note || "");
      const result = await createManualGraphicsReworkRequests(records, note);
      return sendJson(res, result.ok ? 200 : 400, result);
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/graphics/handoffs/retry" && req.method === "POST") {
    try {
      const body = await readRequestBody(req);
      const parsed = JSON.parse(body || "{}");
      const records = Array.isArray(parsed?.records) ? parsed.records : [];
      const result = await retryFailedGraphicsHandoffs(records);
      return sendJson(res, 200, {
        ok: true,
        version: `${appVersion}-service-account`,
        ...result
      });
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/graphics/stalled-pig-recovery" && ["GET", "POST"].includes(req.method)) {
    try {
      const parsed = req.method === "POST"
        ? JSON.parse(await readRequestBody(req) || "{}")
        : {};
      const startAt = cleanSheetWhitespace(parsed.startAt || url.searchParams.get("startAt"));
      const endBefore = cleanSheetWhitespace(parsed.endBefore || url.searchParams.get("endBefore"));
      const graphicsRequestIds = Array.isArray(parsed.graphicsRequestIds)
        ? parsed.graphicsRequestIds
        : [];
      const result = await syncWeaverRuntimeDb("recover_stalled_pig_requests", {
        startAt,
        endBefore,
        graphicsRequestIds,
        apply: req.method === "POST" && parsed.apply === true
      });
      return sendJson(res, result.ok ? 200 : 400, {
        version: `${appVersion}-service-account`,
        ...result
      });
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/repair-requests" && req.method === "GET") {
    try {
      const statuses = cleanSheetWhitespace(url.searchParams.get("status"))
        .split(",")
        .map(value => value.trim())
        .filter(Boolean);
      const result = await syncWeaverRuntimeDb("list_repair_requests", {
        statuses,
        limit: Math.max(1, Math.min(parseInt(url.searchParams.get("limit") || "200", 10) || 200, 500))
      });
      return sendJson(res, result.ok ? 200 : 500, {
        version: `${appVersion}-service-account`,
        ...result
      });
    } catch (error) {
      return sendJson(res, 500, { ok: false, error: error.message });
    }
  }

  if (url.pathname === "/api/repair-requests/notify" && req.method === "POST") {
    if (!isPoetryPleaseNotification(req)) {
      return sendJson(res, 401, { ok: false, error: "invalid_api_key" });
    }
    try {
      const body = JSON.parse(await readRequestBody(req) || "{}");
      const repairRequestId = cleanSheetWhitespace(body.repairRequestId);
      if (!repairRequestId) {
        return sendJson(res, 400, { ok: false, error: "repair_request_id_required" });
      }
      const result = await syncPoetryPleaseRepairRequests({ repairRequestId });
      return sendJson(res, result.ok ? 200 : 502, {
        version: `${appVersion}-service-account`,
        ...result
      });
    } catch (error) {
      return sendJson(res, 500, { ok: false, error: error.message });
    }
  }

  if (url.pathname === "/api/repair-requests/sync" && req.method === "POST") {
    try {
      const body = await readRequestBody(req);
      const parsed = JSON.parse(body || "{}");
      const result = await syncPoetryPleaseRepairRequests({
        repairRequestId: parsed.repairRequestId || "",
        limit: parsed.limit || 1,
        allowBulk: parsed.allowBulk === true
      });
      return sendJson(res, result.ok ? 200 : 502, {
        version: `${appVersion}-service-account`,
        ...result
      });
    } catch (error) {
      return sendJson(res, 500, { ok: false, error: error.message });
    }
  }

  if (url.pathname === "/api/repair-requests/reconcile" && req.method === "POST") {
    try {
      const result = await reconcilePoetryPleaseRepairRequests();
      return sendJson(res, result.ok ? 200 : 502, {
        version: `${appVersion}-service-account`,
        ...result
      });
    } catch (error) {
      return sendJson(res, 500, { ok: false, error: error.message });
    }
  }

  const repairStatusRetryMatch = url.pathname.match(/^\/api\/repair-requests\/([^/]+)\/retry-status$/);
  if (repairStatusRetryMatch && req.method === "POST") {
    try {
      const repairRequestId = decodeURIComponent(repairStatusRetryMatch[1]);
      const listed = await syncWeaverRuntimeDb("list_repair_requests", { limit: 500 });
      const record = (listed.records || []).find(item => (
        cleanSheetWhitespace(item.poetryPleaseRepairRequestId) === repairRequestId
      ));
      if (!record) {
        return sendJson(res, 404, { ok: false, error: "repair_request_not_found" });
      }
      if (cleanSheetWhitespace(record.weaverRepairStatus).toLowerCase() === "blocked") {
        return sendJson(res, 409, { ok: false, error: record.blockedReason || "repair_request_blocked" });
      }
      const hasReplacement = Boolean(cleanSheetWhitespace(record.replacementAssetLink));
      const status = hasReplacement ? "returned" : "in_progress";
      const structured = hasReplacement ? await buildPoetryPleaseRepairReturn(record, repairRequestId) : {};
      const note = hasReplacement
        ? [
            `Replacement ${structured.replacementAssetId || "asset"}`,
            structured.replacementAssetLink,
            `Weaver/P.I.G. job ${cleanSheetWhitespace(record.pigJobId)}`
          ].filter(Boolean).join(" | ")
        : `Accepted by Weaver; ${record.repairDestination === "pig" ? `waiting on P.I.G. job ${record.pigJobId}` : "routed to manual review"}.`;
      const response = await updatePoetryPleaseRepairStatus(repairRequestId, status, note, structured);
      await persistRepairStatusResponse(repairRequestId, status, response, note);
      if (response.ok && status === "returned") {
        await syncWeaverRuntimeDb("update_repair_request", {
          repairRequestId,
          update: {
            weaverRepairStatus: "returned",
            returnedAt: new Date().toISOString(),
            retryable: false,
            historyEvent: "replacement_returned_to_poetry_please",
            historyNote: note
          }
        });
      }
      return sendJson(res, response.ok ? 200 : 502, {
        ok: Boolean(response.ok),
        repairRequestId,
        status,
        poetryPleaseResponse: response
      });
    } catch (error) {
      return sendJson(res, 500, { ok: false, error: error.message });
    }
  }

  if (url.pathname === "/api/save-reviews" && req.method === "POST") {
    try {
      const body = await readRequestBody(req);
      const parsed = JSON.parse(body || "{}");
      const updates = Array.isArray(parsed.updates) ? parsed.updates : [];

      const result = await saveReviewsToSheets(updates);
      if (result?.ok) invalidateQueueSnapshots();
      return sendJson(res, 200, result);
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/save-review-single" && req.method === "POST") {
    try {
      const body = await readRequestBody(req);
      const parsed = JSON.parse(body || "{}");
      const update = parsed.update && typeof parsed.update === "object" ? parsed.update : {};

      const result = await saveSingleReviewToSheets(update);
      if (result?.ok) invalidateQueueSnapshots();
      return sendJson(res, 200, result);
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/save-graphics-qc" && req.method === "POST") {
    try {
      const body = await readRequestBody(req);
      const parsed = JSON.parse(body || "{}");
      const updates = attributeGraphicsQcUpdates(Array.isArray(parsed.updates) ? parsed.updates : [], req.weaverAdmin);

      const result = await saveGraphicsQcToSheets(updates);
      if (result?.ok) invalidateQueueSnapshots();
      return sendJson(res, 200, result);
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/pig/completed-graphics" && req.method === "POST") {
    try {
      const body = await readRequestBody(req);
      const parsed = JSON.parse(body || "{}");
      const completions = Array.isArray(parsed.completions)
        ? parsed.completions
        : (parsed.completion && typeof parsed.completion === "object" ? [parsed.completion] : []);

      const result = await upsertPigCompletedGraphics(completions);
      if (result?.ok) invalidateQueueSnapshots();
      return sendJson(res, 200, result);
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/graphics/links" && req.method === "POST") {
    try {
      const body = await readRequestBody(req);
      const parsed = JSON.parse(body || "{}");
      const records = Array.isArray(parsed.records) ? parsed.records : [];
      const result = await runGraphicsAssetLookup(records);
      return sendJson(res, 200, result);
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/drive-image" && req.method === "GET") {
    try {
      const fileId = cleanSheetWhitespace(url.searchParams.get("fileId"));
      if (!fileId) {
        return sendJson(res, 400, {
          ok: false,
          error: "Missing fileId"
        });
      }

      let response = await fetchDriveFileResponse(fileId);
      if (!response.ok) {
        response = await fetchDriveThumbnailResponse(fileId);
      }

      const body = await response.arrayBuffer();
      if (!response.ok) {
        const text = Buffer.from(body).toString("utf8");
        return sendJson(res, response.status, {
          ok: false,
          error: `Drive image request failed: ${response.status} ${text.slice(0, 240)}`
        });
      }

      res.writeHead(200, {
        "Content-Type": response.headers.get("content-type") || "application/octet-stream",
        "Cache-Control": "public, max-age=3600"
      });
      res.end(Buffer.from(body));
      return;
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/graphics/folder-import/preview" && req.method === "POST") {
    try {
      const body = await readRequestBody(req);
      const parsed = JSON.parse(body || "{}");
      const folderUrl = cleanSheetWhitespace(parsed.folderUrl);
      const result = await previewDriveFolderImport(folderUrl);
      return sendJson(res, result.ok ? 200 : 400, result);
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/api/graphics/folder-import/apply" && req.method === "POST") {
    try {
      const body = await readRequestBody(req);
      const parsed = JSON.parse(body || "{}");
      const folderUrl = cleanSheetWhitespace(parsed.folderUrl);
      const result = await applyDriveFolderImport(folderUrl);
      return sendJson(res, result.ok ? 200 : 400, result);
    } catch (error) {
      return sendJson(res, 500, {
        ok: false,
        error: error.message
      });
    }
  }

  if (url.pathname === "/catalog-poem" && req.method === "GET") {
    try {
      const bookTitle = url.searchParams.get("bookTitle") || "";
      const poemTitle = url.searchParams.get("poemTitle") || "";
      const excerptText = url.searchParams.get("excerptText") || "";
      const poemKey = url.searchParams.get("poemKey") || "";
      const result = await runCatalogPoemLookup(bookTitle, poemTitle, excerptText, poemKey);
      const html = result.ok
        ? `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>${escapeHtml(result.poemTitle)} · Weaver Catalog Context</title>
  <style>
    body { margin: 0; font-family: Georgia, "Times New Roman", serif; background: #f7f2ea; color: #1d1a17; }
    main { max-width: 820px; margin: 0 auto; padding: 32px 24px 56px; }
    .meta { color: #6b6259; font-size: 14px; text-transform: uppercase; letter-spacing: .08em; margin-bottom: 12px; }
    h1 { margin: 0 0 8px; font-size: clamp(30px, 5vw, 46px); line-height: 1.05; }
    h2 { margin: 0 0 22px; font-size: 22px; color: #b84f2d; font-weight: 600; }
    pre { white-space: pre-wrap; word-break: break-word; background: rgba(255,252,247,.92); border: 1px solid rgba(29,26,23,.1); border-radius: 24px; padding: 24px; font: 18px/1.7 Georgia, "Times New Roman", serif; box-shadow: 0 18px 40px rgba(62,39,27,.08); }
  </style>
</head>
<body>
  <main>
    <div class="meta">Catalog Poem Context · ${escapeHtml(result.wordCount || "")} words</div>
    <h1>${escapeHtml(result.poemTitle)}</h1>
    <h2>${escapeHtml(result.author)} · ${escapeHtml(result.bookTitle)}</h2>
    <pre>${escapeHtml(result.text)}</pre>
  </main>
</body>
</html>`
        : `<!DOCTYPE html>
<html lang="en">
<head><meta charset="UTF-8" /><meta name="viewport" content="width=device-width, initial-scale=1.0" /><title>Weaver Catalog Context</title></head>
<body style="font-family: Georgia, 'Times New Roman', serif; background:#f7f2ea; color:#1d1a17; padding:32px;">
  <h1 style="margin-top:0;">Catalog poem unavailable</h1>
  <p>${escapeHtml(result.error || "Unable to load poem text.")}</p>
</body>
</html>`;
      res.writeHead(result.ok ? 200 : 404, { "Content-Type": "text/html; charset=utf-8" });
      res.end(html);
      return;
    } catch (error) {
      res.writeHead(500, { "Content-Type": "text/html; charset=utf-8" });
      res.end(`<html><body style="font-family: sans-serif; padding: 32px;"><h1>Catalog poem lookup failed</h1><p>${escapeHtml(error.message)}</p></body></html>`);
      return;
    }
  }

  if (url.pathname === "/library-excerpt" && req.method === "GET") {
    try {
      const entryId = url.searchParams.get("entryId") || "";
      const result = await runLibraryExcerptLookup(entryId);
      const libraryStatusLabel = getLibraryStatusLabel(result.libraryStatus);
      const html = result.ok
        ? `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Excerpt Library Match · ${escapeHtml(result.poemTitle || "Weaver")}</title>
  <style>
    body { margin: 0; font-family: Georgia, "Times New Roman", serif; background: #f7f2ea; color: #1d1a17; }
    main { max-width: 820px; margin: 0 auto; padding: 32px 24px 56px; }
    .meta { color: #6b6259; font-size: 14px; text-transform: uppercase; letter-spacing: .08em; margin-bottom: 12px; }
    .status { margin: 0 0 16px; color: #6b6259; font-size: 16px; }
    h1 { margin: 0 0 8px; font-size: clamp(30px, 5vw, 46px); line-height: 1.05; }
    h2 { margin: 0 0 22px; font-size: 22px; color: #b84f2d; font-weight: 600; }
    pre { white-space: pre-wrap; word-break: break-word; background: rgba(255,252,247,.92); border: 1px solid rgba(29,26,23,.1); border-radius: 24px; padding: 24px; font: 18px/1.7 Georgia, "Times New Roman", serif; box-shadow: 0 18px 40px rgba(62,39,27,.08); }
  </style>
</head>
<body>
  <main>
    <div class="meta">Catalog Excerpt · ID ${escapeHtml(result.catalogEntryId)}${result.wordCount ? ` · ${escapeHtml(result.wordCount)} words` : ""}</div>
    <h1>${escapeHtml(result.poemTitle || "Untitled")}</h1>
    <h2>${escapeHtml(result.author || "Unknown author")}${result.bookTitle ? ` · ${escapeHtml(result.bookTitle)}` : ""}</h2>
    ${libraryStatusLabel ? `<p class="status">${escapeHtml(libraryStatusLabel)}</p>` : ""}
    <pre>${escapeHtml(result.text)}</pre>
  </main>
</body>
</html>`
        : `<!DOCTYPE html>
<html lang="en">
<head><meta charset="UTF-8" /><meta name="viewport" content="width=device-width, initial-scale=1.0" /><title>Excerpt Library Match</title></head>
<body style="font-family: Georgia, 'Times New Roman', serif; background:#f7f2ea; color:#1d1a17; padding:32px;">
  <h1 style="margin-top:0;">Library excerpt unavailable</h1>
  <p>${escapeHtml(result.error || "Unable to load excerpt text.")}</p>
</body>
</html>`;
      res.writeHead(result.ok ? 200 : 404, { "Content-Type": "text/html; charset=utf-8" });
      res.end(html);
      return;
    } catch (error) {
      res.writeHead(500, { "Content-Type": "text/html; charset=utf-8" });
      res.end(`<html><body style="font-family: sans-serif; padding: 32px;"><h1>Library excerpt lookup failed</h1><p>${escapeHtml(error.message)}</p></body></html>`);
      return;
    }
  }

  const requestedPath = url.pathname === "/" ? "/index.html" : ['/curate','/curate/unsubscribe'].includes(url.pathname)?'/curate.html':url.pathname;
  const safePath = path.normalize(requestedPath).replace(/^(\.\.[/\\])+/, "");
  const filePath = path.join(publicDir, safePath);

  if (!filePath.startsWith(publicDir)) {
    res.writeHead(403, { "Content-Type": "text/plain; charset=utf-8" });
    res.end("Forbidden");
    return;
  }

  return serveFile(res, filePath);
});

if (process.env.K_SERVICE) {
  const requiredFirestoreConfig = {
    WEAVER_LEDGER_BACKEND: "firestore",
    WEAVER_FIRESTORE_PROJECT_ID: "button-weaver-internal",
    WEAVER_FIRESTORE_DATABASE_ID: "weaverledger"
  };
  const invalidFirestoreConfig = Object.entries(requiredFirestoreConfig)
    .filter(([name, expected]) => String(process.env[name] || "").trim() !== expected)
    .map(([name]) => name);
  if (invalidFirestoreConfig.length) {
    throw new Error(`Invalid production Firestore configuration: ${invalidFirestoreConfig.join(", ")}`);
  }
}

server.listen(port, () => {
  console.log(`Weaver server running on port ${port}`);
});
