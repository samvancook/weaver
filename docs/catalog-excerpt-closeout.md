# Catalog excerpt lookup and approval export

Hosted excerpt matching reads a disposable Catalog cache in `/tmp`. It never
reads `data/excerpt_library_runtime.db` or the operator's filesystem. Refreshes
use protected `/excerpts/rows`, check the complete row count, increasing cursor
and unchanged before/after summary, then atomically replace the cache. Only clean
entries without a duplicate pointer enter matching. The observed rowset hash,
fetch time and Catalog snapshot identify the cache; its maximum age is five
minutes. An expired refresh failure reports an unavailable library check instead
of claiming an empty library or using a stale baked database.

Catalog's summary does not currently version every key/text/cleanup overlay.
The rowset hash identifies the observed response; it is not a server guarantee
of an atomic overlay revision across pages. Catalog owns that response contract.

Matches retain the Catalog operational ID, Catalog text hash, current resolved
poem key and cache version, alongside Weaver's existing matching normalization.
The two hashes have separate meanings. Library links use `entryId`, never a
legacy Sheet `sourceRow`. A live view follows up to eight explicit duplicate
pointers and holds missing/non-clean/cyclic targets. Old row-only links request a
refresh rather than opening a different record with a coincidentally equal ID.
This does not mass-update stored Weaver keys or apply pending mapping proposals.

The runtime uses its existing Google service identity to access Catalog's
`catalog-crosswalk-api-key` through Secret Manager. Catalog must add Weaver's
runtime service account through its documented `crosswalks/readers.txt` publish
route. An optional existing secret binding may supply `CATALOG_CROSSWALK_API_KEY`.
No local credential file, new OAuth scope or unprotected Catalog route is used.

In hosted storage modes, the existing approved export reads `excerptRecords`.
Corrections and current rejection/hold state take precedence. Canonical export
labels come from the effective source fields, not legacy validation-column
positions. The export preserves the existing video approval gate and stable
source IDs. It includes an exact UTF-8 SHA-256 with its algorithm name.
`sourceUpdatedAt` is the authoritative record's ISO update time. Incremental
`since` is parsed as an ISO instant with timezone and is inclusive; consumers
must upsert by source identity at the boundary. An unknown approval-transition
time stays null, rather than being invented from intake creation time. This
export is a read operation, not a delivery worker or proof of Catalog receipt.

## Release and completion

Do not promote until Catalog confirms the reader grant and the authenticated
canary can load a complete cache and resolve a real stable ID/hash/current key.
Use Weaver's shared release claim and existing exact-source release route.
Build a clean source image: a patch atop the old image cannot remove the baked
corpus bytes from its immutable lower layers. Both build-context allowlists now
exclude that corpus. Preserve existing runtime settings, email-off flags, closed
events, approved source records and delivery ledgers.

Before release, run the Node tests and Python tests with Python 3.11 or newer.
On the canary, compare the known approved export record against current
Firestore metadata, verify inclusive date boundaries and stable source counts,
and read a known Catalog entry plus an explicit duplicate survivor. No resends,
imports or approval changes are required for these checks.

Complete migration also requires Catalog to identify or implement the approved
hosted intake and return a persisted sourceRecordId → operational ID/hash
receipt. Catalog must check existing source associations before creating anything
and make the accepted record discoverable through the agreed read feed. Weaver
must not guess a write endpoint, replay approvals, or treat an exported record
as delivered. Those Catalog-owned dependencies are tracked in the private Codex
shared-drive execution handoff. Until the deployed reader and one automatic
intake/readback are verified, database closeout remains open.

## Release hold found by the complete-source comparison

The runtime collection is not a complete replacement for the compatibility
source. Hosted export now checks the **full** approval populations before any
incremental filtering. Missing sources, runtime-only approvals, repeated IDs,
row-number identities and conflicting source content/eligibility return HTTP
409 with a sanitized coverage receipt and blocked checkpoint. No successful
partial replacement export is returned. This is an integrity guard, not an ID
migration or a resolution of the held source records.

Do not deploy this branch into the unresolved source population. Reconcile each
source/alias and its current eligibility, preserve all existing receipts, and
establish trustworthy update times before enabling the replacement. The private
shared handback records the failed full-population acceptance and supersedes the
previous subset-only verification. Catalog's newer revision/additions and
canonical-credit contracts also require review before the reader is released.
