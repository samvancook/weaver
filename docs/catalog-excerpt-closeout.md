# Catalog excerpt lookup and approval reconciliation

Weaver keeps source approvals and delivery receipts. Catalog owns excerpt
identity, text versions, key corrections and canonical credit. These changes do
not send or import anything, assign replacement source IDs, change approvals,
or enable an intake worker.

## Complete Catalog source contract

The opt-in read-only contract is:

```
GET /api/excerpts/approved?format=catalog-v2
GET /api/excerpts/approved?format=catalog-v2&since=2026-12-01T00%3A00%3A00Z
```

The existing POST exporter accepts `format: "catalog-v2"` too. Its batch ID is
computed by Weaver; callers cannot replace it. Default-format exports and
internal Poetry Please source/delivery calls retain their compatibility source.
They are not evidence of a Catalog migration and must not drive the new intake.

The v2 response contains:

| Field | Meaning |
| --- | --- |
| `schemaVersion`, `protocol` | `2`, `weaver-catalog-approval-v2`; the receiver must explicitly accept this contract. |
| `sourceImportId` | Deterministic batch ID bound to the source snapshot and normalized query boundary. An identical retry returns the same ID. |
| `sourceSnapshotHash` | SHA-256 of the complete sorted reconciliation manifest, independent of the query boundary. |
| `records` | Unique, stable source IDs whose effective content, poem key and approval flags agree between both sources, with a proven runtime update clock. |
| `held` | Explicit reasons and versioned observation references for unresolved source identities/states. No private runtime-only text, submitter emails or staff notes. |
| `sourceDispositions` | One disposition for every legacy key and relevant approved runtime candidate, including eligible records before the query boundary. |
| `sourceCoverage` | Counts for all input rows/keys, all accounted observations, eligible/held keys and unaccounted keys. `complete` means accounting completeness, not intake readiness. |
| `checkpoint` | Blocked with `nextSince: null` while holds exist. No clock is fabricated to skip a held source. |

Every legacy key and observation must be accounted for. Repeated IDs retain all
observations and stay held; no winner is chosen. Row-derived IDs remain unchanged
and held. A missing runtime counterpart is an explicit disposition, not a reason
to omit an existing source or to create another excerpt. Conflicting states and
runtime-only approvals remain held until their current source/lineage is proven.
An otherwise matching approval with an empty poem key is held as
`missing_poem_key`. This does not revoke approval or alter the compatibility
feed. Weaver does not invent a key; Catalog must still verify any supplied key
against its authoritative active identities before accepting intake.

The eligibility comparison is conservative and exact for effective author,
title, book, words, poem key and approval flags. Genuine corrections that differ
between the two source views require reconciliation; neither view silently wins.
The currently recorded source ID and any downstream association remain intact.

Only the eligible runtime record's ISO `updatedAt` is used for chronological,
inclusive `since` filtering. Unknown approval-transition times remain null.
Held observations retain legacy time values explicitly labelled as creation
values, not verified update times. Holds are returned on every incremental read.
Changing `since` never hides a hold or removes a key from the full manifest.

Eligible records include an exact UTF-8 SHA-256 and its named algorithm. This is
distinct from Catalog/legacy normalized-text hashes. A receiver must compare
like algorithms and preserve source/version history. Raw restricted response
payloads and receipt storage belong in the owning service, not shared notes.

This export is read-only. A deterministic batch and complete coverage receipt
are not delivery proof, permission to replay history or authorization to activate
Catalog writes. Catalog must agree the intake contract, check existing source
associations/aliases first, preserve overlays, atomically persist dispositions
and source-specific ID/hash receipts, and return the existing receipt on retry.
No full-feed checkpoint may advance past unresolved holds. Full snapshots can
be reconciled by an explicitly authorized receiver without pretending a safe
incremental cursor already exists.

## Catalog reader

Matching uses a disposable `/tmp` cache from Catalog's protected API. No baked
`excerpt_library_runtime.db` is uploaded into a clean source image. Catalog must
list Weaver's runtime service account in its documented `crosswalks/readers.txt`
and publish through its established route. Hosted reads then use the runtime's
own Google ID token with the Catalog URL as audience. An existing bound
`CATALOG_CROSSWALK_API_KEY` remains supported; no local credential file or new
OAuth scope is used.

The reader validates every page of `/excerpts/rows?fields=identity` and
`/excerpts/additions`: revision, snapshot, total, increasing cursor and unique
IDs. Full operational rows must match those identity hashes, current keys and
cleanup labels. CX text is retrieved by its exact ID/version from the documented
per-poem additions bundle. Missing additions data is an error, not an empty feed.
Revision headers are checked again before atomic cache replacement.

Only clean survivor rows enter matching. Author/title/book credit comes from
resolved current poem identity and unambiguous Catalog book metadata, never
legacy excerpt labels. Unknown credit stays labelled unverified. Text and hashes
remain unchanged. Match metadata carries stable Catalog ID, hash, current key,
credit status and cache version. Live views follow explicit duplicate pointers,
verify the revision and support both operational and CX IDs. Legacy row-only
links ask for a refresh rather than opening a coincidentally equal Catalog ID.

A cache is valid for five minutes. Expired refresh/auth/version failures report
an unavailable library check; no stale baked database is substituted. The cache
is disposable and can be rebuilt by an authorized cloud instance.

## Release acceptance

Use the existing exact-source/shared-release-claim route and a clean source
image; an image overlay cannot remove corpus bytes from old immutable layers.
Before promotion, verify the runtime reader grant, complete revisioned cache,
known Catalog ID/hash/current credit and duplicate survivor on an authenticated
canary. Compare the v2 manifest against the full legacy source: zero unaccounted
keys/observations, retry-stable batch IDs and visible holds independent of since.
Prove the existing PP source path and protected records/receipts are unchanged.
No resend, import, approval change or real email is needed for those checks.

Source accounting may be complete while individual holds remain. Those holds
are explicit work, not lost data and not rejected approvals. Catalog intake and
end-to-end migration remain open until its separately owned access/intake work
and one persisted source-specific readback receipt are actually verified. The
private Codex shared-drive execution handoff records current evidence and owners.


## Permanent sender

The disabled-by-default bounded worker, frozen historical baseline, durable
receipt ledger and pending Catalog execution contract are documented in
[receipt-aware intake](catalog-intake-sender.md). The full export is not an
unsent queue; regular delivery never falls back to posting it.
