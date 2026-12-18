# Receipt-aware Catalog sender

Weaver owns the source approvals and the sender ledger. Catalog owns excerpt
identity, acceptance and durable receiver receipts. The sender never changes
source records, approval flags, text, PP delivery state or the video policy.

## Current implementation and activation boundary

`POST /api/internal/catalog-intake/tick` is the permanent worker entry point.
It uses the existing Weaver Scheduler ID-token audience and exact runtime
service-account allowlist. Authentication precedes body parsing and storage.
Only `{}` and `{"dryRun":true|false}` are accepted; callers cannot supply source
IDs, batches, retry switches or payloads. An empty body is the normal tick.

Delivery defaults off. Both `WEAVER_CATALOG_INTAKE_ENABLED=true` and
`WEAVER_CATALOG_INTAKE_CONTRACT=weaver-catalog-bounded-v1` are required. The
receiver must independently advertise the exact authenticated capabilities
below. Neither deployment nor a Scheduler retry enables an unready receiver.
There is no fallback to the full-snapshot writer or the retired one-off pilot.

A dry run validates the complete current v2 source and reads ledger status.
It does not initialize a baseline, enroll sources, claim attempts, contact the
receiver, or send anything. A disabled normal tick does not read or write data.

This code is prepared against a **proposed** bounded contract, not a claim that
Catalog has published that contract. Keep flags off until Catalog's return is
verified. Catalog changes belong in its owning project.

## Historical baseline and delivery states

The first enabled tick requires ready receiver capabilities, then freezes all
current source identities, including held identities, in a create-only baseline.
It sends nothing. It does not presume any historical record is unsent, import
history or resolve holds. Baseline identities remain excluded if they later gain
keys, change metadata or become eligible. Historical migration needs separate
item-specific evidence and execution; this worker has no backfill override.

Later ticks discover only eligible identities outside that baseline. They
check Catalog's existing trace first, then its bounded source/version preflight.
An existing association is either verified from receipts or held; it is never
posted to discover whether Catalog already has it. Trace 404 alone is not proof
of absence. A fresh, complete v2 snapshot must agree before and after claiming.
Catalog must independently re-read and validate the source before acceptance.

States are `queued`, `waiting` (read-only preflight unavailable), `claimed`,
`reconciling`, `received` and `held`. A successful Firestore compare-and-swap sets
`attempts: 1` before the POST. The claim never expires into another attempt.
A lost claim response, stopped process, timeout, rejected/malformed reply or
unproven receipt permits only GET reconciliation after that claim. No worker
restart, overlapping Scheduler tick, receipt refresh or changed payload version
can cause another automatic POST for the same source identity.

A temporary preflight failure before any claim waits for fresh read-only proof.
Identity conflicts and changed/withdrawn approvals stay held. Later payload
versions are recorded as `pendingVersionHeld`; they do not replace the original
version or its receipts, and never initiate automatic updates. Receipt checks
can resolve a previously attempted delivery even if its source has since changed.
That records the past receiver outcome without changing the current approval.

Enrollment is bounded to 20 ledger writes per tick and reserves time for
receipt work. The default delivery budget is two items per tick. An uncertain attempted item gets a
readback slot without starving a new eligible source. The complete source and
ledger reads must succeed; incomplete or ambiguous accounting fails closed.

## Durable storage and recovery

`catalogIntakeControl/current` stores the frozen source-key hashes, their digest
and the baseline snapshot identity. Creation is conditional on nonexistence;
there is no reset endpoint. The baseline is size-checked before writing.
`catalogIntakeDeliveries/<sha256 source identity>` stores the selected version,
key, exact text hash, attempt marker, held reason and verified receipt evidence.
No excerpt words, credentials or raw intake packet are copied into this ledger.
Every update requires the last observed Firestore update time. Lost write
responses are not successful claims. No expiring lease authorizes a resend.

These live in Weaver's existing `weaverledger` database and are covered by its
whole-database backup/PITR process. Include both collections in protected-record
release/restore comparisons when releasing this sender. Do not delete baseline,
claims or receipts to retry a delivery. Missing baseline with existing history
fails closed; restore the authoritative records before resuming. Pausing the
sender preserves all state; re-enabling retains the same no-resend constraints.

## Proposed Catalog contract (awaiting publication)

Base/audience: `https://button-poetry-catalog-350789123099.us-central1.run.app`.
Caller: `weaver-runtime@button-weaver-internal.iam.gserviceaccount.com`, using its
own metadata-issued Google ID token. No new secret, OAuth scope or identity.

Path: `/excerpts/intake/weaver/bounded`. This path is proposed, not currently
asserted available. The adapter and Catalog must agree through the handoff before
activation; revise the adapter if Catalog publishes a different safe contract.

Authenticated GET without a selector must return:

```json
{
  "protocol": "weaver-catalog-bounded-v1",
  "enabled": true,
  "writer": "weaver-runtime@button-weaver-internal.iam.gserviceaccount.com",
  "audience": "https://button-poetry-catalog-350789123099.us-central1.run.app",
  "selection": "one_source_version",
  "absenceChecks": "live_legacy_alias_snapshot_and_intake",
  "transactionalRecheck": true,
  "noCheckpointAdvance": true
}
```

Authenticated GET with `source_record_id` and `record_payload_sha256` is
read-only and returns the same protocol, `sourceRecordId`,
`recordPayloadSha256`, `poemKey`, exact UTF-8 `excerptHash`, Catalog's separately
labelled `catalogFingerprint`, and `absent`. A clear result additionally requires
`legacyAssociationsChecked`, `aliasesChecked` and
`snapshotAndIntakeFingerprintsChecked` all true. Unknown identities, associations,
fingerprints or unavailable stores must not claim absence. A hold response may
use HTTP 200 with `absent:false` and the bound identity, or a non-2xx error;
neither permits a submission.

POST accepts **only** `{sourceRecordId, recordPayloadSha256}`. Catalog retrieves
the unchanged complete v2 snapshot itself, validates the exact selected eligible
source and version, rechecks live legacy/raw/alias and snapshot/intake fingerprint
absence under its writer lock, and writes only that source. No other eligible
record or held disposition is imported or mutated. Source clock, exact words,
current active poem key, canonical credit and approval gates remain mandatory.
A competing existing association or uncertainty must hold without minting an ID.

The response retains the existing receipt fields and adds:

- `protocol: "weaver-catalog-bounded-v1"`;
- `selection: {sourceRecordId, recordPayloadSha256, catalogId}`;
- `items: 1`, `counts: {created: 1}`, `replayed: false` for a new acceptance;
- `checkpoint: {next_since: null, policy: "bounded_source_no_advance"}`.

A request already committed must return its original receipt without creating
another item/version/association. The sender treats any replay/mismatched reply
as a reason to read, never as permission for another POST. A timeout has the same
rule. Do not weaken server idempotency just because Weaver attempts once.

Receipt verification uses the existing trace, receipt, additions and per-poem
GET routes. Two rounds must bind the same source/version, stable ID, first
receipt, exact text hash, Catalog fingerprint and poem key. The additions feed
must paginate completely with stable revision/count and increasing IDs. The
per-poem addition must contain the exact approved words. A sender response alone
never marks delivery received.

## Activation and acceptance after Catalog returns

1. Verify Catalog's published commit/deployment, bounded capability and writer
   grant. Grant only the bounded route; do not activate the legacy full-snapshot
   writer as a side effect. Catalog owns this release and any pilot retirement.
2. Merge/release the reviewed Weaver code through the existing exact-source and
   shared-lock path, keeping both sender flags off. Verify unsigned refusal and
   authenticated dry run with no ledger/source writes.
3. Configure a dedicated authenticated cloud Scheduler target for this endpoint
   in the existing Weaver project/region, using the existing runtime identity,
   audience `https://weaver.buttonpoetry.com`, a five-minute schedule and a
   five-minute attempt deadline. Preserve the video Scheduler unchanged. Keep
   the new target paused until the contract, flags and baseline are verified.
4. Enable the pinned contract and sender together; run the baseline-only first
   tick and inspect its frozen identities. Existing records, including the
   proven pilot, must not be automatically enrolled. No source is sent in this step.
5. Resume regular ticks. Verify the next genuinely new normal approval once,
   then verify its durable ledger, receiver receipt/addition and Weaver lookup.
   Observe the next scheduled tick/restart skipping that delivery. Do not send
   twice as an idempotency test or reuse old excerpts as test content.

Regular forward intake and historical reconciliation have separate completion
criteria. This sender makes no assertion that the historical held cohort has
been migrated, that existing eligible records are unsent, or that PP/Calendar
readiness changes when Catalog accepts an excerpt.
