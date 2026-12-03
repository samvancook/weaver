# Weaver cloud recovery

Weaver's service, scheduled worker, writable ledger, source workbook, secrets and
immutable serving image are cloud resources. An operator's computer is a client,
not the host or authoritative database. The SQLite reference databases shipped
with the container are tracked in Git; temporary catalog overlays are rebuilt.

The private Codex shared-drive **START HERE — Weaver** has current image,
archive, workbook-copy and verification receipts. Keep protected snapshots and
resolved credentials out of Git and public issues.

## Access from another authorized machine

Clone this repository and install its declared Node dependencies. The release
lock and recovery CLI reuse an existing operator clasp connection when present;
otherwise they use existing Google application-default credentials, including a
cloud worker's service identity. `WEAVER_AUTH_FILE` selects an existing connection
explicitly. An explicitly missing or incomplete connection fails closed. These
tools do not initiate sign-in, grant IAM or require a particular home path.

Use the existing release route and `docs/release-safety.md` for deployments.
Historical image-patch procedures and private receipts are in the shared archive;
do not replay a released claim or run the old fixed-tag `cloudbuild.weaver.yaml`
as a current production release.

## Protection and backup

```sh
node scripts/weaver-recovery.mjs status
node scripts/weaver-recovery.mjs protect
node scripts/weaver-recovery.mjs bucket
```

`protect` enables seven-day point-in-time recovery and a daily backup schedule
with at least 14-day retention; longer existing retention is preserved. History
accumulates from the available version window. A configured schedule is not proof
its first backup completed: inspect `status` and require a READY native backup
before restoring from that schedule.

The dedicated recovery bucket is in the Weaver project and enforces uniform
access and public-access prevention. Managed exports and imports use the
Firestore service agent, without transferring database contents through a Mac.

Choose an available whole-minute UTC snapshot and a new prefix:

```sh
node scripts/weaver-recovery.mjs export --snapshot SNAPSHOT_UTC --uri gs://button-weaver-internal-recovery/firestore/UNIQUE_PREFIX --output export.json
node scripts/weaver-recovery.mjs operation --name OPERATION_NAME --output export-result.json
```

Require a done, error-free, SUCCESSFUL export. Use its actual output prefix and
`metadata.progressDocuments.completedWork`, rather than its estimated count.

## Restore into isolation and compare

```sh
node scripts/weaver-recovery.mjs create-test --database weaver-restorecheck-UNIQUE_ID
node scripts/weaver-recovery.mjs import --database weaver-restorecheck-UNIQUE_ID --uri gs://button-weaver-internal-recovery/firestore/UNIQUE_PREFIX --output import.json
node scripts/weaver-recovery.mjs operation --name IMPORT_OPERATION_NAME --output import-result.json
node scripts/weaver-recovery.mjs verify --database weaver-restorecheck-UNIQUE_ID --snapshot SNAPSHOT_UTC --export-count COMPLETED_DOCUMENT_COUNT --output comparison.json
```

The tool forbids production imports and refuses a nonempty test target. Reconcile
an uncertain import before retrying; use another empty test target if needed.
Verification compares document paths, types and all fields at the source snapshot
time. New database prefixes and storage create/update timestamps are ignored;
arrays retain their order. The compared total must equal the complete export
count, or verification remains open, including possible nested documents.

Capture indexes, explicit field overrides and TTL separately: managed document
exports do not replace recovery of those settings. Native scheduled backups
include index configurations. Do not enable TTL in an isolated recovery test.

The exact serving container is separately archived to the private bucket by a
cloud worker. Load that archive and boot with networking disabled during an
exercise. Use the saved cloud configuration and Secret Manager references for
recovery; resolved keys are not archived. Tests must not create a scheduled worker
or call production send routes.

## Durable evidence and source workbook

```sh
node scripts/weaver-recovery.mjs save-evidence --file comparison.json --object evidence/UNIQUE_RUN/comparison.json
```

This saves JSON evidence immutably and rejects resolved credentials. Retain cloud
operation names, snapshot time, image digest, checksums and comparison receipts.
Local copies are working copies only.

The Google Sheets source is a cloud authority with native version history. Keep
a dated native workbook copy in Weaver's shared drive during an exercise. That
copy is not a new live source or proof that bound scripts/installable triggers
have been restored. No recurring workbook-copy job is added by these tools.

A production cutover is a separate incident action. During a test keep production
data, traffic, permissions, worker and the 8.5/five-reviewer policy unchanged.
Do not delete production, change its database guard, rerun handoffs or publish
content as acceptance. PP, PIG, Catalog and Calendar remain separately owned.
