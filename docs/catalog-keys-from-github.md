# Catalog poem keys from GitHub

`.github/workflows/catalog-keys.yml` runs `apply_catalog_bookless_keys.py` on a
GitHub runner, so approved key writes no longer wait for someone with Weaver
access on a laptop.

What it writes: the 675 bookless excerptRecords in
`data/catalog_bookless_keys/approved-2026-12-13.csv` (353 approved by Sam on
2026-12-12, 322 on 2026-12-13; 5 of the first set use BPP-08762 after the
catalog retired BPP-08763). It only fills a blank `poemKey`, conditional on the
record's `updateTime`, then reads each record back. Records that already carry a
different key are counted (`has_other_key`) and left alone.

Run order: `bookless-keys-dry-run`, check the counts, then `bookless-keys-apply`.
`release-status` reads the release lock and changes nothing. This workflow does
not build, deploy or promote Weaver.

## One-time access grant (Google Cloud admin)

The runner signs in keylessly through the existing GitHub Actions identity pool
in project 542698007456 (the pool the warehouse and catalog repos already use).
An admin adds a provider for this repo and lets it act as `weaver-deployer`:

```sh
gcloud iam workload-identity-pools providers create-oidc weaver \
  --project=542698007456 --location=global --workload-identity-pool=github-actions \
  --issuer-uri=https://token.actions.githubusercontent.com \
  --attribute-mapping=google.subject=assertion.sub,attribute.repository=assertion.repository \
  --attribute-condition="assertion.repository=='samvancook/weaver'"

gcloud iam service-accounts add-iam-policy-binding \
  weaver-deployer@button-weaver-internal.iam.gserviceaccount.com \
  --project=button-weaver-internal --role=roles/iam.workloadIdentityUser \
  --member="principalSet://iam.googleapis.com/projects/542698007456/locations/global/workloadIdentityPools/github-actions/attribute.repository/samvancook/weaver"
```

`weaver-deployer` already reads and writes the `weaverledger` Firestore database
(`weaver_runtime_db.py` uses it for the same collection).
