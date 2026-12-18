# Volunteer curation

Implementation of the December 11 curation handoff (PR #136). Weaver only:
no changes to PP, Calendar, PIG, Catalog or Footage Helper implementations.
(December 18: Footage Helper's integration source now registers the
`/curate?event=` link alongside any existing Google Form; see
`integrations/footage-helper/CURATION_TASK_LINKS.md`.)

## Boundaries

The existing release rule remains 8.5, five independent reviewers and one
collected excerpt. Existing media, clearance, receipt and delivery gates still
apply. Numeric ratings change the representation of a vote, not this policy.
There is one latest vote per normalized verified email and recording identity.
Updating a vote does not add a reviewer. Imported scores never enter a public
save endpoint.

Staff keep the existing Google administrator token. Video saves now authenticate
before parsing or storage, bind the reviewer to that identity, and select allowed
fields explicitly. Staff load their verified email and shared scale preference
from `/api/reviewer/me`. Their saved work is not automatically replayed after
an expired session or uncertain response.

## Volunteer workspace

`/curate?event=PRIORITY_SET_ID` is a separate page with separate assets and
`/api/curate/*` endpoints. Its Firebase ID token is explicitly marked as a
curator session, verified for the `button-weaver` project, and checked against
the active roster on every request. This does not authorize administrator APIs.
The existing public staff landing page remains as before; it does not derive
administrator privileges from a volunteer session.

Only explicitly open curation events are offered. Restricted videos are omitted
and cannot be submitted directly. Curators see their own votes and progress,
not other curators' email addresses, notes or administrator state. Buttons are
the default. Numeric ratings accept 1–10 in steps of 0.1 and retain their exact
score; their derived button label is for display. Staff and volunteers share
`reviewerPreferences` by verified email. Switching scale does not rewrite votes.

The existing Assign reviews panel lets staff open/close the selected event and
preview volunteer email. Opening an event sends nothing. The curation roster,
preferences, event state, rate limits, vote attempts and mail receipts live in
Weaver's existing `weaverledger` Firestore database and its whole-database backup.
No operational state depends on a workstation or local SQLite file.

Vote saves have a durable request ID before a vote or optional excerpt is
written. An identical completed request returns its receipt. A changed or
uncertain request stays held; it is never blindly replayed. Rate limiting is
per verified identity using conditional Firestore writes (30 saves per minute).
The optional excerpt uses the current source title/author and original Drive
identity. A browser cannot claim an arbitrary excerpt ID or release state.

## Authentication configuration and current prerequisite

On December 11, the Cloud Identity Platform initializeAuth API returned
`BILLING_NOT_ENABLED`. The standard Firebase Console Get started path then
successfully initialized basic Authentication in the existing `button-weaver`
project on its no-cost Spark plan. Readback identifies subtype `FIREBASE_AUTH`.
No billing account was attached or changed. The earlier API error is not a
reason to require paid billing for this basic-auth setup.

Google and email-link providers are configured in Firebase, and
`weaver.buttonpoetry.com` is an authorized sign-in domain. Apple is deferred by
the owner's instruction and is omitted from the curator screen. Real sign-in
email initiation and curator notification emails remain disabled. Do not call
the volunteer rollout complete until a configured-project login, active-roster
admission, off-roster refusal and admin-route refusal have been verified. The existing source workbooks
are readable through the Sheets connector. Current SheetIndex contains 26 unique
workbooks; recompute the migration acceptance counts from all indexed sources
rather than reusing the handoff's historical 25-workbook replay totals.

Once configured, bind `WEAVER_CURATION_FIREBASE_CONFIG` to the public Firebase
web configuration for this project and set `WEAVER_CURATION_PROVIDERS` to the
verified enabled methods (`google.com,emailLink`). The value `emailLink`
describes the passwordless email method enabled in Firebase's Email provider;
it is not a separate OAuth provider. Keep configuration absent until the
project's actual provider and authorized-domain setup has been verified. The
client configuration is public web configuration, never a provider secret.
Apple remains disabled and requires no credentials for this rollout.

`WEAVER_CURATOR_SIGNIN_EMAIL_ENABLED` defaults to false. It controls the Firebase
email-link initiation UI and is separate from curator notifications. A paused
button explains that email-link sign-in is configured but sending is paused.
Do not enable or test a real email flow until authorized. Completing an existing
link remains possible while new email sending is paused, requires the recipient
email, retains event scope and removes authentication parameters from the URL.
It does not obtain an administrator token. Synthetic tests exercise completion
and sending separately with a fake SDK and send no real messages.

## Mail: disabled until approved

`WEAVER_CURATOR_EMAIL_ENABLED` defaults to false. Preview sends nothing; the send
endpoint refuses real mail while disabled. Reuse the established
`MANDRILL_AUTHOR_INVITE_API_KEY` Secret Manager binding. No other credentials,
key permissions or staff-recipient domain settings change. Volunteer recipients
come only from the active roster. Mandrill messages use one recipient, the
existing Sam sender and Reply-To, plain text, no tracking and tag
`weaver-volunteer-curation`.

The preview binds recipient membership and exact copy to its digest. A batch
is claimed once before any provider call; each recipient is rechecked and marked
as sending durably before a call. Repeated clicks return the existing batch;
uncertain/sending states require inspection and are not retried automatically.
Mandrill acceptance/queuing is not proof of inbox delivery. A pause link opens
a confirmation page and changes only that curator's status on POST, so mail
scanners do not pause people on GET. Removed/paused recipients are skipped.

## Migration: dry run only

`scripts/curation-import-dry-run.mjs` has no credential, network, database-write,
pipeline or email path:

```sh
node scripts/curation-import-dry-run.mjs roster PRIVATE_INPUT.json PRIVATE_RECEIPT.json
node scripts/curation-import-dry-run.mjs scores PRIVATE_INPUT.json PRIVATE_RECEIPT.json
```

Inputs must include `sourceReceipts` with exact source IDs, checkedAt and SHA256
of the authoritative exports. Keep all exports and per-person receipts outside
Git. A code fixture is not the real audience or the 25-sheet acceptance dry run.
That source normalization and current-source count reconciliation remain pending.
This release intentionally has no live import command; Sam has not approved an
import. A later explicitly authorized apply must use the established server-side
`upsert_curation_review` bridge, compare current state, preserve current votes,
return readbacks and never enqueue historical videos.

Roster input: `members` (email/status/name), `profiles` (email/name/favoritePoet/
firstBook/mostRecentBook/howFound), `removed` (emails), `existing` (current roster).
Use the Volunteer Curators audience export, signup sheet and removed-team tab
named in the handoff. Existing pauses/removals and unsubscribe state win.

Score input: `votes` (driveFileId, numeric score, reviewerEmail/reviewerName,
spreadsheetId, tab, row, reviewedAt, notes), `files` (exact driveFileId,
prioritySetId and sourceFileId from Weaver), and `existing` reviews. No matching
by title. Unknown/ambiguous files, invalid scores/timestamps and conflicting
same-time votes stay held. Anonymous identities are source-scoped. The latest
vote wins; existing current votes are protected. Repeated existing imports are
reported unchanged. Historical pass counts omit the excerpt requirement and
are not release approval or a reason to send content.

## Acceptance and release

Use `docs/release-safety.md` and the existing shared release claim. Full checks:
`node --test tests/*.test.mjs` and Python 3.12
`python3 -m unittest discover tests`. Test providers against the actual configured
project separately; synthetic signatures and offline fixtures do not prove that
Google/Apple/email-link login is live. No real sends or imports during acceptance.

Before enabling volunteer traffic, verify the actual provider sign-in, active
roster admission, off-roster refusal, all admin-route refusals, a single saved
review/readback and preference persistence across sessions. Use only an approved
acceptance account. Preserve before/after and no-send/no-import receipts.

## December 11 application release

PRs #136 (brief) and #137 (implementation) are merged. Application release
11751dd92e71ba0f0c6ada50724e3407fe46d977 serves as
`weaver-curation-f10b1986c3`. Its guarded canary, authenticated dry run and final
release checks passed, and the shared release claim is closed. All 27 existing
named aliases retain their URLs and serve the secured application; each returned
HTTP 401 for an unsigned review save. Real curator mail and sign-in email
initiation remain off; no roster or score import was run. Provider activation,
real-account acceptance and authoritative migration dry runs remain held.

All 406 Node tests and 147 Python 3.12 tests passed. Current votes, excerpt
records and existing assignments were preserved. Independent staff QC activity
and background receipt refreshes during the release were reconciled separately
in private dated evidence, without treating them as release mutations or
claiming the entire active database stayed byte-identical. The full handback and
release evidence are indexed in the private shared-drive START HERE.
