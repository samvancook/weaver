# Handoff: volunteer curation module

For: a Weaver implementation session in `samvancook/weaver`.
From: the Curation project, 2026-12-11. Plan and evidence:
[Volunteer curation: data audit and Weaver migration plan](https://claude.ai/artifact/6NnkHG5VdecYP5X6TMqdkm).

## Goal

Volunteer curators become Weaver's primary video-curation engine, replacing the
per-event Google Forms, the quarterly Curation Scoring Tool sheets and the
Volunteer Curators Mailchimp audience campaigns. Volunteers work in a separate,
narrow module and never see the full Weaver tool.

Sam's decisions (2026-12-10/11):

1. Volunteer votes are the primary input to the existing release rule.
2. Curators choose their scale: the four buttons by default, with a saved
   "Switch to numbers" toggle for 1–10.
3. Volunteers can sign in with any account, not only buttonpoetry.com.
4. Email goes through Weaver's existing Mandrill sender. Only the Volunteer
   Curators audience and its campaigns are retired. The Mailchimp account and
   Mandrill stay.
5. The volunteer part is isolated from the rest of Weaver.

Out of scope: changing `VIDEO_AUTO_POLICY` (8.5 / five reviewers / one
excerpt), media resolution, gates, Poetry Please handoff, the staff UI beyond
the auth fix below, and any change to Mailchimp itself.

## Current state you are building on

- Ratings: `dislike` 2.5, `meh` 5, `like` 7.5, `moved_me` 10
  (`server.mjs` `VIDEO_CURATION_SCORE_BY_RATING`). A video's score is the mean
  of each reviewer's latest vote, one per normalized email
  (`video_pipeline.mjs` `videoQualitySummary`). Legacy reviews with
  `ratingSource === 'legacy_import'` and a `legacyScore` are averaged on the raw
  0–10 number.
- Release rule: `VIDEO_AUTO_POLICY` in `video_pipeline.mjs`
  (`minScore 8.5`, `minReviewers 5`, `minExcerpts 1`).
- Review store: Firestore `curationReviews`, written by
  `upsert_curation_review` in `weaver_runtime_sync.py` (document id =
  sha256 of `prioritySetId|sourceFileId|reviewerEmail`). It already supports
  `legacyImport` + `legacyScore` (0–10), stores the raw score, derives a button
  label (<3.75 dislike, <6.25 meh, <8.75 like, else moved_me) and never
  overwrites a current vote. Tests: `tests/test_curation_legacy_scores.py`.
- Review save: `POST /api/intake/video-review` → `savePriorityVideoReview`
  (`server.mjs`, around line 3199 and the route around line 9607). It is
  **unauthenticated**: the reviewer email is typed by the user. It also spreads
  the whole request body into the stored review, so a caller can send
  `legacyImport: true` with any `legacyScore`. Each save calls
  `enqueueVideoPipeline`, which can advance a video toward Poetry Please.
- Staff/admin auth: Google OAuth access token checked in
  `verifyAdministrativeCaller` (`server.mjs` ~269) against
  `WEAVER_ADMIN_EMAILS` / `WEAVER_ADMIN_EMAIL_DOMAINS`.
- Event task links: `/?videoSet=<prioritySetId>`
  (`integrations/footage-helper/CURATION_TASK_LINKS.md`). Footage Helper's
  curation-link registration is documented in
  `integrations/footage-helper/CURATION_REGISTRATION.md`.
- Mandrill: `review_assignment_mail.mjs` `sendAssignmentMail` calls
  `messages/send`, one recipient per message, from Button Poetry
  (sam@buttonpoetry.com), Reply-To Sam, plain text, tracking off, tag
  `weaver-review-assignment`. Key: env `MANDRILL_AUTHOR_INVITE_API_KEY` from
  Secret Manager `mandrill-review-mail` (shared with PP author invites; the key
  forbids `users/ping2`, keep it that way). Recipients are limited by
  `WEAVER_ASSIGNMENT_EMAIL_DOMAINS` (default `buttonpoetry.com`) and the copy in
  `review_assignments.mjs` `assignmentMessage` tells people to enter their work
  email. See `docs/review-assignments.md`.

## Work items

### 1. Close the open review endpoint (do this first)

- `POST /api/intake/video-review` requires a verified identity: either a staff
  token accepted by `verifyAdministrativeCaller`, or a volunteer session from
  item 2. The stored `reviewerEmail` comes from that identity, never from the
  request body.
- Build the stored review from an explicit allowlist of client fields
  (`prioritySetId`, `sourceFileId`, `rating` or `numericScore`, `notes`,
  excerpt fields). Drop `legacyImport`, `legacyScore`, `legacyNotes`,
  `legacySource*`, `ratingSource` and anything else from client input.
- Update the staff video review flow in `public/app.js` (save around line
  2486) to send the existing Google token instead of a typed email.

Acceptance:
- Unsigned POST → 401; nothing written to `curationReviews`, pipeline not
  enqueued.
- Signed POST with a body `reviewerEmail` different from the token's email
  stores the token's email.
- Body containing `legacyImport: true, legacyScore: 10` stores a normal current
  review; no `legacy*` fields appear.
- Staff can still save, update and reload a review from the Videos workspace.

### 2. Volunteer sign-in with any account

- Volunteers sign in with Google, Apple, or an emailed magic link. Use Firebase
  Authentication on Weaver's existing Firebase project (hosting site
  `button-weaver`) and verify Firebase ID tokens server-side. A verified email
  is required.
- Access is decided by a curator roster in Firestore (new collection, for
  example `curators`: email, name, status active/paused/removed, scale
  preference, created/updated). A verified email that isn't on the roster
  gets a clear "not on the curator list" page, no data.
- Volunteer identity never grants admin access. `verifyAdministrativeCaller`
  is unchanged.

Acceptance:
- A Gmail account on the roster can sign in by Google and by magic link and
  reaches the module.
- A verified email not on the roster is refused by every volunteer endpoint
  (403).
- A volunteer token is refused by every `/api/admin/*` route.

### 3. Isolated volunteer curation module

- Its own entry point and assets (for example `/curate` served from
  `public/curate.html` + `public/curate.js`), not a view inside `index.html`.
  No library, admin, gates, excerpt approval, media or assignment tooling.
- Its own API namespace (for example `/api/curate/*`) that only accepts the
  fields listed in item 1:
  - `GET /api/curate/events`: events assigned/open to curators, with my progress.
  - `GET /api/curate/events/:prioritySetId`: videos in that event, my saved vote
    per video, playable Drive preview link. Respect existing publication
    restrictions (`getPriorityVideoReleaseStatus`); restricted videos are not
    offered.
  - `POST /api/curate/votes`: save my vote, notes and optional excerpt for one
    video. Reuses `savePriorityVideoReview` internals and the
    `upsert_curation_review` store so votes land in `curationReviews` and count
    toward `VIDEO_AUTO_POLICY` exactly like staff votes.
  - `GET /api/curate/me` / `POST /api/curate/me`: profile and scale preference.
- Event links: `/curate?event=<prioritySetId>`. Footage Helper should register
  this link as the event's curation destination (same registration path as
  today's `/?videoSet=` link).
- Basic abuse limits on the save endpoint (per-identity rate limit).

Acceptance:
- A volunteer sees only the module. Navigating to `/` or any admin API with
  a volunteer session shows nothing extra.
- Saving a vote creates/updates one `curationReviews` document keyed by the
  volunteer's verified email; editing it does not add a second reviewer.
- A video with five volunteer votes averaging 8.5+ and one excerpt reaches the
  same pipeline state as the existing staff path (covered by a test using
  `videoQualitySummary` / `videoLibraryStatus`).

### 4. Button / number toggle (buttons default)

- The rating control shows the four buttons by default. A "Switch to numbers"
  link swaps it for a 1–10 input (0.1 steps allowed, matching historic
  forms); the link then reads "Switch to buttons". The choice saves to the
  curator's roster record and persists across devices.
- A numeric vote stores `numericScore` (0–10), `ratingSource: 'numeric'`, and
  the nearest button in `rating` using the same cut-offs as the legacy bridge,
  so staff views keep showing Dislike/Meh/Like/Moved me.
- `videoQualitySummary` averages `numericScore` for `ratingSource === 'numeric'`
  (as it already does with `legacyScore` for `legacy_import`). Generalize that
  branch; don't fork the scoring.
- Switching scale doesn't rewrite earlier votes.

Acceptance:
- Toggle persists after sign-out/sign-in and on another browser.
- A numeric 9.0 stores `rating: 'moved_me'`, `numericScore: 9`, and counts as 9
  in the average; a button Moved me counts as 10.
- Mixed example: five reviewers [moved_me, moved_me, like, numeric 8, numeric
  9] → average 8.9, passes 8.5.
- Existing legacy and button tests still pass.

Note for Sam's later review: in the historical replay, 8.5 passes ranged from
108 (everyone on numbers) to 174 (everyone on buttons) of 1,905 videos with
five or more reviewers. Add an admin-visible count of votes by
`ratingSource` so the threshold can be checked against real usage. Do not
change the threshold.

### 4b. Same button / number toggle for staff

- Offer the same "Switch to numbers" / "Switch to buttons" control in the staff
  video review in `public/app.js` (the rating select `gathering-video-score` in
  `public/index.html` and the video review save path). Buttons stay the
  default.
- Store the preference against the signed-in staff email in the same
  preference record the volunteer toggle uses (keep one scale-preference field
  for any reviewer email, so a person who is both staff and curator sees one
  setting).
- Staff numeric votes use the same storage and scoring as item 4
  (`numericScore`, `ratingSource: 'numeric'`, nearest-button `rating`). No
  separate staff scoring path.

Acceptance:
- A staff reviewer can switch, save a numeric vote, reload and still see
  numbers; the vote shows its nearest button in staff lists and the scoreboard.
- Staff and volunteer numeric votes on one video average identically.

Effect on the 8.5 bar: historically staff were about 5% of curation votes,
so their scale choice barely moves pass counts once volunteers are the main
voters. In Weaver today almost all live reviews are staff button votes, so
staff switching matters mainly for events with few volunteer votes. The
`ratingSource` count from item 4 covers staff too.

### 5. Curator email through the existing Mandrill sender

- Reuse `sendAssignmentMail`'s Mandrill call and secret. Add a volunteer
  message builder and its own tag, `weaver-volunteer-curation`. Keep one
  recipient per message, plain text, tracking off, sender and Reply-To as
  today.
- Messages: "new event to curate" (to all active curators when an event opens
  for curation), reminder, thank-you. Each links to `/curate?event=...` and
  carries a one-click unsubscribe link that sets the curator's status to paused
  in the roster. Sends skip paused/removed curators.
- Lift the buttonpoetry.com limit for volunteer sends only: volunteer mail
  takes recipients from the roster, not from `WEAVER_ASSIGNMENT_EMAIL_DOMAINS`.
  Leave staff assignment behavior unchanged.
- Volunteer copy says "sign in" and never "enter your work email".
- Staff trigger the "new event" send from an admin action with a preview of
  the recipient count and exact copy (the pattern in
  `docs/review-assignments.md`). Record per-recipient outcomes like
  `reviewAssignmentBatches` does; a repeated click must not double-send.

Acceptance:
- Unit tests with a fake fetch cover sent, queued, rejected, invalid and
  uncertain outcomes for the new tag.
- Preview lists the count and copy and sends nothing.
- Paused curators receive nothing; the unsubscribe link pauses only that
  curator.
- No real send until Sam approves a controlled first send.

### 6. Curator roster import

- One-off, admin-run script that builds the roster from:
  - Mailchimp audience "Volunteer Curators" (`e1562dbc30`) export: subscribed
    members → active; unsubscribed/cleaned → not imported or paused.
  - Sign-up responses sheet `1RTfxUtQY9Nbjv0HuQKegWzuSL2FWE2ekB6CALfHVLQE`
    (name, favorite poet, first/most recent book, how they found Button) as
    profile fields.
  - Roll Call `1Lbq_AoMnL5W-EiYnOKr7aHAzxTV64hNOdC1Lod-CJB8` "Removed from the
    Team" tab → removed.
- Dry run by default, printing counts per status; write only with an explicit
  flag.

Acceptance: dry run reports counts that match the audience's subscribed count
(557 on 2026-12-10) within known removals; no unsubscribed address becomes
active.

### 7. Import legacy volunteer scores

- Source: the 25 "Curation Scoring Tool" spreadsheets listed in the Curation
  Database's `SheetIndex` tab (`1oEDRA_GFFslBeqRYNJk9LntHa6GVtjriRVBWY9b3MbQ`),
  2018 through Q3 2026. One tab per event; header row has `Timestamp`, a
  reviewer column (`Email Address`, or `Curator's Name` / `Curator's Full Name`
  in 2018–19, missing in some 2021 tabs), then per video a score column and an
  `Additional Notes` column. Headers often embed the Drive URL of the video.
- Map each video to Weaver's `prioritySetId` + `sourceFileId` using the Drive
  file ID in the header where present. Rows that can't be matched go to an
  unmatched report, not into Firestore.
- Write through `upsert_curation_review` with `legacyImport: true`,
  `legacyScore`, `legacyNotes`, `legacyReviewedAt`,
  `legacySourceSpreadsheetId`, `legacySource: 'numeric_curation_form'`. This
  runs server-side only (admin script), never through a public endpoint.
- Skip scores outside 0–10; dedupe identical (event, video, reviewer, score)
  rows that appear in more than one file; one vote per reviewer per video
  (latest wins). Rows without a reviewer identity are kept as anonymous
  reviewers scoped to that tab and row.
- Dry run first: counts of votes, matched videos, unmatched rows, and how many
  matched videos would pass `VIDEO_AUTO_POLICY` (excluding the excerpt
  requirement). The import itself must not enqueue pipeline runs for
  historical videos; it only records evidence.

Reference numbers from the Curation project's read-only replay (all tabs,
before Drive-ID matching): 31,875 votes, 2,948 videos, 199 events; staff 4.9%
of votes; 1,905 videos with five or more reviewers; 108 pass 8.5 on raw
scores.

Acceptance:
- Dry run output close to the reference numbers, plus the matched/unmatched
  split.
- After a real import, a re-run changes nothing (idempotent).
- A current vote by the same reviewer on the same video is never overwritten
  (already covered by the bridge; keep the test).

## Order

1 → 2 → 3 + 4 (+ 4b) → 6 → 5 → 7. Item 1 can ship on its own. Volunteers shouldn't get
email (5) until the module (3) is live and Sam has approved a first send.

## Release

Use the existing release route in `docs/release-safety.md`. Run the full
Node (`node --test tests/`) and Python (`python3 -m unittest discover tests`)
suites before release. Don't send real email or run the real roster/score
imports without Sam's go-ahead.
