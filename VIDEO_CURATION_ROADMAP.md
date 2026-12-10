# Weaver Video Curation Roadmap

## Roadmap status — 2026-12-08

Weaver 1.0 bounded stabilization is complete under the November 30 acceptance. Work is maintenance and existing-content resolution; no new product features are planned in this closeout. The current operating roadmap and private per-record evidence are in the Codex shared drive, Weaver, START HERE. Its December 8 roadmap section governs over the dated entries below.

Priority order:

1. Keep the documentation current, separating completed acceptance, active Weaver maintenance, owner dependencies and deferred proposals.
2. Inspect the remaining existing video review/media/scope cohorts from fresh authoritative records, then assign the actual content work using existing links and workflows. Historical counts are not a current queue inventory.
3. Recheck the upcoming book intake through the supported live Catalog contract. Publishing metadata alone is not readable poem text.
4. Maintain scheduled processing, exact delivery receipts, backup execution and the tested cloud recovery path.

Dependency work remains conditional: receiver survivor lookup/PR #131, Catalog identity decisions, and PP/Calendar-owned implementation. A posted handoff is not an accepted or completed return. Known receiver records must not be resent or re-imported to satisfy a missing receipt. Keep canonical/source identity, approvals and prior failure evidence intact.

Recorded closeouts include the review consolidation, reviewer-average scoring without an excerpt bonus, the approved 8.5/five-reviewer rule, durable excerpt processing, bounded Calendar acceptance, QC consistency and tested cloud recovery. These are dated acceptances, not a fresh audit of every live record. Closed Click/Waterfall and BPL media cases must not be reopened from older text below.

Historical curation backfill, broader legacy Sheet retirement and coverage-screen redesign remain deferred. Do not interpret old implementation suggestions as new authorization or active 1.0 requirements.

## Historical implementation and release record

All subsequent sections retain their original observation dates. Labels such as “current”, “remaining”, “next” and “pending” below describe that date only. They are not current execution instructions; consult the shared-drive roadmap and exact current records before acting. This documentation update does not deploy code or change data.

## Consolidated video review — 2026-11-10

Main Weaver and the existing footage-bridge/video-queues bookmarks now serve one consolidated release, verified at revision weaver-unified-review-f1ccc5bff2. The main site's newer Videos workspace and receiver/identity features are retained, with My review queue, My reviewed videos and Video library added to its repaired save flow. Event labels explicitly distinguish awaiting your review, reviewed by you and videos total; missing email prompts for identity rather than implying a personal count.

Sam's exact Tilt/Shift review is now saved once, rating moved_me, updated 2026-11-10T15:25:09Z. The canary reads five distinct reviewers and three excerpts for that file, all sixteen MPMU videos review-complete, and zero MPMU videos awaiting Sam in the priority queue. Videos remain accessible in the library; review completion does not publish them or close events.

75 focused tests pass. Complete pre-deployment snapshots retain 981 reviews, 43 gates and three intake receipts. Deployment evidence, exact source checksums, canary/live checks and before/after comparisons are retained privately under /private/tmp/weaver-unified-review-2026-11-10/. Post-deployment comparison found all 981 reviews, 43 gates and three intake records exactly unchanged. No rating, gate, media or inventory edit is part of consolidation. [Consolidated release evidence](UNIFIED_VIDEO_REVIEW_2026-11-10.md). Human guide: [Reviewing videos](VIDEO_REVIEW_QUEUE_GUIDE.md).

## Per-video queues and retained library — initial November 9 release

The initial queue release ran on the footage-bridge tag while main retained its newer workspace. The earlier four-reviewer Tilt/Shift snapshot and pending main merge are superseded by the verified November 10 consolidation above. The November 9 release note remains historical evidence; use the current consolidation receipt for counts, deployed scope and known limits.

## Missing curation destinations — 2026-11-09

## Current work — 2026-11-09

Released and verified: a separate Videos entry point (`/?view=videos`), event-scoped rankings and excerpt delivery, explicit next-step messages, review shortcuts and receipt-only reconciliation. Direct event links accept `prioritySetId` without changing the event identity. Existing review, excerpt selection, permissions and final-asset gates remain in force. A sent video with an unverified copy is distinguished from verified durable media; excerpt approval stays separate.

November 9 rollout verification caught an absent legacy SQLite file in a fresh container. Revision weaver-00533-knl was rolled back to weaver-00532-zmh before any excerpt status mutation or resend. The correction tolerates an absent legacy baseline without creating SQLite, keeps corrupt databases as errors, and initializes an absent durable record only from a freshly re-read approved source plus an exact verified receiver receipt. Full queues use the existing paginated Firestore collection reader instead of one request per source; exact-item reads stay scoped. Final checks passed 110 Node and 63 Python tests. Release checks must exercise a fresh container with no local runtime database and a full-size queue; mocked legacy rows alone do not verify hosted startup.

The excerpt status path still used the image-local SQLite ledger even when video gates used Firestore. New hosted writes now require Firestore `excerptHandoffs`; historical SQLite rows remain a read-only baseline, overridden by durable records. This does not reconcile historical delivery. Conditional receipt reconciliation preserves content, approval, source identity and original send time, retaining the previous failure and verified actor in its audit. Sheet compatibility follows durable persistence and cannot erase it on failure.

The receiver check requires an exact successful source acknowledgement in PP's protected import-health ledger and a fresh exact-item read with matching author, title and normalized text. Video excerpts also require the canonical video from Weaver's existing gate. A missing entry in the bounded ledger is unknown, not proof of absence. PP's exact-source lookup is needed for the unconfirmed cohort; do not resend from a stale mapping or text-only match.

Live November 9 evidence: focused commit `7dbd0e31e1dfdfbe921e969ef6a7db8ca4c705bc` serves as `weaver-00535-4bn` at verified 100% traffic; exact source, image digest and production health matched. Black Religion's exact source acknowledgement and current author/title/text verified, and its one failed handoff was reconciled to the existing canonical excerpt. An independent read returned exactly one sent record, correct canonical ID, unchanged content/approval/original send time, and the previous 502 retained in audit. No resend or editorial approval occurred. A later fresh read found 619 unresolved excerpts overall, including 102 video excerpts (86 failed, 16 queued). These supersede the earlier 607/103 snapshot. Two live sample checks had no exact acknowledgement in bounded receiver history; they remain unknown, not safe to resend.

PAGES' existing four-file lane is verified in the standalone workspace: one recorded review and three linked excerpts per video. The review shortcut loads all four items for the current reviewer, with navigation and related HV inventory / VV curation links. Reviewer-specific zero progress does not mean no one reviewed the videos. The playlist still marks written-approval evidence unlinked. Sam previously confirmed written author/filmmaker approval; link that existing evidence rather than substitute a book-release-form requirement. No new intake, rating, editorial decision or publication occurred.

Remaining dependency: PP's authenticated exact-source excerpt lookup contract is still requested in its shared-drive register. The remaining cohort cannot be retried from bounded-history absence or stale mappings. Browser control was restored through the supported tool; no user disconnection was established. Deployment used the existing disabled Cloud Build trigger pinned to each full focused SHA, followed by verified revision traffic assignment. No Cloud Shell or unpinned main deploy was used. PRs #84, #85 and #86 are merged, preserving staged Footage work. The shared-drive START HERE and PP register contain the exact execution receipt and current owner hand-back.

## Current status — 2026-11-05

The five held MPMU timeout transfers have verified successful durable-copy receipts and remain review-only. The missing Copaganda and Ode context was delivered and replayed without further change or primary-media replacement. Retry payloads and receipt comparisons now honor the exact saved excerpt selection rather than adding later gathered pulls. Exact private item/source/final IDs and independent receiver readbacks belong in the current Codex shared-drive video register; do not resend those completed items based on the historical blocker sections below.

Poetry Please's current handback reports eleven of thirteen BPL 4K primaries registered. The two remaining original-edit exports are defective and need Production replacement files and verified decode before receiver registration. Preserve canonical video identity and keep alternate formats/renditions separate from a new video send. This is an owner handback, not a new independent media validation by this release.

PR #76 integrates the released sender, receiver inspection, context/retry, graphics QC identity and Catalog fixes into main while preserving the pre-existing Footage work. The combined tree passed 103 Node and 26 Python tests, including Footage authentication and registration. The Python 3.9 test host used the equivalent `datetime.UTC` alias required by production Python 3.11. Main was not deployed wholesale; the manual release trigger remains disabled.

Completed follow-up — 2026-11-05:

- PRs #78/#79 add visible sign-in/session recovery, token expiry checks, popup failure handling and isolated attempt callbacks. Background requests do not open sign-in; 401 responses do not replay mutations. Explicit sign-in preserves unsaved forms. The focused release had a successful real Google sign-in and authenticated scoreboard read. Nine session regression tests cover recovery and stale responses. Server authorization/scopes and in-memory token storage are unchanged. Verification remains partial: a later Codex-browser Google popup timed out, showed the no-refresh retry message, and the next attempt remained pending when the test tab closed. The final authenticated scoreboard read was not verified; do not describe all sign-in failures as resolved. See the current Weaver START HERE in the Codex shared drive for exact release and test evidence.
- Sam approved removing the excerpt bonus. PR #80 makes candidate score equal the reviewer average while keeping excerpt counts and identities visible (`excerptBonus=0` is retained for API compatibility). Existing decisions and sent receipts are not rewritten.
- PR #80 also prevents an aggregate failure, missing result, duplicate result or absent receiver item ID from marking an excerpt sent. Exactly one successful acknowledgement for that source record is required. This repairs future status updates; it does not reconcile historical receiver state.

Still open:

- A current export-view audit found 216 keyed records among 1,313 approved records, plus 12 unkeyed pending rows. These are not persisted Firestore coverage counts. Strict current Catalog author/title/text matching did not resolve the pending rows; Catalog owns the source/edition check. Preserve existing keys and never infer them from titles or stale row IDs.
- The current excerpt handoff view contains 520 failed and 87 queued records. Historical error labels include metadata and source-video linkage problems; many metadata fields are now present, so labels alone are not retry preflights. PP has a read-only source-ID/receipt/mapping reconciliation request in the shared-drive video register. Do not bulk resend, replace content or mark old failures resolved without exact receiver evidence. The completed video transfers above remain separate.

The latest Footage roadmap separately reports the normal Helper PAGES connection live. Human intake-completeness/closure and Ollie OM/FV evidence review remain owner work. Neither transfer success nor a saved curation link certifies a complete intake or publication approval.

## 2026-11-04: Audited Helper curation-link registration

Goal: after a verified event connection, Helper records the event-specific Weaver task URL as the curation destination. This does not approve videos, close the event, or publish content.

1. Implement and exercise the operation in a separate Helper-owned test spreadsheet: preview, register, read back source plus effective Curation view, inspect history, withdraw, verify absence from the effective view.
2. Verify duplicate clicks, stale previews, interrupted writes, audit failures, changed records, and recovery. Keep uncertain results unresolved until readback confirms them.
3. Show operation ID, actor, time, destination and status in Helper, with a link to the durable audit. Withdrawal preserves historical source data and audit entries.
4. Preserve all existing Google Form registrations. Do not replace them automatically.
5. Before enabling production, implement the narrow canonical registration adapter and prove its derived-state reversal. The existing bound handler also indexes FV and updates closure state; do not call it wholesale. Production registration remains disabled in this implementation.

Implementation/runbook: [Curation registration](integrations/footage-helper/CURATION_REGISTRATION.md). Current code is a sandbox implementation; local tests alone do not establish live deployment or production readiness.

## Task Routing Resolution

This roadmap tracks the Weaver video-curation pilot only. The live, read-only set validation below is complete, and video pilot work has resumed in the Weaver workstream.

- Excerpt Database reliability, complete-dataset lookup, and consumer exports belong to the Excerpt Database workstream.
- Firestore deployment and separation from the legacy excerpt sheet belong to the Weaver workstream.
- Authenticated reviewer persistence and Poetry Please video handoff checks belong to the Weaver video-curation workstream.
- Do not infer that an excerpt is absent from the canonical database by searching only a partial Google Sheet export.

## Current Status

Engineering completed for the priority pilot:

- The five current 2026 Drive sets can be represented with Drive file IDs as stable identities.
- Reviewer ratings persist independently from excerpt selection.
- Full priority rankings retain every video and ignore blank legacy scores.
- Replacement Drive files can recover reviews only through a unique exact filename match.
- Reviewer-specific progress export includes reviewed, remaining, rating, excerpt count, and review time.
- Poetry Please handoff rejects raw footage and publication-restricted sources.
- Poetry Please receipt is not considered successful unless canonical video identity, reviews, and selected excerpt links are confirmed.
- The focused video handoff suite passes all 12 tests as of 2026-10-01. The broader JavaScript suite was not rerun for the FV/OM change.

## Immediate: Priority Video-Set Pilot

Next pilot gates:

1. Completed 2026-09-27: all five live sets load in Weaver: BPL Charm City, MN Writers Respond @ The Loft, MPMU Finals, Ollie Schminkey Action Cam, and Publisher's Poetry Slam 2026 - Camera Y.
2. Run one reviewer through an end-to-end progress test and compare the progress export with the visible Weaver state.
3. Verify `dislike`, `meh`, `like`, and `moved_me` all persist after reload without requiring excerpt selection.
4. Approve one safe test video with selected excerpt IDs and a publishable asset.
5. Confirm Poetry Please returns canonical video identity and acknowledges every review and selected excerpt link.
6. Record matched, missing, duplicate/version, and unresolved counts for the four-set pilot.
7. Only after those checks, decide whether the priority pilot is ready for normal staff use.

### Live Validation Snapshot: 2026-09-27

- BPL Charm City 2026: 54 videos; no blank author/title fields; every video has at least one linked Weaver excerpt.
- MN Writers Respond @ The Loft: 12 videos; no blank author/title fields; every video has at least one linked Weaver excerpt.
- MPMU 2026 Finals: 16 videos; one video has no linked excerpt: Keaghan O'Brien / `Tilt (slash) Shift` (`1vW708q89C8fKxxi2S5Gi2oOBTXtFOQG5`).
- Ollie Schminkey Action Cam: 11 videos; no blank author/title fields; every video has at least one linked Weaver excerpt.
- Publisher's Poetry Slam 2026 - Camera Y: 22 videos; Logan Lopez / `Audition` has no linked excerpt (`1vZqbwF4sJS4SXOHZZw3Gb2PTaxpa1Eem`).
- Sophie Wang (`1t4PYbVXgdDU9jPURqbeY7W9s6MglDJBj`) is marked `opted_out`, has no poem title, and is correctly publication-restricted.
- Total: 115 videos, two without linked excerpts, and one correctly restricted opt-out.
- Aggregate progress and rating-persistence verification remain pending because those operations require the approved signed-in Weaver admin/reviewer workflow.

Operational rules:

- Treat the Drive file ID as stable source-video identity and retain exact folder/file provenance.
- Keep raw footage links and reviewer identities in Weaver.
- Send only approved excerpts, publishable media, and appropriate curation fields to Poetry Please.
- Enrich from Footage Inventory when available without blocking initial review.
- Deployed in `weaver-00448-76v`: a score of 9.0 with five distinct normalized reviewer emails triggers auto-advance, but that automatic trigger has not been live-tested. A controlled manual same-file FV handoff passed. Source and final-asset classification use Drive folder ancestry; an FV may be its own final asset, while OM requires a separately verified FV. Firestore conditionally claims handoffs once; uncertain responses require reconciliation rather than blind retry. Later reviews remain allowed without a second initial send. Revisit score formula and later-review updates after the pilot.

### FV / OM Intake Contract

- `FV` means Finished Video; `OM` means Original Media. Record the type when the footage first enters Weaver, keyed to the exact Drive file ID and stable video/poem identity. Do not infer type from filename, resolution, review history, or whether the handoff URL differs from the review URL.
- Track release clearance separately from FV/OM. An FV is eligible for direct Poetry Please handoff only after release clearance and curation approval. An OM can be reviewed and excerpted in Weaver but must go to editing; attach its later FV without changing the review/video identity.
- Unknown or mixed intake remains unclassified and blocked from automatic publication until explicitly classified. Preserve an audit trail for classification changes. Confirm the pilot folders' actual FV/OM types before backfill.
- The exit-time different-file check has been replaced with FV, release, and asset-identity validation. The exact reviewed file may be the publishable FV; a different file is not automatically publishable. Poetry Please accepted one controlled same-file FV handoff on 2026-10-01.
- Auto-advance currently runs when a review is saved; it does not retroactively process all previously qualified videos. The manual FV canary passed, but test the automatic trigger and an OM-to-edited-FV transition before bulk reconciliation.

### Review FV / OM Classification After Pilot

- The first implementation classifies video sources from their Drive folder ancestry at review intake. The four edited pilot folders resolve to FV; the Camera Y pilot resolves through the Original Media structure. Unknown or mixed paths do not auto-publish.
- Review this design after an OM-to-edited-FV handoff. The controlled FV same-file handoff passed; still verify release clearance independently and confirm reviews/excerpts retain their original video identity when an OM gains an FV.
- Likely improvements: use a maintained folder-ID registry or Footage Inventory role evidence in addition to folder-name markers; show classification evidence and ambiguity to admins; persist and audit deliberate reclassification; handle moves, shortcuts, and assets recorded in both FV and OM roles. Do not turn a folder label alone into permanent content truth.
- Deployed 2026-10-01 as `weaver-00448-76v` (100% traffic). Jay Ward / "Critical Blues Theory 101" (`1XR1vNwCYvcj5alxx3Qri0deH9IqM4UFK`) passed the same-file FV canary: Weaver sent one handoff, Poetry Please created `WEAVER-VV-58A0A3F8AA4BA88E2BC3D599`, its admin row shows 11 reviews and 6 selected excerpt IDs, and its video plays from Poetry Please storage. A redundant final-file ancestry lookup initially returned unknown; the deployed fix reuses the already verified FV classification when the exact reviewed Drive file is the final asset. The sent view contains this record once.

### Priority Video And Video Lanes

- Locally implemented: group video sets into Priority Video and Video using their existing records; this changes only the displayed lane, preserving reviews, excerpts, scores, source identities, and publication gates. Deployment and live verification remain pending.
- Confirmed transition rule: move an event out of Priority Video only when every video in the event has at least five reviews from distinct normalized reviewer emails and at least three saved excerpts. A video below either minimum keeps the whole event in Priority Video. This is a curation-progress rule, not an authentication gate; the user confirmed existing tracked emails are sufficient.
- Revisit the five-review requirement before volunteer curators affect lane completion.

### Live Deployment And Canary: 2026-10-01

- The approved `deploy-cloud-run.sh` workflow deployed Weaver revision `weaver-00446-jrg` to 100% of Cloud Run traffic. The live UI reported that revision and loaded the video scoreboard and review queue.
- At the time of revision `weaver-00446-jrg`, the Poetry Please send canary had not passed. The earlier Black Chakra / "He's Too Loud, He Sounds So Urban" handoff was marked `failed`; do not retry it until its Poetry Please outcome is reconciled. The later Jay Ward same-file FV canary passed in `weaver-00448-76v` as recorded above.
- Next: test the automatic five-review/9.0 trigger on one controlled FV and test an OM-to-edited-FV transition. Reconcile uncertain historical handoffs before retrying them; do not bulk send from the scoreboard yet.

### Video Excerpt Review Lane

- Exact-match first pass: a new video pull with the same author, book, poem, and text as exactly one approved Weaver text excerpt inherits excerpt approval. Weaver retains the video pull and its canonical source record ID, counts its reviewer evidence in video scoring, and does not send a second excerpt or graphics handoff. Ambiguous, unapproved, or unmatched pulls remain in review. This does not retroactively reconcile older pulls or prove that the separate excerpt DB and Poetry Please have a canonical occurrence link; add that contract before cross-source backfill. The `approved / 3` target counts distinct text per video.
- Deployed in `weaver-00449-jxp`, with the frontend cache fix in `weaver-00450-rqv`: the `Video excerpts` review picker groups pending excerpts by event and source video. It shows a provisional `approved / 3` count based on distinct normalized video-excerpt text and refreshes after decisions save. The existing approval chain and real book metadata are unchanged. Live Chrome verification on `00450` showed 37 BPL Charm City videos in one event group with saved counts, including `Critical Blues Theory 101` at `1/3 approved`. The old page persisted because the unchanged app.js URL had a one-year immutable cache header; the asset URL was changed and JS/CSS now revalidate.
- The former combined pseudo-book had 150 pending rows, 113 distinct displayed excerpts, and 28 additional pulls. Complete the event/video review experience by making below-target videos easy to find even when they have no pending excerpts; do not rewrite real book metadata to the event name.
- Show `approved / 3` for each canonical video, counting distinct approved excerpts rather than gathered pulls. Make below-target videos easy to find; update counts after decisions save.
- Rank candidates within a poem/video by the number of distinct reviewers who selected the same normalized excerpt. Preserve each original pull and reviewer attribution; ranking is guidance, not automatic approval. Define a stable excerpt grouping key before merging near-duplicates.
- Keep approved video and excerpt handoffs separate while retaining their shared video/poem source identity. Do not add another excerpt-content source of truth.

## Later: Historical Curation and Video Backfill

- Normalize the 2018-2026 quarterly curation responses into reviewer-level durable review records.
- Reconcile those records with the historical Curation Database `All_Responses` archive and `Scoreboard` aggregates.
- Join exact video assets through Footage Inventory identity and use the existing Looker export as a delivery and verification artifact, not source truth.
- Preserve historical 0.0-10.0 values and derive categorical compatibility without overwriting the original score.
- Backfill approved video/poem curation aggregates into Poetry Please without sending unedited footage links or reviewer PII.
- Produce matched, ambiguous, duplicate/version, missing, and unresolved reconciliation counts before retiring old operational forms.

## Related Work That Must Remain Tracked

### Excerpt Database Reliability

- Database-wide presence checks must query the canonical database or the complete export, never an arbitrary Sheet row range.
- Regression case: Rudy Francisco / *Helium* / “Tragedy and silence ... exact same address” resolves to “Complainers”; it was previously missed because only the first 15,000 rows of a 47,461-record export were searched.
- Give QI and video consumers a stable full-dataset lookup contract with normalized quote matching.
- Preserve source IDs and exact provenance when approved video excerpts enter the excerpt database.

### Weaver And Legacy Sheet Separation

- The previously prepared Firestore excerpt dual-write work is recoverable from commit `4764253`, including `WEAVER_EXCERPT_FIRESTORE_CUTOVER.md`, `backfill_weaver_excerpt_firestore.py`, and `weaver_runtime_sync.py`; reconcile it with current Weaver before restoring or deploying it.
- Do not freeze the legacy excerpt sheet until Weaver intake, review, corrections, and approved export no longer depend on it.
- Require a sheet-disabled end-to-end test before declaring the legacy sheet archival-only.

### Catalog Reconciliation

- Continue edition and title normalization decisions in `CATALOG_RECONCILIATION_ROADMAP.md`.
- Keep catalog ambiguity separate from missing excerpt coverage; neither should be inferred from a partial consumer export.

### 2026-11-04 follow-up: derived states and live preflight

- Synthetic-only integration passed against the relevant live formulas and a real, separate Google Form: open-event registration/withdrawal updates both needs-curation lists, Curation, Event Worksheet J and the close picker; closed-event registration never reopens or requeues the event.
- Live synthetic failure injection proved recovery after picker failures in both directions without another source append. Three withdrawn source rows and 26 retained audit entries were independently read back.
- Test Helper v53 includes a read-only live inventory preview. PAGES has no preflight blockers; MPMU already has a curation link and is closed, so preserve it.
- No production writer has been enabled or implemented. Next: the narrow PAGES-only production adapter and scoped pilot, with its audit stored in a Helper-owned file. The remaining production boundary is explicit; synthetic tests do not establish live production reversal.
- Full production-copy testing was rejected by automatic approval review. No full copy was made; the harness uses synthetic event records and the relevant formulas instead.

### Prepared next step: PAGES-only live adapter, disabled (v54)

The narrow production adapter is implemented and deployed to the test Helper, with history visible there and audit in a separate Helper-owned file. 45 focused tests pass. Live preparation verified the disabled state; an unauthorized register request was refused, with zero audit records and zero PAGES curation-source rows independently read back. No production registration or picker write has been executed.

The next action is an explicitly approved exception to the prior “new sheets only” instruction: append one PAGES curation-link registration and refresh only the canonical close-event picker. Preserve formulas, existing registrations, closure state and reviews. Then verify the full affected state. Production withdrawal remains unverified until a specifically scoped live exercise; synthetic reversal and failure recovery passed earlier.

### Eric's reported corrections and repair intake — 2026-11-04

A fixed executor and read-only Helper report now stage five remaining reports from Eric's email; Symone's earlier correction was verified complete. The exact plan is 20 literal cells with separate before/after audit and targeted performer-picker refresh. Automatic approval review rejected production execution because of the standing new-sheets-only instruction; no repairs have been applied. Await the specific exception before retrying. The PAGES registration pilot remains separately disabled.

[Reported repair plan and system roadmap](integrations/footage-helper/REPORTED_REPAIRS.md) records the source evidence, dependencies, extra Donte/Mariam issues, historical Garner alias and implementation boundaries. Next product slice: report issues from an event/title in Helper, catch folder/video and exact-identity mistakes during intake, then let the video team approve narrowly supported fixes with audit/undo. General issue intake and staff permissions are not implemented yet.

### Eric corrections executed from source inputs — 2026-11-04

The user explicitly instructed confirmation followed by execution, with filename inputs on Form Responses 1 and propagation to the destination. The prior blocked plan was revised: all 20 inputs are now in Form Responses 1, including six O filenames and six AW links. A scoped refresh reads those source inputs into six generated filename outputs. Every source column header/value and destination mapping was checked.

The full apply/undo round trip passed in an isolated workbook/Form with exact restoration of source, title values, formulas, choices, navigation/Other settings and help. Production operation `31b3bf52-ae4e-4fba-ace7-1c4503ce7698` then passed VERIFIED with zero errors. Independent readback confirmed the 20 source inputs, six generated filename/link outputs and canonical registry/title counts. Separate audit stores all preimages. Normal Helper remains v43; test Helper v59. 51 focused tests pass. PAGES curation registration remains separately disabled.

The Donte clip-17 duplicate / clip-15 gap, Mariam folder/duplicate-title case and historical Garner alias migration remain review items; no speculative replacement or deletion was performed. See [current report and rollback evidence](integrations/footage-helper/REPORTED_REPAIRS.md). Next product slice remains staff issue reporting and supported source-based repairs in Helper, so the case/owner/status no longer live only in Sam's email.

## Durable excerpt delivery — 2026-11-16

Implemented in the durable video-excerpt delivery repair: separate source saves from receiver delivery; reuse the existing Scheduler and Firestore ledger; claim each exact source before sending; reconcile uncertain outcomes without automatic resends. See [VIDEO_EXCERPT_DELIVERY.md](VIDEO_EXCERPT_DELIVERY.md). Release and live verification evidence belongs in the operational shared-drive record.

Remaining acceptance: observe a real newly approved excerpt through the managed queue and verify its exact PP receipt; obtain an exact-source receiver receipt lookup so old or uncertain imports do not depend on bounded recent history; confirm PP caption/readiness output and Calendar consumption independently. Approval saved with queue persistence failure must remain an explicit unresolved delivery warning.

## Event metadata contract — 2026-11-16

Use an explicit source-event display label independently of the review-set/camera label. A display-label correction must preserve reviewed source IDs, canonical IDs, editorial decisions and camera provenance. Check the current owner register revision before publishing a cross-project diagnosis; a concurrent handoff can supersede a previously correct label.

Follow-up: provide a typed metadata-only correction path with version preconditions and a readback receipt, instead of reusing an editorial decision save. Track transient receiver errors separately from identity conflicts, and confirm their recovery through scheduled checks before closing them. Retain exact source/output/caption readiness as the acceptance boundary.
