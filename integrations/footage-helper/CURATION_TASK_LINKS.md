# Event-specific curation links

## 2026-12-18: Helper now hands out the volunteer /curate link

`curationTaskUrl` from Helper is now `https://weaver.buttonpoetry.com/curate?event=<prioritySetId>`, the volunteer curation page. That is the link Helper shows as **Open this event’s volunteer curation page** and the one curation registration records in Inventory. It always uses the production host because curator sign-in is only authorized there. Helper also returns `staffReviewUrl` (`/?videoSet=<prioritySetId>` on the bridge) for staff.

The link only works for people on the active curator roster, and only once staff open the event for curation in Weaver (Assign reviews → open event). Opening it sends nothing.

Old Google Forms keep working. Registration adds the Weaver link next to an event's existing Google Form link (`docs.google.com/forms/…` or `forms.gle/…`) and never replaces or withdraws it. Any other existing link, including an earlier Weaver link, still blocks a second registration. The staff playlist box also accepts a same-site `/curate?event=` link and opens the same event.

## Original staff task link (2026-11)

The curation task identity is the existing Weaver `prioritySetId`. Share `https://<verified-weaver-origin>/?videoSet=<prioritySetId>`. It opens Excerpt gathering → Video and loads that exact event, with the current reviewer's progress. Opening a link does not write a review, decision, inventory submission, or publication.

The test Helper returns `curationTaskUrl` after a saved connection passes its current checks. Use **Check Weaver receipt**, then **Open this event’s curation task in Weaver**. Preview-only, incomplete, and inventory-changed results do not advertise a ready task link. The normal employee Helper deployment is separate from this test deployment.

Examples on the reviewed test bridge:

- MPMU: `https://footage-bridge---weaver-iasomqy6ja-uc.a.run.app/?videoSet=mpmu-2026-finals`
- PAGES: `https://footage-bridge---weaver-iasomqy6ja-uc.a.run.app/?videoSet=pages-matam-san-diego-2026-labc`

Unknown or malformed event IDs show an error; the tool does not fall back to a different queue. Completed reviewers see the completion state. Links carry no reviewer email or credential. Existing authentication and review-save rules apply. The playlist input also accepts same-site Weaver task links and retains Google Form support. Links to a different Weaver origin should be opened directly there, preserving deployment boundaries.

Inventory's `Curation!A2` and `B2` formulas read Add Curation Form submissions from response columns AX and AY. The URL column is passed through without parsing a Google Form ID. A Weaver task URL can therefore be represented in this read model using the existing event/link shape. This change does not submit or edit any production inventory record, alter readiness formulas, or change the live form's validation. Browser acceptance of the URL by that form remains a separate verification; do not claim that a production Add Curation Form submission was made.

An event-level link creates a destination for curation; it does not assign a named reviewer, certify event completeness, or approve publication. Preserve existing curation/review history when using it for already-reviewed events such as MPMU.
