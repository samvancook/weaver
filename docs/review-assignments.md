# Assign reviews

Status: implemented for review; not deployed. No live assignments or emails were
created during implementation. This is video curation only, not excerpt-approval
assignment or a replacement for the existing review and publication workflows.

In **Videos → Assign reviews**, sign in with the existing staff/admin account,
load the tools, select one event, enter staff work emails and optionally cap new
reviews per person. **Preview assignments** shows the proposed split and exact
email copy. Preview and progress reads never create assignments or send mail.
**Assign and email** is the only initial commit action.

The target is always five independent reviewers, including backlist videos.
Prior ratings and active assignments are excluded. Work is shared as evenly as
possible; restricted or already sent recordings are excluded. Additional formats
of an explicitly grouped performance are not independent review assignments.
If the selected people cannot fill the gaps, the preview reports the unplaced
slots. Editing a prior rating does not add an independent reviewer. Excerpts
remain optional for saving a rating; missing excerpt coverage is separate work.

Assignments are advisory. The emails open the existing rating UI, filtered to
exact assigned file groups. Enter the work email that received the assignment.
Links grant no access, do not encode an email or credential, and fail closed if
an assigned file is not available in the event. They do not authenticate a
reviewer's identity or prevent other qualified people from reviewing the video.
Existing access, normal rating saves, the 8.5/five-reviewer release policy,
rights, media, canonical identity, caption and receiver gates remain unchanged.

The progress table includes people who have not started: assigned, done, still
open, covered by other reviewers and removed from the active task. It reports
current review evidence, not clicks or an email-open estimate. Unknown source
reads fail visibly rather than inventing zero work. No due dates, automatic
reminders, reassignment controls or new reader portal are added in this slice.

## Durability and email outcomes

Weaver Firestore holds `reviewAssignmentState/current` (active reservations) and
`reviewAssignmentBatches` (immutable assignment identities plus email outcomes).
The atomic commit binds the observed reservation revision and creates the exact
preview-digest batch once. A stale preview returns 409. A repeated commit reads
the existing batch without sending again. The bounded slice supports 20 staff
recipients, 500 new review slots per batch, a 200-review per-person cap and 2,000
active reservation entries; it refuses excess rather than truncating work.

Email claims are conditional writes before calling Mandrill. Sent and queued are
provider acceptance states, not inbox-delivery proof. Rejected requests/recipients
are not_sent. Network timeouts, malformed responses and uncertain outcomes remain
uncertain; a lost result write leaves sending. Neither state is retried or taken
over automatically. The explicit **Send only unsent assignment emails** action
claims only not_sent recipients, rechecks current open work and skips recipients
whose work is already covered. Do not clear sending/uncertain without provider
message evidence. Refresh after an ambiguous browser timeout before further action.

The service refuses a new commit if Mandrill is not configured, so it cannot
silently create an assignment that it promised to email. It sends from the
existing Sam Button Poetry identity, with replies to Sam, using one recipient
per message. No real assignment or delivery test is implied by code tests.

## Runtime credential and release

Use the existing keyless Weaver runtime identity and Secret Manager binding.
`MANDRILL_AUTHOR_INVITE_API_KEY` is the server-only environment variable, mounted
from Weaver's `mandrill-review-mail` secret at an explicit enabled version during
the ordinary approved release. Do not add keys to source, fixtures, browser code,
local configuration or logs. The Weaver secret reuses the established Mandrill
credential; this upgrade does not rotate or broaden the provider key or change
PP resources. Runtime secret-level access is prepared; the Cloud Run environment
binding belongs to the release, not an incidental configuration-only rollout.

The provider key forbids users/ping2. Preserve that restriction; do not expand
permissions or send a real message just to test it. Delivery remains untested
until a separately authorized real assignment or controlled email acceptance.

Release through the existing source/image preflight and shared release claim.
Verify signed-out assignment APIs reject access, signed-in options/preview and
empty progress work, exact scoped links preserve reviewer state, and serving
assets include both public helper scripts and all three runtime modules. Such
read-only acceptance need not create a live batch. Record the exact secret
version reference and deployment commit in private recovery evidence.

## Reused code and checks

Planning, progress and mail mechanics are adapted from PP's Assign reads
(`functions/read-assignments.js`, blob
`cf286353487c141cc5c00a2dc8575f28c009c440`) and its Mandrill sender. PP's contest
assignments informed that implementation. PP era-specific vote targets, content
lanes, votes, collections and reader portal are not imported into Weaver.

Tests cover stale/current evidence, independent reviewer allocation, duplicate
commits, concurrency, exact scoped links, current progress, provider outcomes and
atomic storage preconditions. Browser form validation uses an isolated local
fixture and mocked provider/storage only. Live read-only planning with synthetic
recipients is evidence of source compatibility, not assignment or delivery.
