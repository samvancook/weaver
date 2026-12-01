# Graphics QC: reject and revise

These decisions concern the returned graphic, not approval of the source excerpt.

| What you see | Choose | What happens next |
| --- | --- | --- |
| Correct content, but the graphic needs changes | Reject → Correct and recreate | Select the metadata or aesthetic issue and describe the change. Existing project links are checked before reuse; an identity conflict must be resolved. |
| The image belongs to another poem or excerpt | Reject → Mismatched graphic | Explain the mismatch. The completion is rejected for identity/pairing resolution; do not revise the wrong poem's project. |
| This graphic should not continue | Reject → Final reject | The graphic is rejected without requesting recreation. |
| The graphic is ready | Approve | Save QC, then check the separate Poetry Please delivery result. |

For a graphic that was already approved, use **Under the Hood → Send back to
P.I.G.** with a rework note. Its original approval remains in history.

## Mismatch pairing

In **Graphics QC → Mode → Mismatch pairing**, choose the book and load its rows.
Compare the expected text/title/author with the returned image. This screen is
an unresolved-mismatch review list; it does not automatically assign the image
to another excerpt or request a typography revision on the wrong project.

The producer must return the correct graphic under the original request for
fresh QC. A newer approved completion for the same request and exact text hash
removes the old mismatch from this work list. The rejected completion and its
assets remain in history. A final rejection or a revision request is not a
mismatch unless that reason was actually selected.

## Revising an already-approved graphic

Open the gear (**Under the Hood**), choose **Send back to P.I.G.**, choose the
book and load its rows. Select the approved graphic, enter the requested change
in **Rework note**, then click **Send selected back to P.I.G.**

Weaver reloads the saved completion and approval, checks any existing project
identity, and preserves the content identity and ordered card set. One revision
request is created per approved completion. Double-clicks and retries reuse the
existing request, including older requests, without resetting producer progress
or replacing the original instructions. Revise the returned completion again if
a later round is needed.

A confirmed request followed by a refresh error is reported as saved; refresh
the queue instead of resubmitting. The producer's replacement still comes back
for fresh Graphics QC. Requesting revision does not withdraw an already-delivered
graphic from Poetry Please or approve the replacement.

**Replace here** accepts an existing replacement image only for the supported
returned-PIG sheet queue. Other queues show an explanation instead of the action
or link field. The server rejects unsupported replacement requests before any
batch writes, including requests from an older browser tab. This does not add
replacement support to other queues or change their revision routes.

## Delivery and operational recovery

- **Poetry Please handoff** shows approved graphics and the separate delivery
  status. Approval alone does not prove delivery. **Deliver approved card
  metadata** sends the existing approved ordered card set; it is not a revision.
- **Retry failed handoffs** retries delivery, not QC or production. Weaver reloads
  the current saved approval, identity, assets and sheet row before sending.
  A stale, rejected, missing or duplicated selection rejects the whole batch
  before any send. Browser card metadata cannot replace the saved media.
- **Recover stalled P.I.G. requests** previews the chosen date window. Recovery
  returns eligible unfinished requests to production, preserving requests with
  completions or QC. It does not approve content or retry PP delivery.
- **Poetry Please repairs** tracks an existing receiver-origin repair. Syncing
  the exact request and retrying its status are writes, separate from viewing
  the list. The returned graphic still needs its normal QC decision.
- **Needs graphics / Coverage needs / Coverage** are production or diagnostic
  views. Their counts are not new editorial approvals or delivery receipts.

The operational buttons ignore repeated clicks while a request is pending.
A confirmed operation followed by a failed refresh keeps the confirmed result
visible and asks for a refresh, not resubmission. A lost response is reported as
unconfirmed: inspect the exact record before retrying. No automatic retry is
performed by these controls.

Required QC notes must contain the repair instructions themselves. Generated
reason labels and default explanatory text do not satisfy the existing note
requirement for a mismatch, a metadata fix or an aesthetic Other choice. Named
aesthetic choices and Final reject keep their existing note requirements.
