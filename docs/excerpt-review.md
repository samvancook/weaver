# Excerpt review and corrections

Review queue and Extra review are two views of the same pending source records.
They are not consecutive approval stages. Review queue supports ordinary book,
release-catalog and video selections. Extra review focuses on uncertain catalog
or library matches, missing metadata and formatting differences. Its filters
and warnings do not themselves approve or reject anything.

| Choice | Meaning |
| --- | --- |
| Accept | Approve the excerpt and allow quote-image production. |
| Accept excerpt, skip graphic | Approve the excerpt for Poetry Please without either graphics lane. |
| Reject | Do not use this excerpt. This is separate from rejecting a returned graphic in Graphics QC. |
| Needs correction | Hold the excerpt for text or metadata repair; add a correction note. |
| No decision | Leave the record unchanged in Review queue or Extra review. |

In **Needs correction**, edit the existing author, title, book or excerpt fields.
Original source values remain preserved. Prefilled values are not edits; only
actual changes are saved as overrides.

Choose what happens next, then click **Save Corrections**:

- Keep **Needs correction** if the repair is unfinished. Saving a note does not
  remove the hold or the record from this queue.
- Choose **Return to review** to save the repair and clear the hold without
  approving the excerpt or requesting graphics. Refresh Books in Review queue
  to load the returned source.
- Choose either acceptance option if you have completed the repair and want to
  approve it now. The handoff uses the corrected text and metadata.
- Choose **Reject** if the excerpt should not be used.

**Apply Auto-Fixes** fills proposed metadata corrections into the form and
selects Return to review. Inspect those edits and click Save Corrections to
persist them. It does not approve or submit anything by itself.

Refresh Books when returning to another view that was already loaded. The
screens can hold older copies, but the server checks the exact source identity
and current decision before saving. A confirmed save followed by a refresh
failure is reported separately; refresh rather than resubmitting the batch.

Excerpt approval and downstream delivery are separate results. A queued video
excerpt still needs the existing delivery worker and receiver readiness checks.

PP maintenance duplicates use the receiver's explicit `maintenanceDuplicateOf`
pointer. An existing saved PP item ID is receipt-only work: manual retries and
scheduled video-excerpt checks must not send another import for it. Readback
follows at most eight authenticated pointer links, verifies the surviving
record's type, approved words, author/title and any supplied book/poem key, and
requires the same video parent for a redirected video excerpt. Missing targets,
cycles, changed content or unavailable pointer metadata stay held; a 404 does
not prove that an import is needed. An uncertain previous failure also remains
receipt-only even if its acknowledgement did not save a PP item ID.

Receipt reconciliation changes only the saved PP target after verifying the
complete chain. It retains the original source, approval, delivery timestamp,
old PP target and earlier receipt audit. Existing graphics stay on their repair
path rather than being recreated through the import endpoint. This does not
retarget graphics by matching titles or choose a different format.

The existing PP content lookup must expose the pointer to authenticated Weaver
reads, including for a hidden source ID, and expose `sourceContentId` on a video
excerpt survivor. Until that receiver contract is available, Weaver holds the
item without re-importing it. Anonymous access and PP maintenance writes remain
PP-owned.


### Legacy video receipt reconciliation (December 17)

Receipt-only reconciliation compares the complete current approved handoff twice.
Absent source timestamps stay empty for this comparison; a generated current time
is not evidence that the approval changed. Actual source timestamps and every
other handoff field still participate in the comparison. Delivery fingerprints,
PP ledger identity, current PP content and conditional ledger writes still apply.
A verified receipt promotes an acknowledged or uncertain attempt to received,
clears its active inspection warning, and retains the previous delivery state,
error and reconciliation in the audit. It never sends again. A prior staging audit
is not a verified receipt. Repeating a completed reconciliation is a no-op.
