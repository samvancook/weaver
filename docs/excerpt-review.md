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
