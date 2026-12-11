// Public review input is never an import or an identity authority.
const ratings = new Set(['dislike', 'meh', 'like', 'moved_me']);
export function reviewInput(payload = {}, principal) {
  if (!principal?.email) throw Object.assign(Error('reviewer_authentication_required'), {statusCode:401});
  const out = {};
  for (const key of ['prioritySetId','sourceFileId','notes','eventName','author','poemTitle','bookTitle','excerptRecordId']) {
    if (typeof payload[key] === 'string') out[key] = payload[key].trim();
  }
  if (String(out.notes || '').length > 10000) throw Object.assign(Error('Review notes are too long'), {statusCode:400});
  out.reviewerEmail = principal.email.trim().toLowerCase();
  out.rating = typeof payload.rating === 'string' ? payload.rating.trim().toLowerCase() : '';
  if (payload.numericScore !== undefined && payload.numericScore !== null && payload.numericScore !== '') {
    if(typeof payload.numericScore !== 'number' || !Number.isFinite(payload.numericScore) || payload.numericScore < 1 || payload.numericScore > 10
      || Math.abs(payload.numericScore*10-Math.round(payload.numericScore*10))>1e-8)throw Object.assign(Error('Numeric score must be 1–10 in steps of 0.1'),{statusCode:400});
    out.numericScore=payload.numericScore;
    out.ratingSource='numeric';
    out.rating=payload.numericScore<3.75?'dislike':payload.numericScore<6.25?'meh':payload.numericScore<8.75?'like':'moved_me';
  }
  if (!ratings.has(out.rating)) throw Object.assign(Error('Choose a curation rating'), {statusCode:400});
  return out;
}

export async function acceptVideoReview(req, payload, {verify, save}) {
  const principal = await verify(req);
  return save(reviewInput(payload, principal));
}
