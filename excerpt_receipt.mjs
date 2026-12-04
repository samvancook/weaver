import { createHash } from 'node:crypto';

const clean = value => String(value ?? '').trim();
export const excerptFingerprint = value => createHash('sha256')
  .update(clean(value).normalize('NFKC').replace(/\s+/gu, ' ').toLowerCase()).digest('hex');

// A bounded ledger read can prove a positive acknowledgement. An absent row
// cannot prove that PP has no record, and must never authorize a resend.
export function findExcerptAcknowledgement(record, health, canonicalVideoId = '') {
  if (health?.ok !== true || !Array.isArray(health.ledgers)) throw new Error('Receiver ledger unavailable.');
  const sourceRecordId = clean(record.sourceRecordId);
  if (!sourceRecordId) throw new Error('The excerpt has no source identity.');
  const matches = health.ledgers.flatMap(ledger =>
    ['completed', 'completed_with_errors'].includes(ledger.status)
      ? (ledger.outcomes || []).filter(row => clean(row.sourceRecordId) === sourceRecordId
        && ['created', 'updated', 'duplicate'].includes(row.outcome) && !row.error)
        .map(row => ({ ...row, importLedgerId: ledger.id })) : []);
  const ids = [...new Set(matches.map(row => clean(row.canonicalExcerptId || row.contentId)).filter(Boolean))];
  if (ids.length !== 1) throw new Error(ids.length ? 'Conflicting receiver identities require review.'
    : 'No exact acknowledgement in the checked receiver ledgers. This does not prove absence; do not resend.');
  const acknowledgements = matches.filter(row => clean(row.canonicalExcerptId || row.contentId) === ids[0]);
  if (canonicalVideoId && acknowledgements.some(row => clean(row.canonicalVideoId) !== canonicalVideoId)) {
    throw new Error('The receiver acknowledgement links a different or unconfirmed video.');
  }
  if (record.poetryPleaseItemId && record.poetryPleaseItemId !== ids[0]) throw new Error('The saved receiver identity conflicts.');
  return { sourceRecordId, canonicalExcerptId: ids[0], canonicalVideoId,
    importLedgerIds: [...new Set(acknowledgements.map(row => row.importLedgerId))] };
}

export function verifyExcerptReadback(record, acknowledgement, body) {
  const item = body?.item;
  if (!Array.isArray(item) || body.imageId !== acknowledgement.canonicalExcerptId
    || item[3] !== acknowledgement.canonicalExcerptId || item[7] !== clean(record.contentType || 'EXC')) {
    throw new Error('The current receiver excerpt is unavailable or has a different identity.');
  }
  if (!clean(record.excerpt) || excerptFingerprint(item[8]) !== excerptFingerprint(record.excerpt)
    || excerptFingerprint(item[0]) !== excerptFingerprint(record.author)
    || excerptFingerprint(item[1]) !== excerptFingerprint(record.poemTitle)) {
    throw new Error('The current receiver author, title or excerpt differs from the approved source.');
  }
  return { ...acknowledgement, verified: true, excerptFingerprint: excerptFingerprint(record.excerpt),
    checkedAtMs: Date.now(), checkedAt: new Date().toISOString() };
}

// A handoff may provide an exact legacy ledger handle without changing the
// original outcome. The receiver must independently bind all four identities.
export function findExactExcerptAcknowledgement(record, lookup, body, canonicalVideoId) {
  const source = clean(record.sourceRecordId), canonical = clean(lookup?.canonicalExcerptId), ledger = clean(lookup?.importLedgerId);
  if (!source || lookup?.sourceRecordId !== source || !canonical || !ledger || !clean(canonicalVideoId)
    || lookup.canonicalVideoId !== canonicalVideoId
    || record.poetryPleaseItemId && record.poetryPleaseItemId !== canonical
    || body?.ok !== true || body.received !== true || body.sourceRecordId !== source
    || body.canonicalExcerptId !== canonical || body.canonicalVideoId !== canonicalVideoId
    || body.importLedgerId !== ledger || body.bindingEvidence !== 'current_excerpt_and_completed_import_outcome') {
    throw Error('Exact receiver receipt does not confirm the expected source, excerpt, video and ledger; do not resend.');
  }
  for (const [field, expected] of [['author',record.author],['poem',record.poemTitle],['excerpt',record.excerpt]]) {
    if (!clean(expected) || excerptFingerprint(body[field]) !== excerptFingerprint(expected)) {
      throw Error('Exact receiver receipt differs from the approved source content.');
    }
  }
  return {sourceRecordId:source, canonicalExcerptId:canonical, canonicalVideoId,
    importLedgerIds:[ledger], bindingEvidence:body.bindingEvidence};
}

// Resolve only PP's explicit maintenance pointer. No title/text search, import,
// HTTP redirect or inferred replacement is an identity mapping.
export async function readSurvivingContent(itemId, readContent) {
  const requestedItemId = clean(itemId), chain = [], seen = new Set();
  let current = requestedItemId;
  for (let hop = 0; hop <= 8; hop++) {
    if (!current || current.length > 512 || /[\x00-\x1f/\\]/u.test(current) || seen.has(current)) {
      throw Error('Invalid or cyclic PP duplicate mapping; do not re-import.');
    }
    seen.add(current);
    const body = await readContent(current);
    if (!body || body.imageId !== current || (body.item && body.item[3] !== current)) {
      throw Error('PP content identity changed or is unavailable; do not re-import.');
    }
    const pointer = body.maintenanceDuplicateOf;
    if (pointer !== undefined && pointer !== null && pointer !== '') {
      if (typeof pointer !== 'string' || pointer !== pointer.trim()) {
        throw Error('Malformed PP duplicate mapping; do not re-import.');
      }
      chain.push({fromItemId: current, toItemId: pointer});
      current = pointer;
      continue;
    }
    if (!Array.isArray(body.item) || body.reviewOnly === true || body.maintenanceHiddenBy) {
      throw Error('PP survivor is unavailable or still hidden; do not re-import.');
    }
    return {body, requestedItemId, canonicalItemId: current, survivorChain: chain};
  }
  throw Error('PP duplicate mapping exceeds eight links; do not re-import.');
}

export function verifySurvivingContent(record, resolved, canonicalVideoId = "") {
  const {body, canonicalItemId, requestedItemId, survivorChain} = resolved;
  const item = body.item, type = clean(record.contentType || 'EXC');
  if (survivorChain.length && (canonicalVideoId || record.sourceVideoFileId)
    && (!canonicalVideoId || body.sourceContentId !== canonicalVideoId)) {
    throw Error('PP survivor has no matching video-parent binding; do not re-import.');
  }
  if (item[7] !== type || !clean(record.excerpt)
    || excerptFingerprint(item[8]) !== excerptFingerprint(record.excerpt)
    || excerptFingerprint(item[0]) !== excerptFingerprint(record.author)
    || excerptFingerprint(item[1]) !== excerptFingerprint(record.poemTitle)
    || clean(record.bookTitle) && excerptFingerprint(item[2]) !== excerptFingerprint(record.bookTitle)
    || clean(record.poemKey) && clean(body.poemKey) !== clean(record.poemKey)) {
    throw Error('PP survivor differs from the approved source; do not re-import.');
  }
  return {canonicalItemId, requestedItemId, survivorChain,
    excerptFingerprint: excerptFingerprint(record.excerpt)};
}
