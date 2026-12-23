/**
 * The email a machine is known by, and the key its owner's employee no. is
 * looked up with. It is the address the machine's Office licence is registered
 * to, unless somebody typed another one. Pure.
 *
 * `detectedEmail` in `manualFields` means a person decided it -- including
 * deciding it is BLANK. Unlike the other hand-edited fields, clearing this one
 * does not hand it back to the scan: a licence still registered to the last
 * owner would put the wrong person straight back.
 */
export const DETECTED_EMAIL = 'detectedEmail';

/** Lower case, trimmed, and only something shaped like an address. */
export function emailOf(value) {
  const text = String(value ?? '').trim().toLowerCase();
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(text) ? text : null;
}

const ownerKey = (owner) => String(owner ?? '').trim().replace(/\s+/g, ' ').toLowerCase();
const isManual = (record) => (record?.manualFields ?? []).includes(DETECTED_EMAIL);

/** A stored row as it reads today: a machine scanned before the column existed shows its licence's email. */
export function withDetectedEmail(record) {
  if (!record) return record;
  const stored = emailOf(record.detectedEmail);
  if (isManual(record)) return { ...record, detectedEmail: stored };
  return { ...record, detectedEmail: emailOf(record.officeLicensedTo) ?? stored };
}

/**
 * What an import leaves in the column. `resolved` is the row about to be
 * written, `row` the one stored. A typed email stays unless the scan also
 * brings a different owner; a removed one stays removed until Office is
 * licensed to a different address.
 */
export function resolveDetectedEmail(resolved, row) {
  const scanned = emailOf(resolved.officeLicensedTo);
  if (!isManual(row)) return { ...resolved, detectedEmail: scanned };

  const kept = emailOf(row.detectedEmail);
  const newOwner = Boolean(ownerKey(row.owner) && ownerKey(resolved.owner))
    && ownerKey(row.owner) !== ownerKey(resolved.owner);
  const newLicence = Boolean(scanned) && scanned !== emailOf(row.officeLicensedTo);
  if (kept && !newOwner) return { ...resolved, detectedEmail: kept };
  // The licence did not move with the owner, so it cannot vouch for them.
  if (!newLicence) return { ...resolved, detectedEmail: null };

  return {
    ...resolved,
    detectedEmail: scanned,
    manualFields: (resolved.manualFields ?? []).filter((key) => key !== DETECTED_EMAIL),
  };
}
