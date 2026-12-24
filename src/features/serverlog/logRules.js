import { formatMYT, MYT_OFFSET_MIN } from '../../utils/malaysiaTime.js';

/**
 * What one line of the server log is, and what makes one acceptable. Pure, and
 * read by the public form, the portal page and the server alike, so the three
 * cannot disagree.
 *
 * A record is `{ ref, timeIn, timeText, name, purpose, recordedBy, recordedOn,
 * extra }`. `timeIn` / `recordedOn` are ISO instants (or null). `timeText` is
 * what somebody typed into the Excel file by hand when it was not a date.
 */

export const LOG_LINK_KEY = 'serverLogLink';
export const MAX_NAME = 100;
export const MAX_PURPOSE = 500;
export const BY_VISITOR = 'Visitor (form)';
export const byIt = (name) => `Added by IT: ${name}`;

const EDITED = ' · Edited by IT: ';
/** Who recorded a visit, with who last corrected it. Only the latest editor is kept. */
export const editedBy = (recordedBy, name) => `${String(recordedBy ?? '').split(EDITED)[0]}${EDITED}${name}`.replace(/^ · /, '');

const OFFSET_MS = MYT_OFFSET_MIN * 60000;
// A clock a little ahead of the server's is not a visit in the future.
const CLOCK_SLACK_MS = 5 * 60000;

/** Control characters out (Excel refuses a file holding one), spaces tidied. */
function clean(value, { lines = false } = {}) {
  const text = Array.from(String(value ?? '').replace(/\r\n?/g, '\n'))
    .filter((char) => char === '\n' || (char.charCodeAt(0) >= 32 && char.charCodeAt(0) !== 127))
    .join('');
  return lines
    ? text.split('\n').map((line) => line.replace(/\s+/g, ' ').trim()).join('\n').replace(/\n{2,}/g, '\n').trim()
    : text.replace(/\s+/g, ' ').trim();
}

/** The name and purpose as they will be stored, and what is wrong with them. */
export function checkVisit(input) {
  const name = clean(input?.name);
  const purpose = clean(input?.purpose, { lines: true });
  const errors = {};
  if (!name) errors.name = 'Enter a name.';
  else if (name.length > MAX_NAME) errors.name = `Keep the name under ${MAX_NAME} characters.`;
  if (!purpose) errors.purpose = 'Enter the purpose of the visit.';
  else if (purpose.length > MAX_PURPOSE) errors.purpose = `Keep the purpose under ${MAX_PURPOSE} characters.`;
  return { name, purpose, errors };
}

/** "2026-12-24T10:42" on the Malaysian clock, as an instant. NaN when it is not a real time. */
export function parseMalaysianTime(value) {
  if (!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(String(value ?? ''))) return NaN;
  const wall = Date.parse(`${value}:00Z`);
  // A date that does not exist (31 February) rolls over on some engines.
  if (Number.isNaN(wall) || new Date(wall).toISOString().slice(0, 16) !== value) return NaN;
  return wall - OFFSET_MS;
}

/** An instant as the value a `datetime-local` input takes, on the Malaysian clock. */
export const toTimeInput = (epoch) => new Date(epoch + OFFSET_MS).toISOString().slice(0, 16);

/** An old record IT is typing in: the visit's rules, plus a time that has happened. */
export function checkOldRecord(input, now = Date.now()) {
  const visit = checkVisit(input);
  const epoch = parseMalaysianTime(input?.timeIn);
  if (Number.isNaN(epoch)) visit.errors.timeIn = 'Enter the date and time in.';
  else if (epoch > now + CLOCK_SLACK_MS) visit.errors.timeIn = 'The time in cannot be in the future.';
  else if (epoch < Date.UTC(2000, 0, 1)) visit.errors.timeIn = 'Check the year.';
  return { ...visit, epoch };
}

/** A record as the edit form shows it. A time nobody can read starts blank. */
export const toForm = (record) => ({
  timeIn: record.timeIn ? toTimeInput(Date.parse(record.timeIn)) : '',
  name: record.name,
  purpose: record.purpose,
});

const instant = (record) => (record.timeIn ? Date.parse(record.timeIn) : NaN);

/** Oldest first, as a log reads. A line with no readable time goes last. */
export function byTimeIn(a, b) {
  const [x, y] = [instant(a), instant(b)];
  if (Number.isNaN(x)) return Number.isNaN(y) ? 0 : 1;
  return Number.isNaN(y) ? -1 : x - y;
}

/** Newest first, as the page lists them. A line with no readable time still goes last. */
export function newestFirst(records) {
  const sorted = [...records].sort(byTimeIn).reverse();
  const timed = (record) => !Number.isNaN(instant(record));
  return [...sorted.filter(timed), ...sorted.filter((record) => !timed(record))];
}

export const shownTime = (record) => (
  record.timeIn ? formatMYT(instant(record), 'datetime12') : record.timeText || '—'
);

/** What the page shows: newest first unless `oldest`, cut down by words and by Malaysian day. */
export function filterLog(records, { q = '', from = '', to = '', oldest = false } = {}) {
  const words = q.trim().toLowerCase().split(/\s+/).filter(Boolean);
  return (oldest ? [...records].sort(byTimeIn) : newestFirst(records)).filter((record) => {
    const text = `${record.name} ${record.purpose} ${shownTime(record)}`.toLowerCase();
    if (!words.every((word) => text.includes(word))) return false;
    if (!from && !to) return true;
    if (!record.timeIn) return false;
    const day = toTimeInput(instant(record)).slice(0, 10);
    return (!from || day >= from) && (!to || day <= to);
  });
}

/** The saved link setting (a string or nothing) as its code, or null. */
export function linkCodeOf(raw) {
  try {
    const code = JSON.parse(raw)?.code;
    return typeof code === 'string' && /^[A-Za-z0-9]{10}$/.test(code) ? code : null;
  } catch {
    return null;
  }
}
