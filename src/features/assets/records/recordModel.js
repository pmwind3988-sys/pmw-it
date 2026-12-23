import { MYT_OFFSET_MIN } from '../../../utils/malaysiaTime.js';

/**
 * One In / Out record, whichever of the two places it came from: the "IT
 * Inventory" Power App, or a checklist signed in the portal. Pure.
 *
 * These are paper-trail records and nothing more. They are never matched to
 * the asset register, and no stock figure reads them.
 */

export const TYPES = ['IN', 'OUT', 'Request'];
export const SOURCES = { APP: 'Power App', PORTAL: 'Portal', IT: 'Added by IT' };
export const TYPE_MEANS = { IN: 'New joiner', OUT: 'Leaving', Request: 'Individual' };
/** What a request that names no item says, rather than an empty cell. */
export const NO_ITEM = 'Not stated';

const PREFIX = 'cr336_';
const LABEL = '@OData.Community.Display.V1.FormattedValue';

/** The Power App's tick boxes, named as the portal's own checklist names them. */
const TICKS = [
  ['laptop', 'Laptop'], ['mouse', 'Mouse'], ['monitor', 'Monitor'], ['keyboard', 'Keyboard'],
  ['speaker', 'Speaker'], ['earphone', 'Earphone'], ['phonesimcard', 'Phone & Simcard'],
  ['lockerkey', 'Locker Key'],
];

const line = (value) => String(value ?? '').replace(/\s+/g, ' ').trim();
/** What people type when there is nothing to type. */
const isFiller = (value) => /^(-+|nil|n\/?a|none)$/i.test(value);
const clean = (value) => (isFiller(line(value)) ? '' : line(value));
const paragraph = (value) => {
  const text = String(value ?? '').replace(/\r\n?/g, '\n').trim();
  return isFiller(text) ? '' : text;
};

/** One serial per line. Only line breaks part them: some serials hold spaces and dashes. */
export const serialLines = (value) => String(value ?? '')
  .split(/[\r\n]+/).map(clean).filter(Boolean);

export function typeOf(value) {
  const text = line(value).toUpperCase();
  if (text === 'IN' || text === 'OUT') return text;
  return 'Request';
}

const count = (value) => {
  const n = Math.floor(Number(value));
  return Number.isFinite(n) && n > 0 ? n : 1;
};

/**
 * The Power App's stored date as a plain day, `2026-12-07`. The UTC calendar
 * day on purpose: the app saved some times as Malaysian clock time labelled
 * UTC, and converting those would move afternoon records to the next day.
 */
export function appDay(value) {
  const ms = Date.parse(value ?? '');
  return Number.isFinite(ms) ? new Date(ms).toISOString().slice(0, 10) : '';
}

/** A true instant as its Malaysian day. */
function malaysianDay(value) {
  const ms = Date.parse(value ?? '');
  return Number.isFinite(ms) ? new Date(ms + MYT_OFFSET_MIN * 60000).toISOString().slice(0, 10) : '';
}

/** One row of the Power App's table, as read from Dataverse. */
export function fromPowerApp(row) {
  const get = (name) => row[PREFIX + name];
  const type = typeOf(row[`${PREFIX}type${LABEL}`]);
  const items = type === 'Request'
    ? [1, 2, 3]
      .map((n) => ({ name: clean(get(`itemrequest${n}`)), quantity: count(get(`quantity${n}`)) }))
      .filter((item) => item.name)
    : TICKS.filter(([key]) => get(key) === true).map(([, name]) => ({ name, quantity: null }));

  return {
    sourceId: String(get('itassetinoutid') ?? ''),
    version: String(row.versionnumber ?? ''),
    type,
    day: appDay(get('datesubmitted')),
    name: line(get('name')) || 'No name',
    employeeNo: clean(get('employeeno')),
    position: clean(get('position')),
    entity: line(row[`${PREFIX}entity${LABEL}`]),
    items,
    serials: serialLines(get('serialnumbers')),
    remarks: paragraph(get('remarks')),
    signed: Boolean(get('usersignatureid')),
    // IT's own signature is held in the row itself, as a picture written out in text.
    itSignature: String(get('itsignature') ?? '').startsWith('data:image') ? get('itsignature') : '',
  };
}

/** Items as SharePoint keeps them: one readable line each, `Laptop x 1`. */
export const itemLine = (item) => (item.quantity ? `${item.name} x ${item.quantity}` : item.name);

export function parseItems(value) {
  const text = String(value ?? '').trim();
  let lines = text.split(/\r?\n/);
  if (text.startsWith('[')) {
    // Checklists from before August 2026 kept their ticks as JSON.
    try {
      lines = JSON.parse(text).map((entry) => (typeof entry === 'string' ? entry : entry?.item ?? entry?.name));
    } catch { /* Not JSON after all: shown as written. */ }
  }
  return lines.map(line).filter(Boolean).map((entry) => {
    const match = /^(.+) x (\d+)$/.exec(entry);
    return match ? { name: match[1], quantity: Number(match[2]) } : { name: entry, quantity: null };
  });
}

/** One checklist signed in the portal, from `Asset Checklist Form`. Read only. */
export function fromChecklist(item) {
  return {
    key: `portal:${item.Id ?? item.ID}`,
    source: SOURCES.PORTAL,
    type: typeOf(item.FormMode),
    day: malaysianDay(item.FormDate) || malaysianDay(item.SubmissionDate),
    at: Date.parse(item.SubmissionDate ?? '') || 0,
    name: line(item.EmployeeName) || 'No name',
    employeeNo: clean(item.EmployeeNo),
    position: clean(item.Position),
    entity: line(item.Entity),
    department: line(item.Department),
    items: [...parseItems(item.AssetMatrix), ...parseItems(item.RequestedItems)],
    serials: serialLines(item.SerialNumbers),
    remarks: paragraph(item.OtherRemarks),
    signed: Boolean(item.SignatureUrl),
    signatureUrl: item.SignatureUrl ?? '',
    itSignatureUrl: '',
    signaturePending: false,
    gone: false,
    edited: line(item.EditedAfterSigning),
  };
}

/** The items as shown: one string each, never an empty list. */
export function itemTexts(record) {
  if (!record.items.length) return [NO_ITEM];
  return record.items.map((item) => (item.quantity ? `${item.name} × ${item.quantity}` : item.name));
}

/** Newest first; a record with no date goes last. */
export const byNewest = (a, b) => b.day.localeCompare(a.day)
  || (b.at ?? 0) - (a.at ?? 0) || a.name.localeCompare(b.name);

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

/** `2026-12-07` as `07 Dec 2026`. */
export function dayText(day) {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(day ?? '');
  return match ? `${match[3]} ${MONTHS[Number(match[2]) - 1]} ${match[1]}` : 'No date';
}
