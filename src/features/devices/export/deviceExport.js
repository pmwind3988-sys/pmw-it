import { formatMYT, MYT_OFFSET_MIN } from '../../../utils/malaysiaTime.js';
import { RENTAL_DATE_KEYS } from '../rental.js';
import { valueOfColumn } from '../columnSets.js';
import { isMultiValue, splitEntries } from '../multiValue.js';
import { securityRiskOf } from '../health.js';

/**
 * What the List's export holds, as plain typed rows: numbers stay numbers and
 * dates stay dates, so Excel can sort and add them up. Pure. The workbook and
 * the CSV both draw THESE rows, so the two files cannot disagree.
 */

/** A day with no time worth showing. Everything else dated is an instant. */
const DAY_KEYS = new Set([...RENTAL_DATE_KEYS, 'warrantyEnds']);

/** Hundreds of lines a machine: kept in full, but on one line, or every row would be a page tall. */
const ONE_LINE_KEYS = new Set(['installedSoftwareRaw', 'extraFields']);

const DAY_MS = 86400000;
const isBlank = (v) => v === null || v === undefined || v === '';

/**
 * Excel has no time zones: it shows the UTC clock of the Date it is given. So
 * the Malaysian clock is moved into it, and a day is cut back to its midnight.
 */
function excelDate(value, dayOnly) {
  const ms = new Date(value).getTime();
  if (!Number.isFinite(ms)) return null;
  const local = ms + MYT_OFFSET_MIN * 60000;
  return new Date(dayOnly ? Math.floor(local / DAY_MS) * DAY_MS : local);
}

const typeOf = (column) => {
  if (DAY_KEYS.has(column.key)) return 'date';
  if (column.kind === 'datetime') return 'datetime';
  return 'plain';
};

/** One cell: null, a number, a Date, a string, or a list of entries. */
function cellOf(column, type, device) {
  const value = valueOfColumn(column, device);
  if (isBlank(value)) return null;
  if (type !== 'plain') return excelDate(value, type === 'date');
  if (column.key === 'riskLevel') return securityRiskOf(value);
  if (typeof value === 'boolean') return value ? 'Yes' : 'No';
  if (typeof value === 'number') return Number.isFinite(value) ? value : null;
  if (Array.isArray(value) || isMultiValue(column.key)) {
    const entries = splitEntries(value, column.key).map((entry) => entry.text);
    return entries.length ? entries : null;
  }
  // Scanned names carry trailing spaces, which would widen the column and grow the row.
  return String(value).replace(/\r\n?/g, '\n').trim() || null;
}

/** Excel refuses a table with two headers alike, capitals ignored ("Drive serials", "Drive Serials"). */
function uniqueHeaders(columns) {
  const used = new Set();
  return columns.map(({ key, label }) => {
    let header = key.endsWith('Raw') && used.has(label.toLowerCase()) ? `${label} (raw)` : label;
    for (let n = 2; used.has(header.toLowerCase()); n += 1) header = `${label} (${n})`;
    used.add(header.toLowerCase());
    return header;
  });
}

export function buildDeviceExport(devices, columns, { title = 'Device list', note = '', now = Date.now() } = {}) {
  const headers = uniqueHeaders(columns);
  const shaped = columns.map((column, i) => ({
    key: column.key, header: headers[i], type: typeOf(column), oneLine: ONE_LINE_KEYS.has(column.key),
  }));
  const count = `${devices.length} machine${devices.length === 1 ? '' : 's'}`;
  return {
    title,
    madeOn: new Date(now),
    headline: [count, note, `made ${formatMYT(now, 'datetime12')}`].filter(Boolean).join(' · '),
    columns: shaped,
    rows: devices.map((device) => columns.map((column, i) => cellOf(column, shaped[i].type, device))),
  };
}

const pad = (n) => String(n).padStart(2, '0');

function csvCell(value, type) {
  if (value === null) return '';
  if (typeof value === 'number') return String(value);
  if (value instanceof Date) {
    const day = `${pad(value.getUTCDate())}/${pad(value.getUTCMonth() + 1)}/${value.getUTCFullYear()}`;
    return type === 'date' ? day : `${day} ${pad(value.getUTCHours())}:${pad(value.getUTCMinutes())}`;
  }
  // One line a machine: a line break inside a cell makes Excel open the row tall.
  const text = (Array.isArray(value) ? value.join('; ') : value).replace(/\s*[\r\n]+\s*/g, '; ');
  // A leading = + - @ would run as a formula in Excel; quote it as text.
  const safe = /^[=+\-@]/.test(text) ? `'${text}` : text;
  return /[",\r\n]/.test(safe) ? `"${safe.replace(/"/g, '""')}"` : safe;
}

/** The same rows as CSV, with a byte-order mark so Excel reads it as UTF-8. */
export function deviceCsv(exported) {
  const lines = [
    exported.columns.map((c) => csvCell(c.header)),
    ...exported.rows.map((row) => row.map((value, i) => csvCell(value, exported.columns[i].type))),
  ];
  return `\uFEFF${lines.map((line) => line.join(',')).join('\r\n')}\r\n`;
}
