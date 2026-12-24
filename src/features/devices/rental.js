import { brandOf } from './brandLogo.js';
import { cleanValue } from './parse/placeholders.js';
import { vendorOf } from './warranty/warranty.js';

/**
 * Rental laptops: a machine IT does not own but rents. Marked by hand from the
 * List's ticks (stored as `Rental` on the device row, never touched by an
 * import), and read here. Pure.
 */

/** "Highlight rental" in the List, OFF until turned on, remembered per browser. */
export const RENTAL_HIGHLIGHT_KEY = 'deviceHighlightRental';

export function readHighlightRental() {
  try { return window.localStorage.getItem(RENTAL_HIGHLIGHT_KEY) === 'on'; } catch { return false; }
}

export function writeHighlightRental(on) {
  try { window.localStorage.setItem(RENTAL_HIGHLIGHT_KEY, on ? 'on' : 'off'); } catch { /* this visit only */ }
}

export const isRental = (device) => device?.rental === true;

/** No maker the scan could read. */
const UNKNOWN_BRAND = 'OTHERS';
const FILLER_MAKER = /^(system manufacturer|o\.?e\.?m\.?)$/i;
const COMPANY_ENDING = /[\s,]+(inc|ltd|limited|corp|corporation|co|company|llc|gmbh)\.?$/i;

/** A maker the known list does not have, as the scan wrote it, less "Co., Ltd." and the like. */
function plainMaker(value) {
  let text = cleanValue(value) ?? '';
  if (FILLER_MAKER.test(text)) return '';
  while (COMPANY_ENDING.test(text)) text = text.replace(COMPANY_ENDING, '');
  return text;
}

/**
 * The machine's brand in capitals: DELL, HP, or whatever else it is (LENOVO,
 * ASUS, a maker nobody listed). OTHERS only when the scan names no maker.
 */
export function rentalBrandOf(device) {
  const vendor = vendorOf(device);
  if (vendor) return vendor.toUpperCase();
  const name = brandOf(device?.manufacturer)?.name
    || plainMaker(device?.manufacturer)
    || brandOf(device?.computerModel, device?.motherboardVendor)?.name
    || plainMaker(device?.motherboardVendor);
  return name ? name.toUpperCase() : UNKNOWN_BRAND;
}

/** How many of these machines are each brand: DELL, HP, then the rest by count, OTHERS (maker not known) last. */
export function brandCounts(devices) {
  const counts = new Map();
  for (const device of devices) {
    const brand = rentalBrandOf(device);
    counts.set(brand, (counts.get(brand) ?? 0) + 1);
  }
  const place = (brand) => ({ DELL: 0, HP: 1, [UNKNOWN_BRAND]: 3 }[brand] ?? 2);
  return [...counts]
    .map(([brand, count]) => ({ brand, count }))
    .sort((a, b) => place(a.brand) - place(b.brand) || b.count - a.count || a.brand.localeCompare(b.brand));
}

/**
 * A rental machine's paperwork, typed by hand and never touched by an import:
 * the order it came on (one order = many machines, one number), its contract
 * start and end, and the Period date on its label.
 */
export const RENTAL_FIELDS = [
  { key: 'rentalOrder', column: 'RentalOrder', label: 'Order no.', kind: 'text' },
  { key: 'rentalCompany', column: 'RentalCompany', label: 'Company', kind: 'text' },
  { key: 'rentalStart', column: 'RentalStart', label: 'Contract start', kind: 'date' },
  { key: 'rentalEnd', column: 'RentalEnd', label: 'Contract end', kind: 'date' },
  { key: 'rentalPeriod', column: 'RentalPeriod', label: 'Period', kind: 'date' },
];
export const RENTAL_DATE_KEYS = new Set(['rentalStart', 'rentalEnd', 'rentalPeriod']);

/** 'YYYY-MM-DD' from a date input → epoch ms at LOCAL noon (UTC midnight is the day before in Malaysia). */
export function dayFromInput(text) {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(text ?? '').trim());
  if (!match) return null;
  return new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]), 12).getTime();
}

/** Epoch ms → 'YYYY-MM-DD' for a date input; '' when none. */
export function inputFromDay(ms) {
  if (typeof ms !== 'number' || !Number.isFinite(ms)) return '';
  const d = new Date(ms);
  const pad = (n) => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
}

const same = (key, a, b) => (RENTAL_DATE_KEYS.has(key)
  ? inputFromDay(a) === inputFromDay(b)
  : String(a ?? '').trim() === String(b ?? '').trim());

/** The value every one of `devices` shares for `key`, or undefined when they differ. */
export function sharedValue(devices, key) {
  if (!devices.length) return undefined;
  const first = devices[0][key] ?? null;
  return devices.every((device) => same(key, device[key] ?? null, first)) ? first : undefined;
}

/** A contract end before its start is the one thing refused. */
export function rentalProblem(changes, device = {}) {
  const start = 'rentalStart' in changes ? changes.rentalStart : device.rentalStart;
  const end = 'rentalEnd' in changes ? changes.rentalEnd : device.rentalEnd;
  if (typeof start === 'number' && typeof end === 'number' && end < start) {
    return 'The contract ends before it starts.';
  }
  return null;
}

/**
 * What one machine's row needs for `changes` (any of rental + RENTAL_FIELDS):
 * the SharePoint body and the change-log lines, only for fields that differ.
 * Null when nothing would change.
 */
export function planRentalWrite(device, changes) {
  const body = {};
  const log = [];
  if ('rental' in changes && (device.rental === true) !== changes.rental) {
    body.Rental = changes.rental;
    log.push({ fieldName: 'rental', oldValue: device.rental === true ? 'Yes' : 'No', newValue: changes.rental ? 'Yes' : 'No' });
  }
  for (const field of RENTAL_FIELDS) {
    if (!(field.key in changes)) continue;
    const next = changes[field.key];
    if (same(field.key, device[field.key] ?? null, next ?? null)) continue;
    const show = (value) => (field.kind === 'date' ? inputFromDay(value) : String(value ?? '').trim());
    if (field.kind === 'date') {
      body[field.column] = typeof next === 'number' ? new Date(next).toISOString() : null;
    } else {
      body[field.column] = String(next ?? '').trim();
    }
    log.push({ fieldName: field.key, oldValue: show(device[field.key]), newValue: show(next) });
  }
  if (!log.length) return null;
  return {
    body,
    log: log.map((line) => {
      let changeType = 'Updated';
      if (!line.oldValue || line.oldValue === 'No') changeType = 'Added';
      else if (!line.newValue) changeType = 'Removed';
      return { ...line, changeType };
    }),
  };
}

/** Every order number (or, with `key`, any rental text field) in use, sorted, for the filter and the dialog's suggestions. */
export function rentalOrdersOf(devices, key = 'rentalOrder') {
  const orders = new Set();
  for (const device of devices ?? []) {
    const order = String(device[key] ?? '').trim();
    if (order) orders.add(order);
  }
  return [...orders].sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
}

export const UNASSIGNED_ORDER = '';

/**
 * The List's rows in rental-order groups: one group per order number, the
 * order whose EARLIEST contract start is oldest first (an order with no start
 * after those with one, by number), and every machine with no order number
 * last, under "Unassigned". Inside a group the List's own sort is kept.
 * Returns `{ rows, groups }`: `rows` regrouped, `groups` keyed by order with
 * its first row's index, count and earliest start.
 */
export function groupByOrder(rows) {
  const byOrder = new Map();
  for (const device of rows) {
    const order = String(device.rentalOrder ?? '').trim();
    // No order number but a Period date: grouped by that date instead of Unassigned.
    const period = order ? '' : inputFromDay(device.rentalPeriod);
    const key = order ? `order:${order}` : (period ? `period:${period}` : UNASSIGNED_ORDER);
    if (!byOrder.has(key)) {
      byOrder.set(key, {
        key, order, period: period ? device.rentalPeriod : null, rows: [], start: null, company: '',
      });
    }
    const group = byOrder.get(key);
    group.rows.push(device);
    if (!group.company) group.company = String(device.rentalCompany ?? '').trim();
    const start = device.rentalStart;
    if (typeof start === 'number' && Number.isFinite(start) && (group.start === null || start < group.start)) group.start = start;
  }
  const named = [...byOrder.values()].filter((g) => g.key !== UNASSIGNED_ORDER);
  // A Period-only group with no contract start is placed by its Period date.
  for (const g of named) if (g.start === null && g.period !== null) g.start = g.period;
  named.sort((a, b) => {
    if (a.start !== null && b.start !== null && a.start !== b.start) return a.start - b.start;
    if ((a.start === null) !== (b.start === null)) return a.start === null ? 1 : -1;
    return a.key.localeCompare(b.key, undefined, { numeric: true });
  });
  const ordered = byOrder.has(UNASSIGNED_ORDER) ? [...named, byOrder.get(UNASSIGNED_ORDER)] : named;
  const out = [];
  const groups = [];
  for (const group of ordered) {
    groups.push({ key: group.key, order: group.order, period: group.period, company: group.company, start: group.start, count: group.rows.length, firstIndex: out.length });
    out.push(...group.rows);
  }
  return { rows: out, groups };
}
