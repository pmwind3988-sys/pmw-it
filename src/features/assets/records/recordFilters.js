import { TYPES, SOURCES, itemTexts } from './recordModel.js';

/** What the records list shows, decided by the address. Pure. */

export const FILTER_KEYS = ['q', 'type', 'from', 'to', 'entity', 'item', 'position', 'signed', 'serial', 'source'];

export function readFilters(params) {
  return Object.fromEntries(FILTER_KEYS.map((key) => [key, params.get(key) ?? '']));
}

const fold = (value) => String(value ?? '').trim().toLowerCase();

const haystack = (record) => [
  record.name, record.employeeNo, record.position, record.entity, record.department,
  record.remarks, ...itemTexts(record), ...record.serials,
].join(' ').toLowerCase();

const yesNo = (wanted, actual) => !wanted || (wanted === 'yes') === actual;

const TESTS = {
  // Every word has to be somewhere, so "laptop aina" finds Aina's laptop.
  q: (record, value) => fold(value).split(/\s+/).every((word) => haystack(record).includes(word)),
  type: (record, value) => record.type === value,
  // A record with no date is in no date range.
  from: (record, value) => Boolean(record.day) && record.day >= value,
  to: (record, value) => Boolean(record.day) && record.day <= value,
  entity: (record, value) => fold(record.entity) === fold(value),
  item: (record, value) => record.items.some((item) => fold(item.name) === fold(value)),
  position: (record, value) => fold(record.position) === fold(value),
  signed: (record, value) => yesNo(value, record.signed),
  serial: (record, value) => yesNo(value, record.serials.length > 0),
  source: (record, value) => record.source === SOURCES[value.toUpperCase()],
};

export function filterRecords(records, filters) {
  const active = Object.entries(filters).filter(([key, value]) => value && TESTS[key]);
  return records.filter((record) => active.every(([key, value]) => TESTS[key](record, value)));
}

/** How many of each type the OTHER filters leave, for the type buttons. */
export function typeCounts(records, filters) {
  const rows = filterRecords(records, { ...filters, type: '' });
  return Object.fromEntries([
    ['', rows.length],
    ...TYPES.map((type) => [type, rows.filter((row) => row.type === type).length]),
  ]);
}

/** Choices found in the records: "laptop" and "Laptop" are one, spelt the commonest way. */
function choices(values) {
  const groups = new Map();
  for (const value of values) {
    const key = fold(value);
    if (!key) continue;
    const spellings = groups.get(key) ?? new Map();
    spellings.set(value, (spellings.get(value) ?? 0) + 1);
    groups.set(key, spellings);
  }
  return [...groups.values()]
    .map((spellings) => [...spellings].sort((a, b) => b[1] - a[1])[0][0])
    .sort((a, b) => a.localeCompare(b));
}

export function filterOptions(records) {
  return {
    entity: choices(records.map((r) => r.entity)),
    item: choices(records.flatMap((r) => r.items.map((item) => item.name))),
    position: choices(records.map((r) => r.position)),
  };
}

/** The filters in words, for the exported file's heading line. */
export function describeFilters(filters) {
  const say = {
    q: (v) => `search "${v}"`,
    type: (v) => v,
    from: (v) => `from ${v}`,
    to: (v) => `to ${v}`,
    entity: (v) => v,
    item: (v) => v,
    position: (v) => v,
    signed: (v) => (v === 'yes' ? 'signed' : 'not signed'),
    serial: (v) => (v === 'yes' ? 'with a serial' : 'no serial'),
    source: (v) => SOURCES[v.toUpperCase()] ?? v,
  };
  return FILTER_KEYS.filter((key) => filters[key]).map((key) => say[key](filters[key])).join(', ');
}
