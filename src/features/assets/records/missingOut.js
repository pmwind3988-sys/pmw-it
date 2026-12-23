import { typeOf } from './recordModel.js';

/**
 * People with an IN and no OUT. Pure.
 *
 * Most of them simply still work here, so this is a list to choose from, never
 * a list of mistakes.
 */

const fold = (value) => String(value ?? '').toLowerCase().replace(/\s+/g, ' ').trim();
/** Only a number with a digit in it tells two people apart: many read "INTERN". */
const numberOf = (record) => {
  const text = fold(record.employeeNo).replace(/[^a-z0-9]/g, '');
  return /\d/.test(text) ? text : '';
};

export function samePerson(a, b) {
  const [x, y] = [numberOf(a), numberOf(b)];
  if (x && y) return x === y;
  return fold(a.name) === fold(b.name);
}

/** An OUT closes an IN from the same day or earlier. Without both dates, any OUT does. */
const closes = (out, record) => samePerson(out, record) && (!out.day || !record.day || out.day >= record.day);

/** Each such person's latest IN. `records` are newest first. */
export function missingOut(records) {
  const outs = records.filter((record) => record.type === 'OUT');
  const people = [];
  for (const record of records) {
    if (record.type !== 'IN' || people.some((seen) => samePerson(seen, record))) continue;
    people.push(record);
  }
  return people.filter((record) => !outs.some((out) => closes(out, record)));
}

/** Today in Malaysia, `2026-12-23`. */
export const today = (now = Date.now()) => new Date(now + 8 * 3600000).toISOString().slice(0, 10);

/** What is wrong with the day somebody left, or ''. */
export function outDayIssue(day, record, now = Date.now()) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(day ?? '')) return 'Choose the day they left.';
  if (day > today(now)) return 'That day has not come yet.';
  if (record.day && day < record.day) return 'That is before their IN record.';
  return '';
}

/** The OUT to save, from the IN it closes and what was typed. */
export function outRecord(record, { day, items, serials, remarks }) {
  return {
    type: typeOf('OUT'),
    day,
    name: record.name,
    employeeNo: record.employeeNo,
    position: record.position,
    entity: record.entity,
    items: items.map((item) => ({ name: item.name, quantity: item.quantity })),
    serials,
    remarks: remarks.trim(),
    signed: false,
    version: '',
  };
}
