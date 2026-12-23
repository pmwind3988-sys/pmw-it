import { describe, it, expect } from 'vitest';
import { describeFilters, filterOptions, filterRecords, readFilters, typeCounts } from './recordFilters.js';

const make = (name, over) => ({
  key: name, name, type: 'IN', day: '2026-12-07', employeeNo: '', position: '', entity: 'PMW', department: '',
  items: [], serials: [], remarks: '', signed: true, source: 'Power App', ...over,
});
const ROWS = [
  make('Aina', { items: [{ name: 'Laptop', quantity: null }], serials: ['SN-1'], position: 'Buyer' }),
  make('Bala', { type: 'OUT', day: '2026-11-30', items: [{ name: 'laptop', quantity: 1 }], entity: 'pmw', signed: false }),
  make('Chong', { type: 'Request', day: '', source: 'Portal', position: 'buyer ' }),
  make('Devi', { items: [{ name: 'Laptop', quantity: null }], entity: 'WB', position: 'Buyer' }),
];
const names = (query) => filterRecords(ROWS, readFilters(new URLSearchParams(query))).map((r) => r.name);

describe('filterRecords', () => {
  it('shows everything with nothing chosen', () => expect(names('')).toHaveLength(4));
  it('needs every word of a search, in any place', () => expect(names('q=laptop+aina')).toEqual(['Aina']));
  it('finds a serial', () => expect(names('q=sn-1')).toEqual(['Aina']));
  it('includes both end days, and leaves out a record with no date', () => {
    expect(names('from=2026-11-30&to=2026-12-07')).toEqual(['Aina', 'Bala', 'Devi']);
  });
  it('treats spellings alike', () => {
    expect(names('item=Laptop')).toEqual(['Aina', 'Bala', 'Devi']);
    expect(names('entity=PMW&position=Buyer')).toEqual(['Aina', 'Chong']);
  });
  it('reads yes and no', () => {
    expect(names('signed=no')).toEqual(['Bala']);
    expect(names('serial=yes')).toEqual(['Aina']);
    expect(names('source=portal')).toEqual(['Chong']);
  });
});

it('counts each type under the other filters, not under its own', () => {
  expect(typeCounts(ROWS, readFilters(new URLSearchParams('type=IN&item=Laptop'))))
    .toEqual({ '': 3, IN: 2, OUT: 1, Request: 0 });
});

it('offers one choice per value, spelt the commonest way', () => {
  expect(filterOptions(ROWS)).toEqual({ entity: ['PMW', 'WB'], item: ['Laptop'], position: ['Buyer'] });
});

it('says the filters in words', () => {
  expect(describeFilters(readFilters(new URLSearchParams('type=IN&signed=no')))).toBe('IN, not signed');
});
