import { describe, it, expect } from 'vitest';
import {
  isRental, rentalBrandOf, dayFromInput, inputFromDay, planRentalWrite, rentalProblem, sharedValue, rentalOrdersOf, groupByOrder, brandCounts,
} from './rental.js';

describe('rental', () => {
  it('is rental only when marked true', () => {
    expect(isRental({ rental: true })).toBe(true);
    expect(isRental({ rental: null })).toBe(false);
    expect(isRental({})).toBe(false);
  });
  it('names the brand, whatever it is, and says OTHERS only when no maker was read', () => {
    expect(rentalBrandOf({ manufacturer: 'Dell Inc.' })).toBe('DELL');
    expect(rentalBrandOf({ manufacturer: 'HP', computerModel: 'HP ProBook 440' })).toBe('HP');
    expect(rentalBrandOf({ manufacturer: 'LENOVO' })).toBe('LENOVO');
    expect(rentalBrandOf({ manufacturer: 'ASUSTeK COMPUTER INC.' })).toBe('ASUS');
    expect(rentalBrandOf({ manufacturer: 'Micro-Star International Co., Ltd.' })).toBe('MSI');
    expect(rentalBrandOf({ manufacturer: 'Dynabook Inc.' })).toBe('DYNABOOK');
    expect(rentalBrandOf({ manufacturer: 'Illegear Co., Ltd.' })).toBe('ILLEGEAR');
    expect(rentalBrandOf({ manufacturer: 'System manufacturer', motherboardVendor: 'ASUSTeK COMPUTER INC.' })).toBe('ASUS');
    expect(rentalBrandOf({ manufacturer: 'To Be Filled By O.E.M.' })).toBe('OTHERS');
    expect(rentalBrandOf({})).toBe('OTHERS');
  });
});

describe('rental paperwork', () => {
  const day = dayFromInput('2026-09-01');
  it('stores a picked day at local noon and reads it back', () => {
    expect(new Date(day).getHours()).toBe(12);
    expect(inputFromDay(day)).toBe('2026-09-01');
    expect(dayFromInput('')).toBeNull();
    expect(inputFromDay(null)).toBe('');
  });
  it('writes only the fields that change', () => {
    const device = { rental: true, rentalOrder: 'PO-1', rentalStart: day };
    expect(planRentalWrite(device, { rentalOrder: ' PO-1 ', rentalStart: day })).toBeNull();
    const plan = planRentalWrite(device, { rentalOrder: 'PO-2', rentalPeriod: day });
    expect(plan.body).toEqual({ RentalOrder: 'PO-2', RentalPeriod: new Date(day).toISOString() });
    expect(plan.log.map((l) => l.changeType)).toEqual(['Updated', 'Added']);
  });
  it('clears a date with null and an order with an empty string', () => {
    const plan = planRentalWrite({ rentalOrder: 'PO-1', rentalEnd: day }, { rentalOrder: '', rentalEnd: null });
    expect(plan.body).toEqual({ RentalOrder: '', RentalEnd: null });
    expect(plan.log.every((l) => l.changeType === 'Removed')).toBe(true);
  });
  it('marks as rental alongside the paperwork', () => {
    expect(planRentalWrite({}, { rental: true, rentalOrder: 'A' }).body).toEqual({ Rental: true, RentalOrder: 'A' });
  });
  it('refuses an end before the start, using the stored start', () => {
    expect(rentalProblem({ rentalEnd: day - 86400000 }, { rentalStart: day })).toMatch(/ends before/);
    expect(rentalProblem({ rentalEnd: day }, { rentalStart: day })).toBeNull();
  });
  it('finds a shared value and lists orders', () => {
    expect(sharedValue([{ rentalOrder: 'A' }, { rentalOrder: 'A' }], 'rentalOrder')).toBe('A');
    expect(sharedValue([{ rentalOrder: 'A' }, {}], 'rentalOrder')).toBeUndefined();
    expect(rentalOrdersOf([{ rentalOrder: 'PO-10' }, { rentalOrder: 'PO-2' }, { rentalOrder: 'PO-2' }, {}])).toEqual(['PO-2', 'PO-10']);
  });
});

describe('groupByOrder', () => {
  const d = (name, order, start) => ({ computerName: name, rentalOrder: order, rentalStart: start });
  it('puts the oldest contract start first and unassigned last, keeping the sort inside', () => {
    const { rows, groups } = groupByOrder([
      d('A', 'PO-2', 200), d('B', null), d('C', 'PO-1', 300), d('D', 'PO-2', 100), d('E', 'PO-3'), d('F', 'PO-1', 50),
    ]);
    expect(groups.map((g) => g.order)).toEqual(['PO-1', 'PO-2', 'PO-3', '']);
    expect(rows.map((r) => r.computerName)).toEqual(['C', 'F', 'A', 'D', 'E', 'B']);
    expect(groups[1]).toMatchObject({ start: 100, count: 2, firstIndex: 2 });
  });
  it('groups machines with only a Period date by that date, placed by it', () => {
    const p = dayFromInput('2026-01-05');
    const { groups } = groupByOrder([
      { rentalOrder: 'PO-1', rentalStart: dayFromInput('2026-03-01') },
      { rentalPeriod: p }, { rentalPeriod: p }, {},
    ]);
    expect(groups.map((g) => [g.order, g.period, g.count])).toEqual([['', p, 2], ['PO-1', null, 1], ['', null, 1]]);
    expect(groups.at(-1).key).toBe('');
  });
  it('names an order by the first company any of its machines carries', () => {
    const { groups } = groupByOrder([{ rentalOrder: 'A' }, { rentalOrder: 'A', rentalCompany: ' Acme ' }]);
    expect(groups[0].company).toBe('Acme');
  });
});

describe('brandCounts', () => {
  it('counts each brand, Dell then HP then the rest by count, unknown last, and leaves out a brand with none', () => {
    const dell = { manufacturer: 'Dell Inc.' };
    const hp = { manufacturer: 'HP' };
    const lenovo = { manufacturer: 'LENOVO' };
    expect(brandCounts([{}, { manufacturer: 'Acer' }, lenovo, hp, dell, hp, lenovo])).toEqual([
      { brand: 'DELL', count: 1 }, { brand: 'HP', count: 2 }, { brand: 'LENOVO', count: 2 },
      { brand: 'ACER', count: 1 }, { brand: 'OTHERS', count: 1 },
    ]);
    expect(brandCounts([hp])).toEqual([{ brand: 'HP', count: 1 }]);
    expect(brandCounts([])).toEqual([]);
  });
});
