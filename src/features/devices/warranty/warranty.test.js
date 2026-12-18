import { describe, it, expect } from 'vitest';
import {
  vendorOf, checkUrlOf, mainOf, othersOf, statusOf, daysLeft, joinWarranties, WARRANTY_STATUS,
} from './warranty.js';

const DAY = 86_400_000;
const NOW = Date.UTC(2026, 11, 18, 4);

describe('vendorOf', () => {
  it('reads the maker from manufacturer or model', () => {
    expect(vendorOf({ manufacturer: 'Dell Inc.' })).toBe('dell');
    expect(vendorOf({ manufacturer: 'HP', computerModel: 'HP ProBook 440 G8' })).toBe('hp');
    expect(vendorOf({ manufacturer: 'Hewlett-Packard' })).toBe('hp');
    expect(vendorOf({ computerModel: 'LENOVO 20XW' })).toBe('lenovo');
    expect(vendorOf({ manufacturer: 'ASUSTeK' })).toBe(null);
  });
  it('does not take "hp" out of the middle of a word', () => {
    expect(vendorOf({ computerModel: 'Thpx 500' })).toBe(null);
  });
});

describe('checkUrlOf', () => {
  it('builds the Dell and HP pages with the serial', () => {
    expect(checkUrlOf({ manufacturer: 'Dell Inc.', serialNumber: 'ABC1234' }))
      .toBe('https://www.dell.com/support/home/en-my/product-support/servicetag/ABC1234/overview');
    expect(checkUrlOf({ manufacturer: 'HP', serialNumber: '5CG123' }))
      .toContain('support.hp.com/my-en/check-warranty?serialnumber=5CG123');
  });
  it('gives nothing for a filler serial or an unknown maker', () => {
    expect(checkUrlOf({ manufacturer: 'Dell Inc.', serialNumber: 'To be filled by O.E.M.' })).toBe(null);
    expect(checkUrlOf({ manufacturer: 'Acer', serialNumber: 'X1' })).toBe(null);
  });
});

describe('main warranty', () => {
  const base = { name: 'Basic', endsOn: NOW + 10 * DAY };
  const ext = { name: 'ProSupport', endsOn: NOW + 400 * DAY };

  it('is the one marked main, else the one lasting longest', () => {
    expect(mainOf([base, ext]).name).toBe('ProSupport');
    expect(mainOf([{ ...base, main: true }, ext]).name).toBe('Basic');
  });
  it('lists the rest as others', () => {
    expect(othersOf([base, ext]).map((e) => e.name)).toEqual(['Basic']);
  });
  it('ignores rows with no end date', () => {
    expect(mainOf([{ name: 'blank', endsOn: null }])).toBe(null);
  });
});

describe('statusOf', () => {
  it('reads expired, soon, ok and not checked from the main one', () => {
    expect(statusOf([], NOW)).toBe(WARRANTY_STATUS.unchecked);
    expect(statusOf([{ endsOn: NOW - DAY }], NOW)).toBe(WARRANTY_STATUS.expired);
    expect(statusOf([{ endsOn: NOW + 30 * DAY }], NOW)).toBe(WARRANTY_STATUS.soon);
    expect(statusOf([{ endsOn: NOW + 200 * DAY }], NOW)).toBe(WARRANTY_STATUS.ok);
  });
  it('an expired base warranty under a live extension is in warranty', () => {
    expect(statusOf([{ endsOn: NOW - DAY }, { endsOn: NOW + 200 * DAY }], NOW)).toBe(WARRANTY_STATUS.ok);
  });
  it('counts days left', () => {
    expect(daysLeft([{ endsOn: NOW + 5 * DAY }], NOW)).toBe(5);
    expect(daysLeft([], NOW)).toBe(null);
  });
});

describe('joinWarranties', () => {
  it('hangs the record and its reading on the right machine', () => {
    const [a, b] = joinWarranties(
      [{ id: 1 }, { id: 2 }],
      [{ deviceId: 2, entries: [{ name: 'Basic', endsOn: NOW - DAY }] }],
      NOW,
    );
    expect(a.warrantyStatus).toBe(WARRANTY_STATUS.unchecked);
    expect(a.warrantyEnds).toBe(null);
    expect(b.warrantyStatus).toBe(WARRANTY_STATUS.expired);
    expect(b.warrantyEnds).toBe(NOW - DAY);
  });
});
