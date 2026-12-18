import { describe, it, expect } from 'vitest';
import { toWarrantyItem, fromWarrantyItem, planWarrantySave } from './warrantyStore.js';

const device = { id: 7, computerName: 'PMW-LT-01', manufacturer: 'Dell Inc.', serialNumber: 'ABC1234' };
const END = Date.UTC(2027, 2, 1, 4);

describe('warranty rows', () => {
  it('round-trips entries and writes the main one readably', () => {
    const item = toWarrantyItem(device, {
      entries: [{ name: 'ProSupport', endsOn: END, main: true }, { name: '', endsOn: null }],
    }, { checkedBy: 'it@x', now: 0 });
    expect(item).toMatchObject({ DeviceId: 7, Vendor: 'dell', SerialNumber: 'ABC1234', MainName: 'ProSupport' });
    expect(item.MainEndsOn).toBe(new Date(END).toISOString());
    const back = fromWarrantyItem({ Id: 3, DeviceId: 7, Entries: item.Entries });
    expect(back.entries).toEqual([{ name: 'ProSupport', endsOn: END, main: true }]);
  });
  it('reads broken JSON as no entries', () => {
    expect(fromWarrantyItem({ Entries: '{oops' }).entries).toEqual([]);
  });
});

describe('planWarrantySave', () => {
  const full = { entries: [{ name: 'Basic', endsOn: END }] };
  it('inserts, updates, removes, or does nothing', () => {
    expect(planWarrantySave(full, null)).toEqual({ action: 'insert' });
    expect(planWarrantySave(full, { id: 4 })).toEqual({ action: 'update', id: 4 });
    expect(planWarrantySave({ entries: [] }, { id: 4 })).toEqual({ action: 'delete', id: 4 });
    expect(planWarrantySave({ entries: [] }, null)).toEqual({ action: 'none' });
  });
});
