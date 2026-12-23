import { describe, it, expect } from 'vitest';
import { appDay, byNewest, dayText, fromChecklist, fromPowerApp, itemTexts, parseItems } from './recordModel.js';
import { appRow } from './testRows.js';

describe('fromPowerApp', () => {
  it('reads the ticked boxes of an IN', () => {
    const record = fromPowerApp(appRow({ laptop: true, mouse: false, phonesimcard: true, itemrequest1: 'ignored' }));
    expect(record).toMatchObject({ type: 'IN', entity: 'PMW', day: '2026-12-07', signed: false });
    expect(itemTexts(record)).toEqual(['Laptop', 'Phone & Simcard']);
  });

  it('reads a request from its lines, a blank quantity being 1', () => {
    const record = fromPowerApp(appRow({
      type: 'INDIVIDUAL REQUEST', laptop: true, itemrequest1: 'Monitor', itemrequest2: ' Mouse ', quantity2: 2, itemrequest3: '', quantity3: 4,
    }));
    expect(record.type).toBe('Request');
    expect(itemTexts(record)).toEqual(['Monitor × 1', 'Mouse × 2']);
  });

  it('says so when a request names no item', () => {
    expect(itemTexts(fromPowerApp(appRow({ type: 'INDIVIDUAL REQUEST' })))).toEqual(['Not stated']);
  });

  it('counts "-" and NIL as nothing, and keeps a serial that has spaces', () => {
    const record = fromPowerApp(appRow({ employeeno: '-', position: 'NIL', serialnumbers: 'AB 12-3\r\n\r\n N/A \nCD4', remarks: '-' }));
    expect(record).toMatchObject({ employeeNo: '', position: '', serials: ['AB 12-3', 'CD4'], remarks: '' });
  });

  it('keeps the stored day, however late the stored time', () => {
    expect(appDay('2026-12-07T17:30:00Z')).toBe('2026-12-07');
    expect(appDay(null)).toBe('');
    expect(dayText('')).toBe('No date');
    expect(dayText('2026-12-07')).toBe('07 Dec 2026');
  });

  it('takes IT\'s signature only when it is a picture', () => {
    expect(fromPowerApp(appRow({ itsignature: 'data:image/png;base64,AA==' })).itSignature).not.toBe('');
    expect(fromPowerApp(appRow({ itsignature: 'signed' })).itSignature).toBe('');
  });
});

describe('fromChecklist', () => {
  const row = {
    Id: 4, FormMode: 'Individual Request', EmployeeName: 'Sample', FormDate: '2026-12-15T16:30:00Z',
    SubmissionDate: '2026-12-16T01:00:00Z', RequestedItems: 'Dell x 2 dock x 1', SignatureUrl: '/s.png',
  };

  it('uses the Malaysian day the form gives', () => {
    expect(fromChecklist(row)).toMatchObject({ key: 'portal:4', type: 'Request', source: 'Portal', day: '2026-12-16', signed: true });
  });

  it('reads the quantity off the end of the line only', () => {
    expect(fromChecklist(row).items).toEqual([{ name: 'Dell x 2 dock', quantity: 1 }]);
  });

  it('survives a row with nothing in it', () => {
    expect(fromChecklist({ Id: 1 })).toMatchObject({ name: 'No name', day: '', items: [], signed: false });
  });
});

it('reads items kept as JSON by the oldest checklists', () => {
  expect(parseItems('["Laptop","Mouse"]').map((i) => i.name)).toEqual(['Laptop', 'Mouse']);
  expect(parseItems('[broken').map((i) => i.name)).toEqual(['[broken']);
});

it('sorts newest first and undated last', () => {
  const rows = [{ day: '', name: 'a' }, { day: '2026-01-02', name: 'b' }, { day: '2026-11-02', name: 'c' }];
  expect(rows.sort(byNewest).map((r) => r.name)).toEqual(['c', 'b', 'a']);
});
