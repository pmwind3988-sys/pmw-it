import { it, expect } from 'vitest';
import { fromPowerApp } from './recordModel.js';
import { RECORD_COLUMNS, fromListItem, toListItem } from './recordSchema.js';
import { appRow } from './testRows.js';

it('comes back out of SharePoint as it went in', () => {
  const record = fromPowerApp(appRow({
    type: 'INDIVIDUAL REQUEST', itemrequest1: 'Monitor', quantity1: 2, serialnumbers: 'S1\nS2', usersignatureid: 'x', position: 'Buyer',
  }));
  const back = fromListItem({ Id: 9, ...toListItem(record, { signatureUrl: '/s.png' }) });
  for (const key of ['sourceId', 'version', 'type', 'day', 'name', 'position', 'entity', 'items', 'serials', 'signed']) {
    expect(back[key]).toEqual(record[key]);
  }
  expect(back).toMatchObject({ id: 9, source: 'Power App', signatureUrl: '/s.png', gone: false });
});

it('writes only columns the list has', () => {
  const known = new Set(['Title', ...RECORD_COLUMNS.map((c) => c.StaticName)]);
  expect(Object.keys(toListItem(fromPowerApp(appRow()))).filter((key) => !known.has(key))).toEqual([]);
});

it('shortens a line SharePoint would refuse', () => {
  expect(toListItem(fromPowerApp(appRow({ position: 'x'.repeat(400) }))).Position).toHaveLength(255);
});
