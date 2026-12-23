import { it, expect } from 'vitest';
import ExcelJS from 'exceljs';
import { deviceCsv } from '../../devices/export/deviceExport.js';
import { deviceWorkbook } from '../../devices/export/deviceWorkbook.js';
import { buildRecordExport } from './recordExport.js';

const RECORD = {
  type: 'IN', day: '2026-12-07', name: 'Sample Person', employeeNo: 'P1', position: '', entity: 'PMW', department: '',
  items: [{ name: 'Laptop', quantity: null }, { name: 'Monitor', quantity: 2 }], serials: ['S1', 'S2', 'S3'],
  remarks: '=1+1', signed: true, source: 'Power App', gone: false, edited: '',
};
const exported = buildRecordExport([RECORD, { ...RECORD, day: '', items: [], serials: [] }], { title: 'T', note: 'IN', now: 0 });

it('makes a real table with real dates, one entry a line and rows tall enough', async () => {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(await (await deviceWorkbook(exported)).arrayBuffer());
  const ws = wb.getWorksheet('In Out records');
  expect(ws.getCell('A3').value).toBe('Type');
  expect(ws.getCell('B4').value).toEqual(new Date(Date.UTC(2026, 11, 7)));
  expect(ws.getCell('B5').value).toBeNull();
  expect(ws.getCell('H4').value).toBe('Laptop\nMonitor × 2');
  expect(ws.getCell('H5').value).toBe('Not stated');
  expect(ws.getRow(4).height).toBe(45);
  expect(ws.views[0]).toMatchObject({ state: 'frozen', xSplit: 3, ySplit: 3 });
  expect(ws.getTables()).toHaveLength(1);
});

it('says the same in CSV, with nothing left to run as a formula', () => {
  const line = deviceCsv(exported).split('\r\n')[1];
  expect(line).toBe("IN,07/12/2026,Sample Person,P1,,PMW,,Laptop; Monitor × 2,S1; S2; S3,'=1+1,Yes,Power App,");
  expect(exported.headline).toMatch(/^2 records · IN · made /);
});
