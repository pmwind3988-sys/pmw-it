import { describe, it, expect } from 'vitest';
import ExcelJS from 'exceljs';
import { buildDeviceExport, deviceCsv } from './deviceExport.js';
import { deviceWorkbook, widthOf, heightOf } from './deviceWorkbook.js';
import { ALL_COLUMNS, columnsForKeys } from '../columnSets.js';

const NOW = Date.UTC(2026, 11, 22, 2);
const pick = (...keys) => columnsForKeys(['computerName', ...keys]);
const PC = {
  computerName: 'PC-1', owner: 'Aina, Rahman', installedRamGB: 16, osSupported: false, riskLevel: 'Critical',
  gpuList: ['Intel UHD', 'NVIDIA T500'], scannedOn: Date.UTC(2026, 11, 1, 20, 30),
  rentalStart: Date.UTC(2026, 0, 5, 4), warrantyDays: -5, anydeskId: '0123456789',
};
const row = (device, ...keys) => buildDeviceExport([device], pick(...keys), { now: NOW }).rows[0].slice(1);

async function readBack(exported) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(await (await deviceWorkbook(exported)).arrayBuffer());
  return wb.getWorksheet('Devices');
}

describe('buildDeviceExport', () => {
  it('keeps numbers as numbers, codes as text, and says Yes / No and the risk as the List does', () => {
    expect(row(PC, 'installedRamGB', 'anydeskId', 'osSupported', 'riskLevel', 'warrantyDays'))
      .toEqual([16, '0123456789', 'No', 'High', -5]);
  });

  it('puts the Malaysian clock into dates, and cuts a day to its midnight', () => {
    expect(row(PC, 'scannedOn', 'rentalStart'))
      .toEqual([new Date(Date.UTC(2026, 11, 2, 4, 30)), new Date(Date.UTC(2026, 0, 5))]);
  });

  it('leaves what is missing blank, never "—" or 1970', () => {
    expect(row({ computerName: 'X', gpuList: [] }, 'scannedOn', 'owner', 'gpuList', 'osSupported'))
      .toEqual([null, null, null, null]);
  });

  it('drops the trailing spaces a scan leaves behind', () => {
    expect(row({ computerName: 'X', cpuModel: 'Pentium E2160   ' }, 'cpuModel')).toEqual(['Pentium E2160']);
  });

  it('never repeats a header over the full column list, capitals ignored', () => {
    const headers = buildDeviceExport([PC], ALL_COLUMNS).columns.map((c) => c.header.toLowerCase());
    expect(new Set(headers).size).toBe(headers.length);
  });
});

describe('deviceCsv', () => {
  it('quotes commas, joins lists, and writes dates a person can read', () => {
    expect(deviceCsv(buildDeviceExport([PC], pick('owner', 'gpuList', 'rentalStart', 'warrantyDays'))))
      .toMatch(/\r\nPC-1,"Aina, Rahman",Intel UHD; NVIDIA T500,05\/01\/2026,-5\r\n$/);
  });

  it('starts with a byte-order mark and disarms formulas', () => {
    const csv = deviceCsv(buildDeviceExport([{ computerName: '=1+1' }], pick()));
    expect(csv.charCodeAt(0)).toBe(0xFEFF);
    expect(csv).toContain("'=1+1");
  });
});

describe('deviceWorkbook', () => {
  it('writes one real Excel table with its header frozen beside the computer name', async () => {
    const ws = await readBack(buildDeviceExport([PC], pick('owner', 'installedRamGB', 'gpuList', 'scannedOn')));
    expect(Object.keys(ws.tables)).toEqual(['DevicesTable']);
    expect(ws.views[0]).toMatchObject({ state: 'frozen', xSplit: 1, ySplit: 3 });
    expect(ws.getCell('C4').value).toBe(16);
    expect(ws.getCell('D4').value).toBe('Intel UHD\nNVIDIA T500');
    expect(ws.getCell('E4').numFmt).toBe('dd/mm/yyyy hh:mm');
    expect(ws.getRow(4).height).toBe(30);
  });

  it('writes every column, and cuts a cell Excel could not hold', async () => {
    const ws = await readBack(buildDeviceExport([{ ...PC, installedSoftwareRaw: 'x'.repeat(40000) }], ALL_COLUMNS));
    const at = ALL_COLUMNS.findIndex((c) => c.key === 'installedSoftwareRaw') + 1;
    expect(ws.getRow(3).cellCount).toBe(ALL_COLUMNS.length);
    expect(ws.getRow(4).getCell(at).value).toHaveLength(32767);
    expect(ws.getRow(4).height).toBeLessThan(100);
  });

  it('sizes by the longest line, not the whole text, and stays inside Excel\'s limits', () => {
    const note = { header: 'Note', type: 'plain' };
    expect(widthOf(note, ['a'.repeat(20), 'one\ntwo'])).toBe(22);
    expect(widthOf(note, ['a'.repeat(200)])).toBe(48);
    expect(heightOf(['one\ntwo\nthree'], [note], [20])).toBe(45);
    expect(heightOf(['x\n'.repeat(90)], [note], [20])).toBe(409);
  });
});
