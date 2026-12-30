import { describe, it, expect } from 'vitest';
import ExcelJS from 'exceljs';
import { buildDeviceExport } from './deviceExport.js';
import { deviceWorkbook } from './deviceWorkbook.js';
import { buildPrinterExport } from './printerExport.js';

describe('the Everything export with printers', () => {
  it('puts the printers on a sheet of their own, after the machines', async () => {
    const devices = buildDeviceExport([{ computerName: 'PC-1' }], [{ key: 'computerName', label: 'Computer name' }]);
    const printers = buildPrinterExport([
      { name: 'Ricoh MPC3504', serial: 'S1', colour: 'Colour', location: 'F3', department: '' },
      { name: 'Ricoh MP3554', serial: '', colour: 'B&W', location: 'F1', department: 'Admin' },
    ]);
    const blob = await deviceWorkbook({ ...devices, moreSheets: [printers] });
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(await blob.arrayBuffer());

    expect(wb.worksheets.map((ws) => ws.name)).toEqual(['Devices', 'Printers']);
    const ws = wb.getWorksheet('Printers');
    const cells = (n) => [1, 2, 3, 4, 5].map((c) => ws.getRow(n).getCell(c).value);
    expect(ws.getCell('A2').value).toBe('2 printers');
    expect(cells(3)).toEqual(['Name', 'Serial No', 'Colour or B&W', 'Location', 'Department']);
    expect(cells(4)).toEqual(['Ricoh MP3554', null, 'B&W', 'F1', 'Admin']);
    expect(cells(5)).toEqual(['Ricoh MPC3504', 'S1', 'Colour', 'F3', null]);
  });
});
