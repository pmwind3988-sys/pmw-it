import { describe, it, expect } from 'vitest';
import ExcelJS from 'exceljs';
import { groupWorkbook, columnWidth, rowHeight } from './groupWorkbook.js';
import { buildGroupExport } from './groupExport.js';

const pc = (computerName, location, department, over = {}) => ({
  id: computerName, computerName, location, department, deviceType: 'Laptop', status: null, owner: 'Somebody', ...over,
});
const DEVICES = [pc('KL-1', 'KL', 'PML'), pc('KL-2', 'KL', 'PML', { deviceType: 'Desktop' }), pc('F1-1', 'F1', 'Quality Control and Assurance')];
const GROUPS = [{ name: 'KL', members: [{ region: 'Perak', location: 'KL' }] }];

async function readBack() {
  const blob = await groupWorkbook(buildGroupExport(DEVICES, GROUPS, [], { now: Date.UTC(2026, 11, 1, 2) }));
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(await blob.arrayBuffer());
  return wb;
}

describe('groupWorkbook', () => {
  it('writes four sheets, each a real Excel table with a totals row', async () => {
    const wb = await readBack();
    expect(wb.worksheets.map((w) => w.name)).toEqual(['Summary', 'Pieces', 'Machines', 'Estimates']);
    const summary = wb.getWorksheet('Summary');
    expect(summary.getCell('A1').value).toMatch(/^Places by group/);
    expect(summary.getRow(3).getCell(1).value).toBe('Group');
    // KL then Everything else, then the totals row the table added.
    expect(summary.getRow(4).getCell(1).value).toBe('KL');
    expect(summary.getRow(5).getCell(1).value).toBe('Everything else');
    expect(summary.getRow(6).getCell(1).value).toBe('Total');
  });

  it('freezes the header and sizes each column to what it holds', async () => {
    const machines = (await readBack()).getWorksheet('Machines');
    expect(machines.views[0]).toMatchObject({ state: 'frozen', ySplit: 3 });
    const dept = machines.getColumn(7);
    expect(dept.width).toBeGreaterThanOrEqual('Quality Control and Assurance'.length);
  });
});

describe('columnWidth and rowHeight', () => {
  it('fits the longest value, within limits, and grows a row for wrapped text', () => {
    const col = { key: 'note', header: 'Note', wrap: true };
    expect(columnWidth(col, [{ note: 'short' }])).toBe(7);
    expect(columnWidth(col, [{ note: 'x'.repeat(200) }])).toBe(48);
    expect(rowHeight({ note: 'x'.repeat(100) }, [col], [22])).toBe(15 * 5);
  });
});
