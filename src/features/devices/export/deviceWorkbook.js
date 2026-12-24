import { XLSX_TYPE } from './groupWorkbook.js';

/**
 * The List's export as an Excel workbook: one real Excel TABLE (filter arrows,
 * banded rows), each column as wide as its content, long text wrapped with the
 * row grown to fit, and the header and computer name frozen like the List's.
 * The spreadsheet library is loaded only when somebody exports.
 *
 * Another list can use it too: `exported.sheet` names the sheet and
 * `exported.frozenColumns` how many columns stay put.
 */

const FORMATS = { date: 'dd/mm/yyyy', datetime: 'dd/mm/yyyy hh:mm' };
const DATE_WIDTH = { date: 12, datetime: 18 };
const MIN_WIDTH = 8;
const MAX_WIDTH = 48;
const LINE_HEIGHT = 15;
// Excel's own limits: a taller row or a longer cell makes the file need "repair".
const MAX_ROW_HEIGHT = 409;
const MAX_CELL = 32767;
const HEADER_ROW = 3;
/** More columns than this cannot be read squeezed onto one page's width. */
const ONE_PAGE_COLUMNS = 14;

const excelValue = (value) => {
  if (Array.isArray(value)) return value.join('\n').slice(0, MAX_CELL);
  return typeof value === 'string' ? value.slice(0, MAX_CELL) : value;
};

/** Wide enough for the longest line, and for the header beside its filter arrow. */
export function widthOf(column, values) {
  let longest = column.header.length + 2;
  for (const value of values) {
    if (value === null) continue;
    if (value instanceof Date) longest = Math.max(longest, DATE_WIDTH[column.type] - 2);
    else for (const line of String(value).split('\n')) longest = Math.max(longest, line.length);
  }
  return Math.min(Math.max(longest + 2, MIN_WIDTH), MAX_WIDTH);
}

/** Tall enough for the cell with most lines: Excel does not grow a row by itself on opening. */
export function heightOf(values, columns, widths) {
  let lines = 1;
  values.forEach((value, i) => {
    if (typeof value !== 'string' || columns[i].oneLine) return;
    const room = Math.max(widths[i] - 2, 1);
    const needed = value.split('\n').reduce((sum, line) => sum + Math.max(Math.ceil(line.length / room), 1), 0);
    lines = Math.max(lines, needed);
  });
  return Math.min(lines * LINE_HEIGHT, MAX_ROW_HEIGHT);
}

/** Adds one list to a workbook as a sheet of its own. The server log's file is written with it too. */
export function addListSheet(wb, exported) {
  const { columns, sheet = 'Devices', frozenColumns = 1 } = exported;
  const firstFree = `${String.fromCharCode(65 + frozenColumns)}${HEADER_ROW + 1}`;
  const rows = exported.rows.map((row) => row.map(excelValue));

  const ws = wb.addWorksheet(sheet, {
    views: [{ state: 'frozen', xSplit: frozenColumns, ySplit: HEADER_ROW, topLeftCell: firstFree, activeCell: firstFree }],
    pageSetup: {
      orientation: 'landscape', paperSize: 9,
      ...(columns.length <= ONE_PAGE_COLUMNS ? { fitToPage: true, fitToWidth: 1, fitToHeight: 0 } : {}),
      margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.2, footer: 0.2 },
      printTitlesRow: `${HEADER_ROW}:${HEADER_ROW}`,
      printTitlesColumn: `A:${String.fromCharCode(64 + frozenColumns)}`,
    },
    headerFooter: { oddFooter: `&L${sheet === 'Devices' ? 'Device list' : sheet}&RPage &P of &N` },
  });

  ws.getCell('A1').value = exported.title;
  ws.getCell('A1').font = { bold: true, size: 14 };
  ws.getCell('A2').value = exported.headline;
  ws.getCell('A2').font = { size: 10, color: { argb: 'FF566479' } };

  const widths = columns.map((column, i) => widthOf(column, rows.map((row) => row[i])));
  widths.forEach((width, i) => { ws.getColumn(i + 1).width = width; });

  ws.addTable({
    name: `${sheet.replace(/\W/g, '')}Table`,
    ref: `A${HEADER_ROW}`,
    headerRow: true,
    totalsRow: false,
    style: { theme: 'TableStyleMedium2', showRowStripes: true },
    columns: columns.map((column) => ({ name: column.header, filterButton: true })),
    rows: rows.length ? rows : [columns.map(() => null)],
  });

  rows.forEach((values, r) => {
    const row = ws.getRow(HEADER_ROW + 1 + r);
    columns.forEach((column, i) => {
      const cell = row.getCell(i + 1);
      if (FORMATS[column.type]) cell.numFmt = FORMATS[column.type];
      cell.alignment = { vertical: 'top', wrapText: !column.oneLine };
    });
    row.height = heightOf(values, columns, widths);
  });
  ws.getRow(HEADER_ROW).alignment = { vertical: 'middle' };
  return ws;
}

export async function deviceWorkbook(exported) {
  const { default: ExcelJS } = await import('exceljs');
  const wb = new ExcelJS.Workbook();
  wb.creator = 'PMW IT Service Portal';
  wb.created = exported.madeOn;
  addListSheet(wb, exported);

  return new Blob([await wb.xlsx.writeBuffer()], { type: XLSX_TYPE });
}
