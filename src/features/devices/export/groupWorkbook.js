import { formatMYT } from '../../../utils/malaysiaTime.js';

/**
 * The Groups view's export as a real Excel workbook: one sheet per table, each
 * a proper Excel TABLE (filter arrows, banded rows, a totals row), columns as
 * wide as their content, long text wrapped with the row grown to fit, the
 * header frozen, and pages set landscape and one page wide.
 *
 * The spreadsheet library is loaded only when somebody exports, so it costs
 * the rest of the portal nothing.
 */

export const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

const INT = '#,##0';
const PCT = '0.0%';
const WHEN = 'dd/mm/yyyy hh:mm';

/** `key`, header, Excel number format, total function, and whether long text wraps. */
const SHEETS = [
  {
    name: 'Summary', rows: 'summary', title: 'Groups, largest first',
    columns: [
      { key: 'group', header: 'Group', label: 'Total' },
      { key: 'pieces', header: 'Pieces', wrap: true },
      { key: 'laptops', header: 'Laptops', fmt: INT, sum: true },
      { key: 'pcs', header: 'PCs', fmt: INT, sum: true },
      { key: 'notKnown', header: 'Not known', fmt: INT, sum: true },
      { key: 'machines', header: 'Machines', fmt: INT, sum: true },
      { key: 'estimated', header: 'Estimated', fmt: INT, sum: true },
      { key: 'total', header: 'Total', fmt: INT, sum: true },
      { key: 'share', header: 'Share', fmt: PCT, sum: true },
    ],
  },
  {
    name: 'Pieces', rows: 'pieces', title: 'Each group\'s pieces, under their group',
    columns: [
      { key: 'group', header: 'Group', label: 'Total' },
      { key: 'piece', header: 'Piece', wrap: true },
      { key: 'kind', header: 'Kind' },
      { key: 'region', header: 'Region' },
      { key: 'site', header: 'Site' },
      { key: 'department', header: 'Department', wrap: true },
      { key: 'laptops', header: 'Laptops', fmt: INT, sum: true },
      { key: 'pcs', header: 'PCs', fmt: INT, sum: true },
      { key: 'notKnown', header: 'Not known', fmt: INT, sum: true },
      { key: 'machines', header: 'Machines', fmt: INT, sum: true },
      { key: 'estimated', header: 'Estimated', fmt: INT, sum: true },
      { key: 'estimateLabels', header: 'Estimate labels', wrap: true },
      { key: 'total', header: 'Total', fmt: INT, sum: true },
      { key: 'share', header: 'Share', fmt: PCT, sum: true },
    ],
  },
  {
    name: 'Machines', rows: 'machines', title: 'Every machine, by group, piece, department and computer',
    columns: [
      { key: 'group', header: 'Group', label: 'Machines' },
      { key: 'piece', header: 'Piece', wrap: true, count: true },
      { key: 'computer', header: 'Computer' },
      { key: 'owner', header: 'Owner', wrap: true },
      { key: 'region', header: 'Region' },
      { key: 'site', header: 'Site' },
      { key: 'department', header: 'Department', wrap: true },
      { key: 'type', header: 'Type' },
      { key: 'status', header: 'Status' },
      { key: 'serial', header: 'Serial' },
    ],
  },
  {
    name: 'Estimates', rows: 'estimates', title: '"+ Estimate" numbers, and the group each counts in',
    columns: [
      { key: 'group', header: 'Group', label: 'Total' },
      { key: 'piece', header: 'Piece', wrap: true },
      { key: 'label', header: 'Label' },
      { key: 'addedTo', header: 'Added to', wrap: true },
      { key: 'laptops', header: 'Laptops', fmt: INT, sum: true },
      { key: 'pcs', header: 'PCs', fmt: INT, sum: true },
      { key: 'total', header: 'Total', fmt: INT, sum: true },
      { key: 'note', header: 'Note', wrap: true },
      { key: 'setBy', header: 'Set by' },
      { key: 'setOn', header: 'Set on', fmt: WHEN },
    ],
  },
];

const MIN_WIDTH = 6;
const MAX_WIDTH = 48;
const LINE_HEIGHT = 15;

/** How wide a column must be to show its longest value: headers and cells, capped for wrapped text. */
export function columnWidth(column, rows) {
  const shown = (v) => {
    if (v instanceof Date) return 16;
    if (column.fmt === PCT) return 6;
    return String(v ?? '').length;
  };
  const longest = Math.max(column.header.length, String(column.label ?? '').length, ...rows.map((r) => shown(r[column.key])));
  return Math.min(Math.max(longest + 2, MIN_WIDTH), column.wrap ? MAX_WIDTH : MAX_WIDTH + 12);
}

/** How tall a row must be for its wrapped cells: Excel does not grow a row by itself on opening. */
export function rowHeight(row, columns, widths) {
  let lines = 1;
  columns.forEach((c, i) => {
    if (!c.wrap) return;
    const text = String(row[c.key] ?? '');
    lines = Math.max(lines, Math.ceil(text.length / Math.max(widths[i] - 2, 1)) || 1);
  });
  return lines * LINE_HEIGHT;
}

/** A sheet name Excel accepts as a table name too: letters, digits, underscores. */
const tableName = (name) => `${name.replace(/[^A-Za-z0-9_]/g, '')}Table`;

export async function groupWorkbook(exported) {
  const { default: ExcelJS } = await import('exceljs');
  const wb = new ExcelJS.Workbook();
  wb.creator = 'PMW IT Service Portal';
  wb.created = exported.madeOn;

  const made = formatMYT(exported.madeOn.getTime(), 'datetime12');
  const headline = `${exported.total} machines${exported.estimated ? ` + ${exported.estimated} estimated` : ''} · made ${made}`;

  for (const sheet of SHEETS) {
    const rows = exported[sheet.rows];
    const HEADER_ROW = 3;
    const ws = wb.addWorksheet(sheet.name, {
      views: [{ state: 'frozen', ySplit: HEADER_ROW, activeCell: `A${HEADER_ROW + 1}` }],
      pageSetup: {
        orientation: 'landscape', paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0,
        margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.2, footer: 0.2 },
      },
      headerFooter: { oddFooter: `&L${exported.title} · ${sheet.name}&RPage &P of &N` },
    });

    // A title above the table, so a printed or forwarded sheet says what it is.
    ws.getCell('A1').value = `${exported.title} — ${sheet.title}`;
    ws.getCell('A1').font = { bold: true, size: 14 };
    ws.getCell('A2').value = headline;
    ws.getCell('A2').font = { size: 10, color: { argb: 'FF566479' } };

    const widths = sheet.columns.map((c) => columnWidth(c, rows));
    sheet.columns.forEach((c, i) => { ws.getColumn(i + 1).width = widths[i]; });

    const totals = rows.length > 0;
    ws.addTable({
      name: tableName(sheet.name),
      ref: `A${HEADER_ROW}`,
      headerRow: true,
      totalsRow: totals,
      style: { theme: 'TableStyleMedium2', showRowStripes: true },
      columns: sheet.columns.map((c) => {
        let fn = 'none';
        if (c.sum) fn = 'sum';
        else if (c.count) fn = 'count';
        return {
          name: c.header,
          filterButton: true,
          // The column that names the row (Group) says "Total"; the rest add up, count, or stay blank.
          ...(c.label ? { totalsRowLabel: c.label } : { totalsRowFunction: fn }),
        };
      }),
      rows: rows.length ? rows.map((r) => sheet.columns.map((c) => r[c.key] ?? '')) : [sheet.columns.map(() => '')],
    });

    // Number formats, wrapping and row heights, row by row (the table writes plain values).
    const last = HEADER_ROW + Math.max(rows.length, 1) + (totals ? 1 : 0);
    for (let r = HEADER_ROW + 1; r <= last; r += 1) {
      const data = rows[r - HEADER_ROW - 1];
      sheet.columns.forEach((c, i) => {
        const cell = ws.getRow(r).getCell(i + 1);
        if (c.fmt) cell.numFmt = c.fmt;
        cell.alignment = { vertical: 'top', wrapText: Boolean(c.wrap) };
      });
      if (data) ws.getRow(r).height = rowHeight(data, sheet.columns, widths);
    }
    ws.getRow(HEADER_ROW).alignment = { vertical: 'middle', wrapText: true };
    ws.pageSetup.printTitlesRow = `${HEADER_ROW}:${HEADER_ROW}`;
  }

  const buffer = await wb.xlsx.writeBuffer();
  return new Blob([buffer], { type: XLSX_TYPE });
}
