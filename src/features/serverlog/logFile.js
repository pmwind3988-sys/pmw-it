import { addListSheet } from '../devices/export/deviceWorkbook.js';
import { MYT_OFFSET_MIN, formatMYT, toEpochMs } from '../../utils/malaysiaTime.js';
import { byTimeIn } from './logRules.js';

/**
 * The Excel file the server log is kept in: read into records, and written
 * back out as one real Excel table. The exports use the same sheet, so the
 * file on SharePoint and a download look alike.
 *
 * People may open the file and edit it. A column they added, and any other
 * sheet, is carried across a save; a sheet this cannot recognise is refused,
 * never overwritten.
 */

export const SHEET_NAME = 'Server log';
export const LOG_TITLE = 'Server log access';

const OFFSET_MS = MYT_OFFSET_MIN * 60000;
const TIME = 'Date time in';
const NAME = 'Name';
const PURPOSE = 'Purpose of visit';
const BY = 'Recorded by';
const ON = 'Recorded on';
const REF = 'Ref';
const OURS = [TIME, NAME, PURPOSE, BY, ON, REF];
const HEADER_SEARCH_ROWS = 10;

/** Excel holds a wall clock with no zone: move an instant onto Malaysia's, and back. */
const toWall = (iso) => new Date(Date.parse(iso) + OFFSET_MS);
const fromWall = (date) => new Date(Math.round(date.getTime() / 1000) * 1000 - OFFSET_MS).toISOString();

const cellDate = (cell) => {
  const value = cell.value?.result ?? cell.value;
  if (value instanceof Date) return fromWall(value);
  const typed = toEpochMs(String(cell.text ?? '').trim());
  return Number.isNaN(typed) ? null : fromWall(new Date(typed));
};

const cellText = (cell) => String(cell.text ?? '').trim();

function findHeader(sheet) {
  for (let r = 1; r <= Math.min(sheet.rowCount, HEADER_SEARCH_ROWS); r += 1) {
    const at = new Map();
    sheet.getRow(r).eachCell((cell, col) => {
      const text = cellText(cell);
      if (text && !at.has(text)) at.set(text, col);
    });
    if ([TIME, NAME, PURPOSE].every((header) => at.has(header))) return { row: r, at };
  }
  return null;
}

/** `{ records, extraHeaders, workbook }` out of the file's bytes. */
export async function readLogFile(bytes) {
  const { default: ExcelJS } = await import('exceljs');
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes);

  const sheet = workbook.getWorksheet(SHEET_NAME) ?? workbook.worksheets[0];
  const header = sheet && findHeader(sheet);
  if (!header) {
    throw new Error(`The server log's Excel file has no "${TIME}", "${NAME}" and "${PURPOSE}" headings`);
  }

  const { at } = header;
  const extraHeaders = [...at.keys()].filter((name) => !OURS.includes(name));
  const records = [];
  for (let r = header.row + 1; r <= sheet.rowCount; r += 1) {
    const row = sheet.getRow(r);
    const text = (name) => (at.has(name) ? cellText(row.getCell(at.get(name))) : '');
    if ([...at.keys()].every((name) => !text(name))) continue;
    const timeIn = cellDate(row.getCell(at.get(TIME)));
    records.push({
      ref: text(REF),
      timeIn,
      timeText: timeIn ? '' : text(TIME),
      name: text(NAME),
      purpose: text(PURPOSE),
      recordedBy: text(BY),
      recordedOn: at.has(ON) ? cellDate(row.getCell(at.get(ON))) : null,
      extra: Object.fromEntries(extraHeaders.map((name) => {
        const { value } = row.getCell(at.get(name));
        return [name, value instanceof Date || typeof value === 'number' ? value : text(name)];
      })),
    });
  }
  return { records, extraHeaders, workbook, sheetName: sheet.name };
}

/** The rows and columns, in the shape the workbook and the CSV are made from. */
export function logTable(records, {
  extraHeaders = [], withRef = false, madeOn = new Date(), title = LOG_TITLE,
} = {}) {
  return {
    title,
    sheet: SHEET_NAME,
    frozenColumns: 1,
    madeOn,
    headline: `${records.length} ${records.length === 1 ? 'record' : 'records'} · ${withRef ? 'updated' : 'made'} ${formatMYT(madeOn.getTime(), 'datetime12')}`,
    columns: [
      { header: TIME, type: 'datetime' },
      { header: NAME },
      { header: PURPOSE },
      { header: BY },
      { header: ON, type: 'datetime' },
      ...extraHeaders.map((header) => ({ header })),
      ...(withRef ? [{ header: REF }] : []),
    ],
    rows: records.map((record) => [
      record.timeIn ? toWall(record.timeIn) : record.timeText || null,
      record.name || null,
      record.purpose || null,
      record.recordedBy || null,
      record.recordedOn ? toWall(record.recordedOn) : null,
      ...extraHeaders.map((name) => {
        const value = record.extra?.[name];
        return value === undefined || value === '' ? null : value;
      }),
      ...(withRef ? [record.ref || null] : []),
    ]),
  };
}

/** The file's bytes, oldest visit first. `from` is what `readLogFile` answered, or nothing for a new file. */
export async function writeLogFile(records, { from = null, madeOn = new Date() } = {}) {
  const { default: ExcelJS } = await import('exceljs');
  const workbook = from?.workbook ?? new ExcelJS.Workbook();
  if (from) workbook.removeWorksheet(from.sheetName);
  else workbook.creator = 'PMW IT Service Portal';

  const sheet = addListSheet(workbook, logTable([...records].sort(byTimeIn), {
    extraHeaders: from?.extraHeaders, withRef: true, madeOn,
  }));
  // First tab again, ahead of any sheet somebody added.
  sheet.orderNo = -1;
  return new Uint8Array(await workbook.xlsx.writeBuffer());
}
