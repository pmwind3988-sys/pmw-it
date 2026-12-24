import { readFileSync } from 'node:fs';
import { afterEach, describe, expect, it, vi } from 'vitest';
import ExcelJS from 'exceljs';
import {
  checkVisit, checkOldRecord, parseMalaysianTime, toTimeInput, filterLog, linkCodeOf,
} from './logRules.js';
import { fetchLog } from './logApi.js';
import { readLogFile, writeLogFile, logTable, SHEET_NAME } from './logFile.js';
import { deviceCsv } from '../devices/export/deviceExport.js';

const record = (over = {}) => ({
  ref: 'AAAAAAAAAA', timeIn: '2026-12-24T02:42:00.000Z', timeText: '', name: 'Ali', purpose: 'UPS',
  recordedBy: 'Visitor (form)', recordedOn: '2026-12-24T02:42:05.000Z', ...over,
});

describe('log rules', () => {
  it('needs a name and a purpose, and strips what Excel refuses', () => {
    expect(checkVisit({ name: ' ', purpose: '' }).errors).toEqual({ name: expect.any(String), purpose: expect.any(String) });
    expect(checkVisit({ name: ' Ali\u0007  Hassan ', purpose: 'a\r\n\r\nb' })).toMatchObject({ name: 'Ali Hassan', purpose: 'a\nb', errors: {} });
    expect(checkVisit({ name: 'x'.repeat(101), purpose: 'p' }).errors.name).toBeTruthy();
  });

  it('reads a typed time on the Malaysian clock and refuses impossible ones', () => {
    expect(new Date(parseMalaysianTime('2026-12-24T10:42')).toISOString()).toBe('2026-12-24T02:42:00.000Z');
    expect(toTimeInput(parseMalaysianTime('2026-01-01T00:05'))).toBe('2026-01-01T00:05');
    expect(parseMalaysianTime('2026-02-31T10:00')).toBeNaN();
    const now = Date.parse('2026-12-24T02:42:00Z');
    expect(checkOldRecord({ name: 'a', purpose: 'b', timeIn: '2026-12-25T10:00' }, now).errors.timeIn).toMatch(/future/);
    expect(checkOldRecord({ name: 'a', purpose: 'b', timeIn: '2019-03-02T10:00' }, now).errors).toEqual({});
  });

  it('filters by words and by Malaysian day, newest first', () => {
    const late = record({ name: 'Night', timeIn: '2026-12-23T16:30:00.000Z' }); // 00:30 on the 24th
    const old = record({ name: 'Old', timeIn: '2025-01-01T02:00:00.000Z' });
    const odd = record({ name: 'Odd', timeIn: null, timeText: 'last week' });
    const all = [old, odd, record(), late];
    expect(filterLog(all).map((r) => r.name)).toEqual(['Ali', 'Night', 'Old', 'Odd']);
    expect(filterLog(all, { from: '2026-12-24', to: '2026-12-24' }).map((r) => r.name)).toEqual(['Ali', 'Night']);
    expect(filterLog(all, { q: 'ups ali' }).map((r) => r.name)).toEqual(['Ali']);
  });

  it('reads only a well-formed link setting', () => {
    expect(linkCodeOf('{"code":"abcDEF1234"}')).toBe('abcDEF1234');
    expect(linkCodeOf('{"code":"a\'b"}')).toBeNull();
    expect(linkCodeOf(null)).toBeNull();
  });
});

describe('the Excel file', () => {
  it('round-trips records, sorted, as one real table with fitted columns and rows', async () => {
    const long = record({ ref: 'BBBBBBBBBB', timeIn: '2025-01-01T02:00:00.000Z', purpose: 'word '.repeat(60).trim() });
    const bytes = await writeLogFile([record(), long]);
    const back = await readLogFile(bytes);
    expect(back.records).toEqual([long, record()].map((r) => ({ ...r, extra: {} })));

    const sheet = back.workbook.getWorksheet(SHEET_NAME);
    expect(Object.keys(sheet.tables)).toHaveLength(1);
    expect(sheet.getCell('A4').value.toISOString()).toBe('2025-01-01T10:00:00.000Z');
    expect(sheet.getRow(4).height).toBeGreaterThan(sheet.getRow(5).height);
    expect(sheet.getColumn(3).width).toBeGreaterThan(sheet.getColumn(2).width);
  });

  it('keeps what people did to the file: hand-typed rows, a new column, another sheet', async () => {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(await writeLogFile([record()]));
    const sheet = wb.getWorksheet(SHEET_NAME);
    sheet.getCell('G3').value = 'Escort';
    sheet.getCell('G4').value = 'Mei';
    sheet.getRow(5).values = ['25/12/2026 09:15', 'Typed', 'By hand'];
    sheet.getRow(6).values = ['sometime', 'Vague', 'No date'];
    wb.addWorksheet('Notes').getCell('A1').value = 'keep me';

    const from = await readLogFile(await wb.xlsx.writeBuffer());
    expect(from.records[1].timeIn).toBe('2026-12-25T01:15:00.000Z');
    const again = await readLogFile(await writeLogFile(from.records, { from }));
    expect(again.records.map((r) => r.name)).toEqual(['Ali', 'Typed', 'Vague']);
    expect(again.records[0].extra).toEqual({ Escort: 'Mei' });
    expect(again.records[2].timeText).toBe('sometime');
    expect(again.workbook.worksheets.map((s) => s.name)).toEqual([SHEET_NAME, 'Notes']);
    expect(again.workbook.getWorksheet('Notes').getCell('A1').value).toBe('keep me');
  });

  it('starts from an empty log, and refuses a sheet it does not recognise', async () => {
    expect((await readLogFile(await writeLogFile([]))).records).toEqual([]);
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('Budget').getCell('A1').value = 'Item';
    await expect(readLogFile(await wb.xlsx.writeBuffer())).rejects.toThrow(/headings/);
  });

  it('exports CSV without the internal reference, and quotes a formula', () => {
    const csv = deviceCsv(logTable([record({ name: '=cmd()' })]));
    expect(csv).toContain('24/12/2026 10:42');
    expect(csv).toContain("'=cmd()");
    expect(csv).not.toContain('AAAAAAAAAA');
  });
});

describe('the token the page sends', () => {
  afterEach(() => vi.unstubAllGlobals());

  it('goes out as the bearer string', async () => {
    const fetchMock = vi.fn(async () => new Response('{"records":[]}', { status: 200 }));
    vi.stubGlobal('fetch', fetchMock);
    await fetchLog('abc.def.ghi');
    expect(fetchMock.mock.calls[0][1].headers.Authorization).toBe('Bearer abc.def.ghi');
  });

  it('is refused before sending when it is the whole sign-in answer', async () => {
    const fetchMock = vi.fn();
    vi.stubGlobal('fetch', fetchMock);
    await expect(fetchLog({ accessToken: 'abc' })).rejects.toThrow(/access token itself/);
    expect(fetchMock).not.toHaveBeenCalled();
  });

  it('is unwrapped once by the page, which never passes the raw answer on', () => {
    const page = readFileSync('src/pages/ServerLogPage.jsx', 'utf8');
    expect(page.match(/useSharePointToken\(\)/g)).toHaveLength(1);
    expect(page).toContain('(await acquire()).accessToken');
  });
});

describe('the order of the list', () => {
  const at = (name, timeIn) => record({ name, timeIn, timeText: timeIn ? '' : 'last week' });

  it('is newest to oldest by time in, whatever order the records come in', () => {
    const mixed = [
      at('2025', '2025-11-03T01:20:00.000Z'), at('unreadable', null), at('today', '2026-12-24T02:42:00.000Z'),
      at('2024', '2024-05-06T06:30:00.000Z'), at('this morning', '2026-12-24T01:00:00.000Z'),
    ];
    const order = ['today', 'this morning', '2025', '2024', 'unreadable'];
    expect(filterLog(mixed).map((one) => one.name)).toEqual(order);
    expect(filterLog(mixed, { oldest: true }).map((one) => one.name)).toEqual(['2024', '2025', 'this morning', 'today', 'unreadable']);
    expect(filterLog(mixed.reverse()).map((one) => one.name)).toEqual(order);
  });
});
