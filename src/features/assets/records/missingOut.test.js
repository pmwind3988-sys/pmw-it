import { afterEach, beforeEach, describe, it, expect, vi } from 'vitest';
import { missingOut, outDayIssue, outRecord, samePerson } from './missingOut.js';
import { addOut, removeAddedOut } from './addedOut.js';
import { buildRecordExport } from './recordExport.js';
import { fromListItem } from './recordSchema.js';

vi.mock('../../sharepoint/provision.js', () => ({ provisionSchema: vi.fn(async () => 'digest') }));

const rec = (type, name, day, employeeNo = '', over = {}) => ({
  type, name, day, employeeNo, position: '', entity: 'PMW', items: [{ name: 'Laptop', quantity: null }], serials: [], ...over,
});
const names = (rows) => missingOut(rows).map((r) => `${r.name} ${r.day}`);

describe('missingOut', () => {
  it('lists an IN with no OUT, and not one that has it', () => {
    expect(names([rec('OUT', 'Bala', '2026-06-01'), rec('IN', 'Aina', '2026-02-01'), rec('IN', 'BALA ', '2026-01-01')]))
      .toEqual(['Aina 2026-02-01']);
  });
  it('asks again for somebody who left and came back', () => {
    expect(names([rec('IN', 'Aina', '2026-09-01'), rec('OUT', 'Aina', '2026-06-01'), rec('IN', 'Aina', '2026-01-01')]))
      .toEqual(['Aina 2026-09-01']);
  });
  it('does not count a request as having joined', () => expect(names([rec('Request', 'Aina', '2026-01-01')])).toEqual([]));
  it('tells namesakes apart by number, and never by "INTERN"', () => {
    expect(samePerson(rec('IN', 'Ali', '', 'PMW 101'), rec('OUT', 'Ali', '', 'pmw-102'))).toBe(false);
    expect(samePerson(rec('IN', 'Ali', '', 'PMW 101'), rec('OUT', 'Ali B', '', 'pmw-101'))).toBe(true);
    expect(samePerson(rec('IN', 'Ali', '', 'INTERN'), rec('IN', 'Siti', '', 'INTERN'))).toBe(false);
  });
});

it('takes only a day between the IN and today, in Malaysia', () => {
  const now = Date.UTC(2026, 11, 22, 17); // Already the 23rd in Malaysia.
  const person = rec('IN', 'Aina', '2026-02-01');
  expect(outDayIssue('2026-12-23', person, now)).toBe('');
  expect(outDayIssue('2026-02-01', person, now)).toBe('');
  expect(outDayIssue('2026-12-24', person, now)).toMatch(/not come/);
  expect(outDayIssue('2026-01-31', person, now)).toMatch(/before/);
  expect(outDayIssue('', person, now)).toMatch(/Choose/);
});

describe('saving one', () => {
  let list;
  const base = { siteUrl: 'https://sp.test/sites/it', token: 't' };
  const out = outRecord(rec('IN', 'Aina', '2026-02-01', 'P1'), { day: '2026-03-05', items: [{ name: 'Laptop', quantity: null }], serials: ['S1'], remarks: ' ok ' });

  beforeEach(() => {
    list = [{ Id: 1, SourceId: 'a', RecordType: 'IN', RecordDay: '2026-02-01', EmployeeName: 'Aina', EmployeeNo: 'P1' }];
    vi.stubGlobal('fetch', vi.fn(async (url, { method, body } = {}) => {
      const at = decodeURIComponent(url);
      if (at.includes('contextinfo')) return Response.json({ d: { GetContextWebInformation: { FormDigestValue: 'd' } } });
      if (at.includes('recycle()')) { list.splice(1, 1); return Response.json({}); }
      if (method !== 'POST') return Response.json({ value: at.includes('IT In Out Records') ? list : [] });
      list.push({ Id: 2, Created: '2026-12-23T04:00:00Z', ...JSON.parse(body) });
      return Response.json({}, { status: 201 });
    }));
  });
  afterEach(() => vi.unstubAllGlobals());

  it('is dated the day they left, and says who added it', async () => {
    await addOut({ ...base, record: out, addedBy: 'Demo IT', id: 'x' });
    const saved = fromListItem(list[1]);
    expect(saved).toMatchObject({
      type: 'OUT', day: '2026-03-05', name: 'Aina', signed: false, source: 'Added by IT', remarks: 'ok',
      serials: ['S1'], edited: 'Added by Demo IT on 23/12/2026', added: true,
    });
    const file = buildRecordExport([saved], { title: 'T' });
    expect(file.rows[0][1]).toEqual(new Date('2026-03-05T00:00:00Z'));
    expect(file.rows[0].at(-1)).toBe('Added by Demo IT on 23/12/2026');
  });

  it('refuses a second OUT for the same person', async () => {
    await addOut({ ...base, record: out, addedBy: 'x', id: 'x' });
    await expect(addOut({ ...base, record: out, addedBy: 'x', id: 'y' })).rejects.toThrow(/already has an OUT/);
    expect(list).toHaveLength(2);
  });

  it('removes only a record IT added', async () => {
    await addOut({ ...base, record: out, addedBy: 'x', id: 'x' });
    await expect(removeAddedOut({ ...base, record: fromListItem(list[0]) })).rejects.toThrow(/Only/);
    await removeAddedOut({ ...base, record: fromListItem(list[1]) });
    expect(list).toHaveLength(1);
  });
});
