import { afterEach, beforeEach, describe, it, expect, vi } from 'vitest';
import { refreshRecords } from './refreshRecords.js';
import { appRow } from './testRows.js';

vi.mock('../../sharepoint/provision.js', () => ({ provisionSchema: vi.fn(async () => 'digest') }));

const SITE = 'https://sp.test/sites/it';
const PNG = new Uint8Array([0x89, 0x50, 1]);
const json = (value, status = 200) => new Response(JSON.stringify(value), { status });

let app;
let list;
let settings;
let uploads;
let signatures;
let refuse;

/** Dataverse leaves out whatever `$select` does not name, so a forgotten column has to go missing here too. */
async function onlyAskedFor(response, at) {
  const data = await response.json();
  const asked = new Set(/\$select=([^&]+)/.exec(at)[1].split(','));
  if (Array.isArray(data.value)) {
    data.value = data.value.map((row) => Object.fromEntries(
      Object.entries(row).filter(([key]) => asked.has(key.split('@')[0])),
    ));
  }
  return json(data, response.status);
}

/** Just enough of Dataverse and SharePoint to run a whole refresh. */
async function fakeFetch(url, { method = 'GET', headers = {}, body } = {}) {
  const at = decodeURIComponent(url);
  if (at.startsWith('https://org07dd3269')) {
    if (at.includes('/$value')) return signatures(at);
    return onlyAskedFor(await app(), at);
  }
  if (at.includes('RootFolder')) return json({ d: { ServerRelativeUrl: '/sites/it/Signatures' } });
  if (at.includes('/Files/add')) {
    uploads.push(/url='([^']+)'/.exec(at)[1]);
    return json({ d: { ServerRelativeUrl: `/sites/it/Signatures/${uploads.at(-1)}` } });
  }
  const rows = at.includes('IT Portal Settings') ? settings : list;
  if (method === 'GET') return json({ value: rows });
  const values = JSON.parse(body);
  if (refuse?.(values)) return json({}, 400);
  if (headers['X-HTTP-Method'] === 'MERGE') {
    Object.assign(rows.find((row) => row.Id === Number(/items\((\d+)\)/.exec(at)[1])), values);
    return new Response(null, { status: 204 });
  }
  rows.push({ Id: rows.length + 1, ...values });
  return json({}, 201);
}

// Records are copied several at a time, so their order in the list is not fixed.
const saved = (id) => list.find((row) => row.SourceId === id);

const run = (over) => refreshRecords({
  siteUrl: SITE, getAppToken: async () => 'app', getToken: async () => ({ accessToken: 'sp' }), now: () => 5, ...over,
});

beforeEach(() => {
  list = []; settings = []; uploads = []; refuse = null;
  signatures = () => new Response(PNG);
  app = () => json({ value: [appRow({ id: 'a', usersignatureid: 's' }), appRow({ id: 'b', name: 'Other' })] });
  vi.stubGlobal('fetch', vi.fn(fakeFetch));
  vi.spyOn(console, 'error').mockImplementation(() => {});
});
afterEach(() => { vi.unstubAllGlobals(); vi.restoreAllMocks(); });

describe('refreshRecords', () => {
  it('copies everything once, then adds none', async () => {
    expect(await run()).toMatchObject({ added: 2, updated: 0, unchanged: 0, failures: [], stopped: false });
    expect(saved('a')).toMatchObject({ SourceId: 'a', Signed: true, SignatureUrl: '/sites/it/Signatures/powerapp-a-employee.png' });
    expect(JSON.parse(settings[0].SettingValue)).toEqual({ at: 5 });

    expect(await run()).toMatchObject({ added: 0, updated: 0, unchanged: 2 });
    expect(list).toHaveLength(2);
    expect(settings).toHaveLength(1);
  });

  it('brings over a date corrected in the Power App', async () => {
    await run();
    app = () => json({ value: [
      appRow({ id: 'a', version: 2, usersignatureid: 's', datesubmitted: '2026-12-15T08:33:00Z' }), appRow({ id: 'b', name: 'Other' }),
    ] });
    expect(await run()).toMatchObject({ added: 0, updated: 1, unchanged: 1 });
    expect(saved('a').RecordDay).toBe('2026-12-15');
  });

  it('catches up copies saved without a version', async () => {
    await run();
    for (const row of list) row.SourceVersion = null;
    expect(await run()).toMatchObject({ updated: 2, unchanged: 0 });
    expect(await run()).toMatchObject({ updated: 0, unchanged: 2 });
  });

  it('saves a record whose signature failed, names it, and fetches the signature next time', async () => {
    signatures = () => json({}, 500);
    expect((await run()).failures).toEqual([{ name: 'Sample Person', what: 'signature' }]);
    expect(saved('a')).toMatchObject({ Signed: true, SignatureUrl: '', SignaturePending: true });

    signatures = () => new Response(PNG);
    expect(await run()).toMatchObject({ added: 0, updated: 1, unchanged: 1, failures: [] });
    expect(saved('a')).toMatchObject({ SignaturePending: false });
    expect(saved('a').SignatureUrl).not.toBe('');
  });

  it('copies the rest when one record is refused, and adds that one later', async () => {
    refuse = (values) => values.SourceId === 'a';
    expect(await run()).toMatchObject({ added: 1, failures: [{ name: 'Sample Person', what: 'record' }] });
    refuse = null;
    expect(await run()).toMatchObject({ added: 1, unchanged: 1 });
  });

  it('marks a record that is gone from the Power App, and keeps it', async () => {
    await run();
    app = () => json({ value: [appRow({ id: 'b', name: 'Other' })] });
    expect(await run()).toMatchObject({ marked: 1 });
    expect(list).toHaveLength(2);
    expect(saved('a').NotInPowerApp).toBe(true);
  });

  it('leaves an OUT that IT added alone', async () => {
    await run();
    list.push({ Id: 3, SourceId: 'added:x', RecordType: 'OUT' });
    expect(await run()).toMatchObject({ unchanged: 2, marked: 0, held: 0 });
    expect(list[2].NotInPowerApp).toBeUndefined();
  });

  it('writes nothing more after Stop, and marks nothing', async () => {
    await run();
    const controller = new AbortController();
    app = () => json({ value: [appRow({ id: 'c' }), appRow({ id: 'd' })] });
    const summary = await run({
      signal: controller.signal, onStep: ({ total }) => { if (total) controller.abort(); },
    });
    expect(summary).toMatchObject({ stopped: true, added: 0, marked: 0 });
    expect(list).toHaveLength(2);
    expect(list.some((row) => row.NotInPowerApp)).toBe(false);
  });

  it.each([
    ['no access', () => json({}, 403), /cannot read/],
    ['a page that is not a list', () => json({ hello: 1 }), /not a list/],
    ['a second page from somewhere else', () => json({ value: [], '@odata.nextLink': 'https://evil.test/x' }), /unexpected address/],
  ])('changes nothing on %s', async (_, answer, message) => {
    app = answer;
    await expect(run()).rejects.toThrow(message);
    expect(list).toEqual([]);
  });

  it('refuses an empty answer once there are copies', async () => {
    await run();
    app = () => json({ value: [] });
    await expect(run()).rejects.toThrow(/no records at all/);
  });
});
