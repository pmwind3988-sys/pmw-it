import { beforeAll, describe, expect, it, vi } from 'vitest';
import { createFakeGraph } from './fakeGraph.js';
import { createGraph } from './graph.js';
import { ConflictError, LockedError } from './errors.js';
import { readLogFile, writeLogFile } from '../src/features/serverlog/logFile.js';
import { createServerLogApi, LOG_FILE, WAITING_FOLDER } from './serverLogApi.js';
import { createSiteCaller, handleLogRecords } from './serverLogHandler.js';

// Loading the Excel library can outlast a test's own time limit on a busy machine.
beforeAll(() => import('exceljs'), 60000);

const CODE = 'abcDEF1234';
const NOW = Date.parse('2026-12-24T02:42:00Z');
const setup = (options = {}) => {
  const fail = {};
  const graph = createFakeGraph({ settings: { serverLogLink: { code: CODE } }, fail, ...options });
  return { graph, fail, api: createServerLogApi({ graph, now: () => NOW }) };
};
const visit = (over) => ({ name: 'Ali', purpose: 'UPS', ...over });

describe('the public form', () => {
  it('records a visit at the server\'s time, whatever the visitor sends', async () => {
    const { api } = setup();
    const { status, body } = await api.submit(CODE, visit({ timeIn: '2020-01-01T00:00', recordedBy: 'boss' }));
    expect(status).toBe(200);
    expect(body).toEqual({ state: 'recorded', timeIn: '2026-12-24T02:42:00.000Z', name: 'Ali' });
    const { body: log } = await api.list();
    expect(log.records).toHaveLength(1);
    expect(log.records[0]).toMatchObject({ timeIn: '2026-12-24T02:42:00.000Z', recordedBy: 'Visitor (form)' });
  });

  it('refuses a wrong or replaced link, and an incomplete visit', async () => {
    const { api, graph } = setup();
    expect((await api.open(CODE)).status).toBe(200);
    expect((await api.open("x' or 1")).status).toBe(404);
    expect((await api.submit(CODE, { name: 'Ali' })).body.errors.purpose).toBeTruthy();
    graph.settingRows.set('serverLogLink', { code: 'zzzzzzzzzz' });
    expect((await api.submit(CODE, visit())).status).toBe(404);
    expect(graph.documents.size).toBe(0);
  });

  it('counts the same visit sent twice once, and slows a flood', async () => {
    const { api } = setup();
    await api.submit(CODE, visit({ ref: 'RRRRRRRRRR' }));
    await api.submit(CODE, visit({ ref: 'RRRRRRRRRR' }));
    await api.submit(CODE, visit({ ref: 'RRRRRRRRRR' }));
    expect((await api.list()).body.records).toHaveLength(1);
    let last;
    for (let i = 0; i < 30; i += 1) last = await api.submit(CODE, visit({ ref: 'RRRRRRRRRR' }));
    expect(last.status).toBe(429);
  });
});

describe('keeping records', () => {
  it('keeps a visit while the Excel file is open, and moves it in afterwards', async () => {
    const { api, graph, fail } = setup();
    await api.submit(CODE, visit({ name: 'First' }));
    fail.locked = true;
    expect((await api.submit(CODE, visit({ name: 'Second' }))).status).toBe(200);
    const during = (await api.list()).body;
    expect(during.records.map((r) => r.name)).toEqual(['First', 'Second']);
    expect(during.waiting).toBe(1);

    fail.locked = false;
    expect((await api.list()).body.waiting).toBe(0);
    await api.list();
    expect(await graph.listDocuments(WAITING_FOLDER)).toEqual([]);
    expect((await api.list()).body.records).toHaveLength(2);
  });

  it('loses nobody when several submit at once', async () => {
    const { api } = setup();
    await Promise.all(['A', 'B', 'C', 'D', 'E', 'F'].map((name) => api.submit(CODE, visit({ name }))));
    expect((await api.list()).body.records.map((r) => r.name).sort()).toEqual(['A', 'B', 'C', 'D', 'E', 'F']);
  });

  it('never overwrites a file it cannot read, and still keeps the visit', async () => {
    const { api, graph } = setup();
    const quiet = vi.spyOn(console, 'error').mockImplementation(() => {});
    graph.documents.set(LOG_FILE, { eTag: '"x"', bytes: new Uint8Array([1, 2, 3]), webUrl: '' });
    expect((await api.submit(CODE, visit())).status).toBe(200);
    expect(graph.documents.get(LOG_FILE).eTag).toBe('"x"');
    expect(await graph.listDocuments(WAITING_FOLDER)).toHaveLength(1);
    quiet.mockRestore();
  });

  it('files an old record under its own time, marked with who added it', async () => {
    const { api } = setup();
    await api.submit(CODE, visit());
    const bad = await api.add(visit({ timeIn: '2027-01-01T10:00' }), { name: 'Mei' });
    expect(bad.status).toBe(422);
    await api.add(visit({ name: 'Old', timeIn: '2025-03-01T09:00' }), { name: 'Mei' });
    const { records } = (await api.list()).body;
    expect(records[0]).toMatchObject({ name: 'Old', timeIn: '2025-03-01T01:00:00.000Z', recordedBy: 'Added by IT: Mei' });
  });
});

describe('editing and removing', () => {
  const mei = { name: 'Mei' };
  const seeded = async () => {
    const all = setup();
    await all.api.submit(CODE, visit({ ref: 'AAAAAAAAAA', name: 'Ali' }));
    await all.api.submit(CODE, visit({ ref: 'BBBBBBBBBB', name: 'Siti' }));
    return all;
  };
  const names = async (api) => (await api.list()).body.records.map((r) => r.name).sort();
  const correction = (over) => ({ ref: 'AAAAAAAAAA', timeIn: '2026-12-24T10:42', name: 'Ali Hassan', purpose: 'Battery', ...over });

  it('corrects one record in the Excel file and says who did', async () => {
    const { api } = await seeded();
    expect((await api.edit(correction(), mei)).status).toBe(200);
    await api.edit(correction({ timeIn: '2026-12-24T09:00' }), { name: 'Tan' });
    const { records } = (await api.list()).body;
    expect(records).toHaveLength(2);
    expect(records[0]).toMatchObject({
      name: 'Ali Hassan', purpose: 'Battery', timeIn: '2026-12-24T01:00:00.000Z', recordedBy: 'Visitor (form) · Edited by IT: Tan',
    });
    expect((await api.edit(correction({ name: '' }), mei)).status).toBe(422);
  });

  it('keeps the seconds of a time nobody touched', async () => {
    const { api } = setup();
    const graph = createFakeGraph({ settings: { serverLogLink: { code: CODE } } });
    const late = createServerLogApi({ graph, now: () => NOW + 37000 });
    await late.submit(CODE, visit({ ref: 'AAAAAAAAAA' }));
    expect((await late.edit(correction(), mei)).body.record.timeIn).toBe('2026-12-24T02:42:37.000Z');
    expect((await api.edit(correction(), mei)).status).toBe(404);
  });

  it('removes one record for good, waiting copy included', async () => {
    const { api, graph } = await seeded();
    expect(await graph.listDocuments(WAITING_FOLDER)).toContain('BBBBBBBBBB.json');
    expect((await api.remove({ ref: 'BBBBBBBBBB' })).status).toBe(200);
    expect(await names(api)).toEqual(['Ali']);
    expect((await api.remove({ ref: 'BBBBBBBBBB' })).status).toBe(404);
    await api.remove({ ref: 'AAAAAAAAAA' });
    expect(await names(api)).toEqual([]);
    await api.submit(CODE, visit({ name: 'Next' }));
    expect(await names(api)).toEqual(['Next']);
  });

  it('changes nothing while the file is open, and says so', async () => {
    const { api, fail } = await seeded();
    fail.locked = true;
    expect((await api.remove({ ref: 'AAAAAAAAAA' })).status).toBe(423);
    expect((await api.edit(correction(), mei)).body.error).toMatch(/Excel file open/);
    fail.locked = false;
    expect(await names(api)).toEqual(['Ali', 'Siti']);
  });

  it('loses nobody who signs in while a record is being removed', async () => {
    const { api } = await seeded();
    await Promise.all([api.remove({ ref: 'AAAAAAAAAA' }), ...['C', 'D'].map((name) => api.submit(CODE, visit({ name })))]);
    expect(await names(api)).toEqual(['C', 'D', 'Siti']);
  });

  it('gives a line typed or copied in Excel a ref of its own, so it can be managed alone', async () => {
    const { api, graph } = await seeded();
    const from = await readLogFile(graph.documents.get(LOG_FILE).bytes);
    const [first] = from.records;
    const bytes = await writeLogFile([...from.records, { ...first, name: 'Copied' }, { ...first, ref: '', name: 'Typed' }], { from });
    graph.documents.set(LOG_FILE, { ...graph.documents.get(LOG_FILE), bytes });
    const { records } = (await api.list()).body;
    expect(new Set(records.map((r) => r.ref)).size).toBe(4);
    await api.remove({ ref: records.find((r) => r.name === 'Copied').ref });
    expect(await names(api)).toEqual(['Ali', 'Siti', 'Typed']);
  });
});

describe('who may use the portal side', () => {
  const config = { tenantId: 't', portalClientId: 'app', siteUrl: 'https://x.sharepoint.com/sites/IT' };
  const token = (over) => `h.${Buffer.from(JSON.stringify({
    tid: 't', appid: 'app', aud: 'https://x.sharepoint.com', exp: 9999999999, ...over,
  })).toString('base64url')}.s`;
  const site = (low, ok = true) => vi.fn(async () => ({
    ok, json: async () => ({ CurrentUser: { Title: 'Mei' }, EffectiveBasePermissions: { High: '0', Low: String(low) } }),
  }));

  it('believes SharePoint about the person, and only for this portal\'s tokens', async () => {
    expect(await createSiteCaller({ ...config, fetchImpl: site(0x7) })(token())).toEqual({ name: 'Mei', canAdd: true });
    expect((await createSiteCaller({ ...config, fetchImpl: site(0x1) })(token())).canAdd).toBe(false);
    expect(await createSiteCaller({ ...config, fetchImpl: site(0x7, false) })(token())).toBeNull();
    for (const over of [{ tid: 'o' }, { appid: 'o' }, { aud: 'https://graph.microsoft.com' }, { exp: 1 }]) {
      const fetchImpl = site(0x7);
      expect(await createSiteCaller({ ...config, fetchImpl })(token(over))).toBeNull();
      expect(fetchImpl).not.toHaveBeenCalled();
    }
  });

  it('answers nothing without a sign-in, and no adding without edit rights', async () => {
    const { api } = setup();
    const run = async (method, caller, over) => {
      const res = { setHeader() {}, end(text) { this.body = JSON.parse(text); } };
      await handleLogRecords({ method, headers: {}, body: visit({ timeIn: '2025-01-01T10:00', ...over }) }, res, {
        services: { log: api, config }, verifyCaller: async () => caller,
      });
      return res;
    };
    expect((await run('GET', null)).statusCode).toBe(401);
    expect((await run('GET', null)).body.records).toBeUndefined();
    expect((await run('POST', { name: 'V', canAdd: false })).statusCode).toBe(403);
    for (const action of ['edit', 'remove']) {
      expect((await run('POST', { name: 'V', canAdd: false }, { action })).statusCode).toBe(403);
    }
    const added = await run('POST', { name: 'V', canAdd: true });
    expect(added.statusCode).toBe(200);
    expect((await run('POST', { name: 'V', canAdd: true }, { action: 'other' })).statusCode).toBe(400);
    const { ref } = added.body.record;
    expect((await run('POST', { name: 'V', canAdd: true }, { action: 'remove', ref })).statusCode).toBe(200);
    expect((await api.list()).body.records).toEqual([]);
  });
});

describe('saving through Graph', () => {
  const graphWith = (answers) => {
    const calls = [];
    const fetchImpl = async (url, options = {}) => {
      calls.push({ url: String(url), ...options });
      const found = answers.find(([match]) => String(url).includes(match));
      const [, status, body = {}] = found ?? ['', 200, { id: 'site', access_token: 't', expires_in: 3600 }];
      return { ok: status < 400, status, json: async () => body, text: async () => '' };
    };
    return { calls, graph: createGraph({ siteUrl: 'https://x.sharepoint.com/sites/IT', fetchImpl }) };
  };

  it('replaces only the version it read, and sends no token to the upload address', async () => {
    const { graph, calls } = graphWith([['createUploadSession', 200, { uploadUrl: 'https://up.test/1' }], ['up.test', 200]]);
    await graph.writeDocument('IT Portal/a b.xlsx', new Uint8Array(10), { eTag: '"v1"' });
    const session = calls.find((call) => call.url.includes('createUploadSession'));
    expect(session.url).toContain('/drive/root:/IT%20Portal/a%20b.xlsx:/createUploadSession');
    expect(session.headers['If-Match']).toBe('"v1"');
    const put = calls.find((call) => call.url.includes('up.test'));
    expect(put.headers).toEqual({ 'Content-Range': 'bytes 0-9/10' });
  });

  it('tells a changed file from one that is open in Excel', async () => {
    const write = (answers) => graphWith(answers).graph.writeDocument('a.xlsx', new Uint8Array(1), { eTag: 'e' });
    await expect(write([['createUploadSession', 412]])).rejects.toBeInstanceOf(ConflictError);
    await expect(write([['createUploadSession', 423]])).rejects.toBeInstanceOf(LockedError);
    await expect(write([['createUploadSession', 200, { uploadUrl: 'https://up.test/1' }], ['up.test', 423]]))
      .rejects.toBeInstanceOf(LockedError);
  });
});
