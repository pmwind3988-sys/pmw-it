import { describe, expect, it, vi } from 'vitest';
import { createFakeGraph } from './fakeGraph.js';
import { createGraph } from './graph.js';
import { ConflictError, LockedError } from './errors.js';
import { createServerLogApi, LOG_FILE, WAITING_FOLDER } from './serverLogApi.js';
import { createSiteCaller, handleLogRecords } from './serverLogHandler.js';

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
    const run = async (method, caller) => {
      const res = { setHeader() {}, end(text) { this.body = JSON.parse(text); } };
      await handleLogRecords({ method, headers: {}, body: visit({ timeIn: '2025-01-01T10:00' }) }, res, {
        services: { log: api, config }, verifyCaller: async () => caller,
      });
      return res;
    };
    expect((await run('GET', null)).statusCode).toBe(401);
    expect((await run('GET', null)).body.records).toBeUndefined();
    expect((await run('POST', { name: 'V', canAdd: false })).statusCode).toBe(403);
    expect((await run('POST', { name: 'V', canAdd: true })).statusCode).toBe(200);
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
