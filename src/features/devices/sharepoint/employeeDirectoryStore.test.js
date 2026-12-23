import { afterEach, describe, expect, it, vi } from 'vitest';
import { readDirectory, saveEmployeeNo } from './employeeDirectoryStore.js';

const FIELDS = ['PersonEmail', 'PersonName', 'EmployeeId', 'IsActive', 'Source', 'Confirmed']
  .map((name) => ({ Title: name, InternalName: name, StaticName: name, EntityPropertyName: name }));
const ROW = { Id: 4, PersonEmail: 'carmen@x.com', PersonName: 'Carmen', EmployeeId: 'PC 069' };
const answer = (body, status = 200) => ({ ok: status < 400, status, json: async () => body, text: async () => '' });

/** A stand-in for HR's site; `write` is what a save gets back. */
function hrSite({ write = answer({}, 204), row = ROW, read = 200 } = {}) {
  const writes = [];
  vi.stubGlobal('fetch', vi.fn(async (url, options) => {
    if (url.includes('/contextinfo')) return answer({ d: { GetContextWebInformation: { FormDigestValue: 'dg' } } });
    if (options.method === 'POST') { writes.push({ url, ...options, body: JSON.parse(options.body) }); return write; }
    if (read !== 200) return answer({}, read);
    if (url.includes('/fields?')) return answer({ value: FIELDS });
    if (url.includes('/items(4)')) return answer({ d: { ...row, __metadata: { etag: '"3"' } } });
    return answer({ value: [ROW] });
  }));
  return writes;
}

afterEach(() => vi.unstubAllGlobals());

const change = { token: 't', email: 'carmen@x.com', name: 'Carmen', employeeNo: 'PC 096', expected: 'PC 069' };

describe('HR’s directory', () => {
  it('reads people off the HR site', async () => {
    hrSite();
    expect((await readDirectory('t')).people[0]).toMatchObject({ id: 4, employeeNo: 'PC 069' });
    expect(fetch.mock.calls[0][0]).toContain('/sites/PMWHRDocs/');
  });
  it('writes only the number, against the version it read', async () => {
    const writes = hrSite();
    await expect(saveEmployeeNo(change)).resolves.toBe('update');
    expect(writes).toHaveLength(1);
    expect(writes[0].url).toContain('/items(4)');
    expect(writes[0].body).toEqual({ EmployeeId: 'PC 096' });
    expect(writes[0].headers).toMatchObject({ 'IF-MATCH': '"3"', 'X-HTTP-Method': 'MERGE' });
  });
  it('writes nothing when the number moved under it', async () => {
    const writes = hrSite({ row: { ...ROW, EmployeeId: 'PC 001' } });
    await expect(saveEmployeeNo(change)).rejects.toThrow(/just now/);
    expect(writes).toHaveLength(0);
  });
  it('says who to ask when the account may not read or edit', async () => {
    hrSite({ read: 403 });
    await expect(readDirectory('t')).rejects.toThrow(/cannot open/);
    hrSite({ write: answer({}, 403) });
    await expect(saveEmployeeNo(change)).rejects.toThrow(/edit rights/);
  });
});
