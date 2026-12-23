import {
  describe, it, expect, afterEach, vi,
} from 'vitest';
import {
  planEdit, updateDevice, deleteDevice, deleteDevices, EDITABLE_FIELDS, planRename, renameDevice,
} from './updateDevice.js';
import { provisionDeviceColumns } from './provisionLists.js';

vi.mock('./provisionLists.js', () => ({ provisionDeviceColumns: vi.fn(async () => 'D') }));

const SITE = 'https://contoso.sharepoint.com/sites/it';

const row = (overrides) => ({
  id: 7, computerName: 'PC1', owner: 'Ashraf', department: null, deviceType: 'Laptop',
  manualFields: null, ...overrides,
});

describe('EDITABLE_FIELDS', () => {
  it('covers only the values the import guessed', () => {
    expect(EDITABLE_FIELDS).toEqual(['owner', 'department', 'deviceType', 'location', 'detectedEmail']);
  });

  it('does not let anything read out of the scan file be retyped', () => {
    for (const field of ['cpuModel', 'installedRamGB', 'windowsVersion', 'storageType']) {
      expect(EDITABLE_FIELDS).not.toContain(field);
    }
  });
});

describe('planEdit', () => {
  it('finds nothing when the value is unchanged', () => {
    expect(planEdit(row(), { owner: 'Ashraf' }).changes).toEqual([]);
  });

  it('stores a typed location as an upper-case code', () => {
    const result = planEdit(row(), { location: ' f3 ' });
    expect(result.changes).toEqual([
      { fieldName: 'location', oldValue: '', newValue: 'F3', changeType: 'Added' },
    ]);
  });

  it('records an edit and marks the field as hand-set', () => {
    const result = planEdit(row(), { owner: 'Ashraf Azahari' });
    expect(result.changes).toEqual([
      { fieldName: 'owner', oldValue: 'Ashraf', newValue: 'Ashraf Azahari', changeType: 'Updated' },
    ]);
    expect(result.manualFields).toEqual(['owner']);
  });

  it('calls filling an empty field Added', () => {
    const result = planEdit(row(), { department: 'IT' });
    expect(result.changes[0].changeType).toBe('Added');
    expect(result.manualFields).toEqual(['department']);
  });

  it('hands a field back to the scan file when it is cleared', () => {
    // Blanking is the only way to undo a correction. Without it the field
    // would stay frozen against every future import.
    const result = planEdit(row({ owner: 'Wrong Name', manualFields: ['owner'] }), { owner: '' });
    expect(result.changes[0].changeType).toBe('Removed');
    expect(result.manualFields).toEqual([]);
  });

  it('keeps fields marked earlier that this edit did not touch', () => {
    const result = planEdit(
      row({ manualFields: ['department'] }),
      { owner: 'Ashraf Azahari' },
    );
    expect(result.manualFields.sort()).toEqual(['department', 'owner']);
  });

  it('handles several fields in one edit', () => {
    const result = planEdit(row(), {
      owner: 'Ashraf Azahari', department: 'IT', deviceType: 'Desktop',
    });
    expect(result.changes.map((c) => c.fieldName)).toEqual(['owner', 'department', 'deviceType']);
    expect(result.manualFields).toEqual(['owner', 'department', 'deviceType']);
  });

  it('ignores a field the edit did not include', () => {
    const result = planEdit(row({ department: 'SALES' }), { owner: 'Ashraf Azahari' });
    expect(result.changes.map((c) => c.fieldName)).toEqual(['owner']);
  });
});

function fakeSharePoint({ failOn } = {}) {
  const calls = [];
  const reply = (status = 200) => ({
    ok: status >= 200 && status < 300,
    status,
    json: async () => ({}),
    text: async () => 'boom',
    headers: { get: () => null },
  });

  return {
    calls,
    fetch: async (url, init = {}) => {
      calls.push({ url, method: init.method, headers: init.headers ?? {}, body: init.body ? JSON.parse(init.body) : undefined });
      if (url.endsWith('/_api/contextinfo')) {
        return { ...reply(), json: async () => ({ d: { GetContextWebInformation: { FormDigestValue: 'D' } } }) };
      }
      if (failOn && url.includes(failOn)) return reply(400);
      return reply();
    },
  };
}

const writes = (calls) => calls.filter((c) => c.method === 'POST' && !c.url.endsWith('/contextinfo'));

describe('updateDevice', () => {
  afterEach(() => { vi.unstubAllGlobals(); provisionDeviceColumns.mockClear(); });

  it('writes straight away, without checking the columns first', async () => {
    const sp = fakeSharePoint();
    vi.stubGlobal('fetch', sp.fetch);
    await updateDevice({ siteUrl: SITE, token: 't', existing: row(), edits: { location: 'f2' } });
    expect(provisionDeviceColumns).not.toHaveBeenCalled();
  });

  it('adds the columns and writes again when SharePoint says one is missing', async () => {
    const sp = fakeSharePoint();
    let refused = false;
    vi.stubGlobal('fetch', async (url, init) => {
      if (!refused && url.includes('items(7)')) {
        refused = true;
        sp.calls.push({ url });
        return { ok: false, status: 400, text: async () => "The property 'Location' does not exist on type 'SP.Data.X'", headers: { get: () => null } };
      }
      return sp.fetch(url, init);
    });
    await updateDevice({ siteUrl: SITE, token: 't', existing: row(), edits: { location: 'f2' } });
    expect(provisionDeviceColumns).toHaveBeenCalledTimes(1);
    const merges = sp.calls.filter((c) => c.url.includes('items(7)'));
    expect(merges).toHaveLength(2);
    expect(merges[1].body.Location).toBe('F2');
  });

  it('does not add columns for any other refusal', async () => {
    vi.stubGlobal('fetch', fakeSharePoint({ failOn: 'items(7)' }).fetch);
    await expect(updateDevice({ siteUrl: SITE, token: 't', existing: row(), edits: { location: 'F2' } }))
      .rejects.toThrow('(400)');
    expect(provisionDeviceColumns).not.toHaveBeenCalled();
  });

  it('sends only the edited columns plus the manual list', async () => {
    const sp = fakeSharePoint();
    vi.stubGlobal('fetch', sp.fetch);

    await updateDevice({
      siteUrl: SITE, token: 't', existing: row(), edits: { owner: 'Ashraf Azahari' },
      changedBy: 'me@pmw-group.com',
    });

    const patch = writes(sp.calls).find((c) => c.url.includes('items(7)'));
    expect(patch.headers['X-HTTP-Method']).toBe('MERGE');
    expect(patch.body).toEqual({
      ManualFields: 'owner', Owner: 'Ashraf Azahari', OwnerSource: 'Manual',
    });
  });

  it('writes a change row per edited field', async () => {
    const sp = fakeSharePoint();
    vi.stubGlobal('fetch', sp.fetch);

    await updateDevice({
      siteUrl: SITE, token: 't', existing: row(),
      edits: { owner: 'Ashraf Azahari', department: 'IT' },
      changedBy: 'me@pmw-group.com',
    });

    const logged = writes(sp.calls).filter((c) => c.url.includes('Changes'));
    expect(logged.map((c) => c.body.FieldName)).toEqual(['owner', 'department']);
    expect(logged[0].body.ChangedBy).toBe('me@pmw-group.com');
    expect(logged[0].body.ChangedOnMYT).toMatch(/\d{2}\/\d{2}\/\d{4} \d{2}:\d{2} [AP]M/);
  });

  it('does not touch SharePoint at all when nothing changed', async () => {
    const sp = fakeSharePoint();
    vi.stubGlobal('fetch', sp.fetch);

    const result = await updateDevice({
      siteUrl: SITE, token: 't', existing: row(), edits: { owner: 'Ashraf' },
    });

    expect(result.changes).toEqual([]);
    expect(sp.calls).toHaveLength(0);
  });

  it('refuses a row with no id rather than guessing', async () => {
    await expect(updateDevice({
      siteUrl: SITE, token: 't', existing: row({ id: null }), edits: { owner: 'X' },
    })).rejects.toThrow(/no id/);
  });

  it('reports a rejected save instead of pretending it worked', async () => {
    const sp = fakeSharePoint({ failOn: 'items(7)' });
    vi.stubGlobal('fetch', sp.fetch);

    await expect(updateDevice({
      siteUrl: SITE, token: 't', existing: row(), edits: { owner: 'X' },
    })).rejects.toThrow(/Could not save/);
  });

  it('ties every change row to the machine id', async () => {
    const sp = fakeSharePoint();
    vi.stubGlobal('fetch', sp.fetch);

    await updateDevice({
      siteUrl: SITE, token: 't', existing: row(), edits: { location: 'F3' }, changedBy: 'me',
    });

    const logged = writes(sp.calls).find((c) => c.url.includes('IT%20Device%20Changes'));
    expect(logged.body.DeviceId).toBe(7);
    expect(logged.body.FieldName).toBe('location');
  });
});

describe('deleteDevice', () => {
  afterEach(() => { vi.unstubAllGlobals(); });

  it('deletes the row and records the removal', async () => {
    const sp = fakeSharePoint();
    vi.stubGlobal('fetch', sp.fetch);

    const result = await deleteDevice({
      siteUrl: SITE, token: 't', device: row(), changedBy: 'me@pmw-group.com',
    });

    const removal = writes(sp.calls).find((c) => c.url.includes('items(7)'));
    expect(removal.headers['X-HTTP-Method']).toBe('DELETE');
    expect(removal.headers['IF-MATCH']).toBe('*');

    const logged = writes(sp.calls).find((c) => c.url.includes('Changes'));
    expect(logged.body).toMatchObject({
      Title: 'PC1', ChangeType: 'Removed', OldValue: 'PC1',
    });
    expect(result.removed).toBe('PC1');
  });

  it('refuses a row with no id', async () => {
    await expect(deleteDevice({ siteUrl: SITE, token: 't', device: row({ id: null }) }))
      .rejects.toThrow(/no id/);
  });

  it('does not log a removal when the delete itself failed', async () => {
    const sp = fakeSharePoint({ failOn: 'items(7)' });
    vi.stubGlobal('fetch', sp.fetch);

    await expect(deleteDevice({ siteUrl: SITE, token: 't', device: row() }))
      .rejects.toThrow(/Could not remove/);
    expect(writes(sp.calls).some((c) => c.url.includes('Changes'))).toBe(false);
  });

  it('ties the removal change-log row to the machine id', async () => {
    const sp = fakeSharePoint();
    vi.stubGlobal('fetch', sp.fetch);

    await deleteDevice({
      siteUrl: SITE, token: 't', device: row(), changedBy: 'me',
    });

    const logged = writes(sp.calls).find((c) => c.url.includes('Changes'));
    expect(logged.body.DeviceId).toBe(7);
    expect(logged.body.ChangeType).toBe('Removed');
  });
});

describe('deleteDevices', () => {
  afterEach(() => { vi.unstubAllGlobals(); });

  const three = [
    row({ id: 7, computerName: 'PC1' }),
    row({ id: 8, computerName: 'PC2' }),
    row({ id: 9, computerName: 'PC3' }),
  ];

  it('removes every row it was given and reports them by name', async () => {
    const sp = fakeSharePoint();
    vi.stubGlobal('fetch', sp.fetch);

    const result = await deleteDevices({
      siteUrl: SITE, token: 't', devices: three, changedBy: 'me@pmw-group.com',
    });

    expect(result.removed.sort()).toEqual(['PC1', 'PC2', 'PC3']);
    expect(result.failures).toEqual([]);

    const deletes = writes(sp.calls).filter((c) => c.headers['X-HTTP-Method'] === 'DELETE');
    expect(deletes.map((c) => c.url.match(/items\((\d+)\)/)[1]).sort()).toEqual(['7', '8', '9']);
  });

  it('asks for the form digest once, not once per machine', async () => {
    const sp = fakeSharePoint();
    vi.stubGlobal('fetch', sp.fetch);

    await deleteDevices({ siteUrl: SITE, token: 't', devices: three });

    expect(sp.calls.filter((c) => c.url.endsWith('/contextinfo'))).toHaveLength(1);
  });

  it('records a removal for each machine, because none of them leaves silently', async () => {
    const sp = fakeSharePoint();
    vi.stubGlobal('fetch', sp.fetch);

    await deleteDevices({
      siteUrl: SITE, token: 't', devices: three, changedBy: 'me@pmw-group.com',
    });

    const logged = writes(sp.calls).filter((c) => c.url.includes('Changes'));
    expect(logged.map((c) => c.body.Title).sort()).toEqual(['PC1', 'PC2', 'PC3']);
    expect(logged.every((c) => c.body.ChangeType === 'Removed')).toBe(true);
    expect(logged.every((c) => c.body.ChangedBy === 'me@pmw-group.com')).toBe(true);
  });

  it('removes the rest when one machine fails, and names the one that did not', async () => {
    const sp = fakeSharePoint({ failOn: 'items(8)' });
    vi.stubGlobal('fetch', sp.fetch);

    const result = await deleteDevices({ siteUrl: SITE, token: 't', devices: three });

    expect(result.removed.sort()).toEqual(['PC1', 'PC3']);
    expect(result.failures).toHaveLength(1);
    expect(result.failures[0].computerName).toBe('PC2');
    expect(result.failures[0].error).toMatch(/Could not remove/);
  });

  it('does not log a removal for the machine whose delete failed', async () => {
    const sp = fakeSharePoint({ failOn: 'items(8)' });
    vi.stubGlobal('fetch', sp.fetch);

    await deleteDevices({ siteUrl: SITE, token: 't', devices: three });

    const logged = writes(sp.calls).filter((c) => c.url.includes('Changes'));
    expect(logged.map((c) => c.body.Title).sort()).toEqual(['PC1', 'PC3']);
  });

  it('reports a row with no id as a failure rather than abandoning the batch', async () => {
    const sp = fakeSharePoint();
    vi.stubGlobal('fetch', sp.fetch);

    const result = await deleteDevices({
      siteUrl: SITE,
      token: 't',
      devices: [row({ id: null, computerName: 'PCX' }), row({ id: 7, computerName: 'PC1' })],
    });

    expect(result.removed).toEqual(['PC1']);
    expect(result.failures[0]).toMatchObject({ computerName: 'PCX' });
    expect(result.failures[0].error).toMatch(/no id/);
  });

  it('does not touch SharePoint when the selection is empty', async () => {
    const sp = fakeSharePoint();
    vi.stubGlobal('fetch', sp.fetch);

    const result = await deleteDevices({ siteUrl: SITE, token: 't', devices: [] });

    expect(result).toEqual({ removed: [], failures: [] });
    expect(sp.calls).toHaveLength(0);
  });

  it('counts progress up to the size of the selection', async () => {
    const sp = fakeSharePoint();
    vi.stubGlobal('fetch', sp.fetch);
    const seen = [];

    await deleteDevices({
      siteUrl: SITE, token: 't', devices: three, onProgress: (done, total) => seen.push([done, total]),
    });

    expect(seen).toHaveLength(3);
    expect(seen.at(-1)).toEqual([3, 3]);
  });
});

describe('planRename', () => {
  it('records the old name as a rename and holds the new one against imports', () => {
    const plan = planRename(row({ manualFields: ['owner'] }), '  PMW-LT-042 ', []);
    expect(plan.name).toBe('PMW-LT-042');
    expect(plan.change).toEqual({
      fieldName: 'computerName', oldValue: 'PC1', newValue: 'PMW-LT-042', changeType: 'Updated',
    });
    expect(plan.manualFields).toEqual(['owner', 'computerName']);
    expect(plan.previousNames).toEqual(['PC1']);
  });

  it('adds the outgoing name to the names it had before', () => {
    expect(planRename(row({ previousNames: ['OLD-1'] }), 'PC9').previousNames).toEqual(['OLD-1', 'PC1']);
  });

  it('refuses a blank name and the name it already has', () => {
    expect(planRename(row(), '   ').error).toMatch(/Type/);
    expect(planRename(row(), 'PC1').error).toMatch(/already its name/);
  });

  it('refuses a name another machine answers to, whatever its case', () => {
    const others = [row(), row({ id: 8, computerName: 'PC2' })];
    expect(planRename(row(), 'pc2', others).error).toMatch(/PC2 is already another machine/);
  });

  it('does not count the machine itself as taking the name', () => {
    expect(planRename(row(), 'pc1 ', [row()]).name).toBe('pc1');
    expect(planRename(row(), 'Pc1-new', [row()]).error).toBeUndefined();
  });
});

describe('renameDevice', () => {
  afterEach(() => { vi.unstubAllGlobals(); });

  it('writes the new Title and manual list, then logs the rename under the machine id', async () => {
    const sp = fakeSharePoint();
    vi.stubGlobal('fetch', sp.fetch);

    const result = await renameDevice({
      siteUrl: SITE, token: 't', existing: row(), newName: 'PC9', devices: [row()], changedBy: 'me@pmw-group.com',
    });

    expect(result).toEqual({ name: 'PC9', logFailed: false });
    const [merge, log] = writes(sp.calls);
    expect(merge.url).toContain('items(7)');
    expect(merge.body).toEqual({ Title: 'PC9', ManualFields: 'computerName', PreviousNames: 'PC1' });
    expect(log.body).toMatchObject({
      Title: 'PC1', DeviceId: 7, FieldName: 'computerName', OldValue: 'PC1', NewValue: 'PC9',
      ChangedBy: 'me@pmw-group.com',
    });
  });

  it('writes nothing when the name is refused', async () => {
    const sp = fakeSharePoint();
    vi.stubGlobal('fetch', sp.fetch);
    await expect(renameDevice({ siteUrl: SITE, token: 't', existing: row(), newName: '', devices: [] }))
      .rejects.toThrow(/Type/);
    expect(writes(sp.calls)).toEqual([]);
  });

  it('still reports the rename when only the history line fails', async () => {
    vi.stubGlobal('fetch', fakeSharePoint({ failOn: 'Changes' }).fetch);
    const result = await renameDevice({ siteUrl: SITE, token: 't', existing: row(), newName: 'PC9', devices: [] });
    expect(result).toEqual({ name: 'PC9', logFailed: true });
  });
});
