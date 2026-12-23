import { describe, it, expect } from 'vitest';
import { emailOf, withDetectedEmail, resolveDetectedEmail } from './detectedEmail.js';
import { planEdit } from '../sharepoint/updateDevice.js';
import { planImport } from '../sharepoint/syncDevices.js';
import { toListItem, fromListItem } from '../sharepoint/deviceSchema.js';
import { lifecycleItem } from '../sharepoint/writeLifecycle.js';
import { planLifecycle, ACTIONS } from '../lifecycle/planLifecycle.js';

const manualFields = ['detectedEmail'];

describe('emailOf', () => {
  it('accepts an address and nothing else', () => {
    expect(emailOf(' Carmen@PMW-Group.com ')).toBe('carmen@pmw-group.com');
    expect(emailOf('Unknown account')).toBeNull();
    expect(emailOf(null)).toBeNull();
  });
});

describe('withDetectedEmail', () => {
  it('reads the licence on a row saved before the column existed', () => {
    expect(withDetectedEmail({ detectedEmail: null, officeLicensedTo: 'A@x.com' }).detectedEmail).toBe('a@x.com');
  });
  it('keeps a typed email, and a removed one stays removed', () => {
    expect(withDetectedEmail({ detectedEmail: 'b@x.com', officeLicensedTo: 'a@x.com', manualFields }).detectedEmail).toBe('b@x.com');
    expect(withDetectedEmail({ detectedEmail: null, officeLicensedTo: 'a@x.com', manualFields }).detectedEmail).toBeNull();
  });
});

describe('resolveDetectedEmail', () => {
  const row = { owner: 'Carmen', officeLicensedTo: 'carmen@x.com', manualFields };
  it('keeps a typed email for the same owner', () => {
    expect(resolveDetectedEmail({ owner: 'carmen', officeLicensedTo: 'new@x.com', manualFields },
      { ...row, detectedEmail: 'typed@x.com' }).detectedEmail).toBe('typed@x.com');
  });
  it('drops a typed email when the scan brings another owner', () => {
    const next = resolveDetectedEmail({ owner: 'Aisyah', officeLicensedTo: 'aisyah@x.com', manualFields },
      { ...row, detectedEmail: 'typed@x.com' });
    expect(next).toMatchObject({ detectedEmail: 'aisyah@x.com', manualFields: [] });
    expect(resolveDetectedEmail({ owner: 'Aisyah', officeLicensedTo: 'carmen@x.com', manualFields },
      { ...row, detectedEmail: 'typed@x.com' }).detectedEmail).toBeNull();
  });
  it('brings a removed email back only for a different licence', () => {
    const blank = { ...row, detectedEmail: null };
    expect(resolveDetectedEmail({ owner: 'Carmen', officeLicensedTo: 'carmen@x.com', manualFields }, blank).detectedEmail).toBeNull();
    expect(resolveDetectedEmail({ owner: 'Carmen', officeLicensedTo: 'aisyah@x.com', manualFields }, blank).detectedEmail).toBe('aisyah@x.com');
  });
});

describe('an import', () => {
  const scan = {
    computerName: 'PC-1', serialNumber: 'ABC12345', owner: 'Carmen', scannedOn: 2, scanVersion: 'Version 2',
    officeLicensedTo: 'carmen@x.com', detectedEmail: 'carmen@x.com', sourceFileName: 'a.txt',
  };
  it('stores the licence email on a new machine', () => {
    expect(planImport([scan], []).inserts[0].body.DetectedEmail).toBe('carmen@x.com');
  });
  it('does not undo a typed email', () => {
    const row = {
      ...scan, id: 1, status: 'In use', computerModel: 'old', detectedEmail: 'typed@x.com', manualFields,
    };
    expect(planImport([{ ...scan, computerModel: 'new' }], [row]).updates[0].body.DetectedEmail).toBe('typed@x.com');
  });
});

describe('editing', () => {
  it('marks a removed email as decided by hand', () => {
    expect(planEdit({ detectedEmail: 'a@x.com' }, { detectedEmail: '' }).manualFields).toEqual(manualFields);
    expect(planEdit({ detectedEmail: 'a@x.com' }, { detectedEmail: ' A@X.com' }).changes).toEqual([]);
  });
  it('round-trips through the list', () => {
    expect(toListItem({ detectedEmail: 'a@x.com' }).DetectedEmail).toBe('a@x.com');
    expect(fromListItem({ DetectedEmail: 'a@x.com' }).detectedEmail).toBe('a@x.com');
  });
});

describe('a change of hands', () => {
  const device = {
    id: 1, computerName: 'PC-1', status: 'In use', owner: 'Carmen', location: 'F1', department: 'HR',
    detectedEmail: 'carmen@x.com', officeLicensedTo: 'carmen@x.com',
  };
  const plan = (action, input = {}, over = {}) => planLifecycle({
    device: { ...device, ...over }, stints: [], action, input, now: 10,
  });
  it('never passes the old email to the new owner', () => {
    const { fields } = plan(ACTIONS.CHANGE_OWNER, { owner: 'Aisyah', location: 'F1', department: 'HR' });
    expect(fields.detectedEmail).toBeNull();
    expect(fields.manualFields).toContain('detectedEmail');
    expect(lifecycleItem(fields).DetectedEmail).toBe('');
  });
  it('keeps it when only the place changes, and through a repair', () => {
    expect(plan(ACTIONS.CHANGE_OWNER, { owner: 'Carmen', location: 'F3', department: 'HR' }).fields).not.toHaveProperty('detectedEmail');
    expect(plan(ACTIONS.TO_REPAIR).fields).not.toHaveProperty('detectedEmail');
  });
  it('clears it into the stash and takes the email it is given on the way out', () => {
    expect(plan(ACTIONS.TO_STASH).fields.detectedEmail).toBeNull();
    const out = plan(ACTIONS.ASSIGN, { owner: 'Aisyah', email: 'Aisyah@x.com' }, { status: 'Spare', owner: null });
    expect(out.fields.detectedEmail).toBe('aisyah@x.com');
  });
});
