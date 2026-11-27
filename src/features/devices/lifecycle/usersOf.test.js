import { describe, it, expect } from 'vitest';
import { usersOf } from './usersOf.js';

const day = (d) => Date.UTC(2026, 0, d);
const machine = (over) => ({ id: 4, owner: 'Amir', status: null, createdOn: day(1), ...over });
const stint = (over) => ({ id: 1, deviceId: 4, owner: 'Farid', assignedOn: day(3), endedOn: day(10), ...over });

describe('usersOf', () => {
  it('names the current owner and the one before', () => {
    const list = [stint(), stint({ id: 2, owner: 'Amir', assignedOn: day(10), endedOn: null })];
    const users = usersOf(machine(), list);
    expect(users.current).toMatchObject({ name: 'Amir', since: day(10) });
    expect(users.previous).toEqual({ name: 'Farid', from: day(3), to: day(10) });
  });

  it('reads None in the stash, and the last holder becomes previous', () => {
    const users = usersOf(machine({ status: 'Spare', owner: 'Amir' }), [stint({ owner: 'Amir' })]);
    expect(users.current).toBeNull();
    expect(users.noneReason).toBe('In the IT Stash');
    expect(users.previous.name).toBe('Amir');
  });

  it('has no previous user when nobody else ever had it', () => {
    const users = usersOf(machine(), []);
    expect(users.current).toMatchObject({ name: 'Amir', sinceApprox: true });
    expect(users.previous).toBeNull();
  });

  it('reads None for a machine in use with no owner', () => {
    expect(usersOf(machine({ owner: '' }), []).noneReason).toBe('Not assigned to anyone');
  });

  it('skips an earlier stint of the same person', () => {
    const list = [stint({ owner: 'amir ' }), stint({ id: 2, owner: 'Amir', assignedOn: day(10), endedOn: null })];
    expect(usersOf(machine(), list).previous).toBeNull();
  });
});
