import { describe, it, expect } from 'vitest';
import { EMPLOYEE_STATUS as S, joinEmployees, mapColumns, planEmployeeNo, toPerson } from './employeeDirectory.js';
import { applyFilters } from '../deviceFilters.js';
import { findMatches } from '../finder.js';

const columns = {
  email: 'PersonEmail', name: 'PersonName', employeeNo: 'EmployeeId', isActive: 'IsActive', source: 'Source', confirmed: 'Confirmed',
};
const person = (id, email, employeeNo, over = {}) => ({
  id, email, name: `Person ${id}`, employeeNo, isActive: true, ...over,
});
const people = [person(1, 'carmen@x.com', 'PC 069'), person(2, 'aisyah@x.com', ''), person(3, '', 'PC 100')];
const of = (detectedEmail, list = people) => joinEmployees([{ id: 9, owner: 'Person 1', detectedEmail }], list)[0];

describe('mapColumns', () => {
  it('finds columns however they were spelled', () => {
    const map = mapColumns([
      { Title: 'Employee ID', InternalName: 'Employee_x0020_ID', EntityPropertyName: 'Employee_x0020_ID' },
      { Title: 'PersonEmail', InternalName: 'PersonEmail' },
    ]);
    expect(map.employeeNo).toBe('Employee_x0020_ID');
    expect(map.email).toBe('PersonEmail');
    expect(map.confirmed).toBeNull();
  });
  it('reads a blank IsActive as active', () => {
    expect(toPerson({ Id: 1, IsActive: null }, columns).isActive).toBe(true);
    expect(toPerson({ Id: 1, IsActive: false }, columns).isActive).toBe(false);
  });
});

describe('joinEmployees', () => {
  it('matches on the email, whatever its capitals', () => {
    expect(of('Carmen@X.com')).toMatchObject({ employeeNo: 'PC 069', hrName: 'Person 1', employeeStatus: S.found });
  });
  it('never falls back to the name', () => {
    expect(of('other@x.com')).toMatchObject({ employeeNo: null, employeeStatus: S.missing });
    expect(of(null)).toMatchObject({ employeeNo: null, employeeStatus: S.noEmail });
  });
  it('says HR was not read, never "Not in HR", when the list did not open', () => {
    expect(of('carmen@x.com', null).employeeStatus).toBe(S.unread);
  });
  it('shows no number when HR holds two different ones', () => {
    const twice = [...people, person(4, 'carmen@x.com', 'PC 070')];
    expect(of('carmen@x.com', twice)).toMatchObject({ employeeNo: null, employeeStatus: S.several });
  });
  it('marks somebody HR switched off', () => {
    expect(of('carmen@x.com', [person(1, 'carmen@x.com', '1', { isActive: false })]).hrInactive).toBe(true);
  });
});

describe('planEmployeeNo', () => {
  const plan = (over) => planEmployeeNo({
    people, columns, email: 'carmen@x.com', name: 'Carmen', employeeNo: 'PC 096', expected: 'PC 069', ...over,
  });
  it('changes the number and nothing else', () => {
    expect(plan()).toEqual({ action: 'update', id: 1, body: { EmployeeId: 'PC 096' } });
  });
  it('removes by blanking, never by deleting the person', () => {
    expect(plan({ employeeNo: '' })).toEqual({ action: 'update', id: 1, body: { EmployeeId: '' } });
  });
  it('refuses a number somebody else has, spaces and capitals aside', () => {
    expect(plan({ employeeNo: 'pc100' }).error).toMatch(/already belongs to Person 3/);
  });
  it('refuses when HR changed it since the page loaded', () => {
    expect(plan({ expected: 'PC 001' }).error).toMatch(/now PC 069/);
  });
  it('refuses an email HR lists twice', () => {
    expect(plan({ people: [...people, person(4, 'carmen@x.com', '')] }).error).toMatch(/more than once/);
  });
  it('adds a new person as waiting for HR’s review', () => {
    expect(plan({ email: 'new@x.com', name: 'New', employeeNo: '7', expected: '' })).toEqual({
      action: 'create',
      body: {
        Title: 'New', PersonEmail: 'new@x.com', PersonName: 'New', EmployeeId: '7', IsActive: true, Source: 'auto', Confirmed: false,
      },
    });
    expect(plan({ email: 'new@x.com', expected: '', columns: { ...columns, confirmed: null } }).error).toMatch(/Ask HR/);
  });
  it('writes nothing when nothing changed', () => {
    expect(plan({ employeeNo: 'PC 069' })).toEqual({ action: 'none' });
    expect(plan({ email: 'new@x.com', employeeNo: '', expected: '' })).toEqual({ action: 'none' });
  });
});

describe('searching', () => {
  const devices = joinEmployees([
    { id: 1, computerName: 'PC-A', detectedEmail: 'carmen@x.com' }, { id: 2, computerName: 'PC-B', detectedEmail: 'aisyah@x.com' },
  ], people);
  it.each(['pc069', 'PC 069', 'carmen@x'])('finds the machine by %s in both searches', (q) => {
    expect(applyFilters(devices, { q }).map((d) => d.id)).toEqual([1]);
    expect(findMatches(devices, q).map((m) => m.device.id)).toEqual([1]);
  });
  it('filters on what HR said', () => {
    expect(applyFilters(devices, { employee: S.blank }).map((d) => d.id)).toEqual([2]);
  });
});
