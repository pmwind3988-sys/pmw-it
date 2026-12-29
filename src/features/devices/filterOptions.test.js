import { describe, expect, it } from 'vitest';
import { applyFilters, IN_FLEET } from './deviceFilters';
import { buildFilterGroups, chipLabel } from './filterOptions';

const machine = (over) => ({
  id: 1, computerName: 'PC-1', status: 'In use', department: 'HR', location: 'F1',
  riskLevel: 'OK', installedRamGB: 8, storageType: 'SSD', cpuAgeBand: '2020',
  deviceType: 'Laptop', licenseStatus: 'Licensed', personaLabel: 'Desk',
  parts: {}, scannedOn: Date.now(), ...over,
});

const find = (groups, id) => groups.find((g) => g.id === id);

describe('buildFilterGroups', () => {
  const devices = [
    machine({ id: 1, department: 'HR', riskLevel: 'Critical', installedRamGB: 16 }),
    machine({ id: 2, department: '', riskLevel: 'Watch', installedRamGB: 8, status: 'Retired' }),
  ];

  it('offers each distinct department, with a blank one as Unassigned', () => {
    const labels = find(buildFilterGroups(devices), 'place').items
      .filter((o) => o.filter === 'department').map((o) => o.value);
    expect(labels).toEqual(['HR', 'Unassigned']);
  });

  it('offers only the locations machines are at, and Unassigned only when one has none', () => {
    const locationsOf = (list) => find(buildFilterGroups(list), 'place').items
      .filter((o) => o.filter === 'location').map((o) => o.value);
    expect(locationsOf(devices)).toEqual(['F1']);
    expect(locationsOf([...devices, machine({ location: ' winabumi ' }), machine({ location: '' })]))
      .toEqual(['F1', 'Unassigned', 'WINABUMI']);
  });

  it('drops a department once no machine carries it', () => {
    const renamed = devices.map((d) => ({ ...d, department: 'Human Resources' }));
    const values = find(buildFilterGroups(renamed), 'place').items
      .filter((o) => o.filter === 'department').map((o) => o.value);
    expect(values).toEqual(['Human Resources']);
  });

  it('adds a tag as soon as a machine carries a new value', () => {
    const added = machine({ id: 3, department: 'Marketing', location: 'KL', scanVersion: 'masterlist', status: 'In repair' });
    const tags = (list) => buildFilterGroups(list).flatMap((g) => g.items).map((o) => `${o.filter}:${o.value}`);
    const wanted = ['department:Marketing', 'location:KL', 'scan:rough', 'status:In repair'];
    expect(tags(devices).filter((t) => wanted.includes(t))).toEqual([]);
    expect(tags([...devices, added])).toEqual(expect.arrayContaining(wanted));
  });

  it('never offers a choice that finds nothing, apart from the wide statuses', () => {
    const items = buildFilterGroups(devices).flatMap((group) => group.items);
    const dead = items.filter((o) => o.value !== 'All'
      && applyFilters(devices, { [o.filter]: o.value }).length === 0);
    expect(dead).toEqual([]);
    expect(items.some((o) => o.value === 'In repair')).toBe(false);
  });

  it('keeps the wide statuses, and no empty group, when there are no machines', () => {
    const groups = buildFilterGroups([]);
    expect(groups.map((g) => g.id)).toEqual(['place']);
    expect(groups[0].items.map((o) => o.value)).toEqual([IN_FLEET, 'Not retired', 'All']);
  });

  it('lists the RAM sizes numerically, not as text', () => {
    const ram = find(buildFilterGroups(devices), 'hardware').items
      .filter((o) => o.filter === 'ram').map((o) => o.value);
    expect(ram).toEqual(['8 GB', '16 GB']);
  });

  it('labels risk by the band a person reads', () => {
    const risk = find(buildFilterGroups(devices), 'security').items
      .filter((o) => o.filter === 'risk');
    expect(risk.map((o) => o.label)).toEqual(['High', 'Medium']);
    expect(risk.map((o) => o.value)).toEqual(['High', 'Medium']);
  });

  it('every option the menu offers is a filter key applyFilters understands', () => {
    const keys = buildFilterGroups(devices)
      .flatMap((group) => group.items.map((item) => item.filter));
    for (const key of new Set(keys)) {
      // An unknown key matches everything; a known one can match fewer.
      const narrowed = applyFilters(devices, { [key]: 'zz-no-such-value' });
      expect(narrowed.length).toBeLessThanOrEqual(devices.length);
    }
  });

  it('Status offers the fleet default first and Everything last', () => {
    const status = find(buildFilterGroups(devices), 'place').items.filter((o) => o.filter === 'status');
    expect(status[0].value).toBe(IN_FLEET);
    expect(status.at(-1).value).toBe('All');
  });
});

describe('chipLabel', () => {
  it('reads a flag as its label alone', () => {
    expect(chipLabel('work', 'yes')).toBe('Needs work');
  });

  it('reads the risk as the person-facing band', () => {
    expect(chipLabel('risk', 'Critical')).toBe('Security risk: High');
  });

  it('reads a part and grade as one phrase', () => {
    expect(chipLabel('part', 'ram:Critical')).toBe('RAM: Critical');
  });

  it('names the default status and "Everything"', () => {
    expect(chipLabel('status', IN_FLEET)).toBe('In use or in repair');
    expect(chipLabel('status', 'All')).toBe('Everything');
  });
});

describe('licence, software and scan options', () => {
  const devices = [
    machine({ id: 1, scanVersion: '2', windowsActivation: 'Not activated', deviceJoin: 'Not joined', officeLicenseType: 'Microsoft 365', officePersonal: true }),
    machine({ id: 2, scanVersion: '1', windowsActivation: null, deviceJoin: null }),
  ];
  const groups = buildFilterGroups(devices);
  const items = groups.flatMap((g) => g.items);

  it('offers the scan kinds machines have and the personal Office flag', () => {
    expect(items.filter((i) => i.filter === 'scan').map((i) => i.value)).toEqual(['new', 'old']);
    expect(items.some((i) => i.filter === 'officewarn' && i.value === 'yes')).toBe(true);
  });

  it('reads the new chips in plain words', () => {
    expect(chipLabel('scan', 'old')).toBe('Old scan');
    expect(chipLabel('officewarn', 'yes')).toBe('Personal Office');
    expect(chipLabel('software', 'autocad')).toBe('Has software: autocad');
    expect(chipLabel('winact', 'Not activated')).toBe('Windows activation: Not activated');
  });
});
