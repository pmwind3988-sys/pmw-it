import { describe, it, expect } from 'vitest';
import {
  normaliseGroups, holds, overlapsOf, groupView, cleanMember,
} from './groups.js';

const pc = (location, department, over = {}) => ({
  id: Math.random(), location, department, deviceType: 'Laptop', status: null, ...over,
});

// Perak: KL 2, PML 3, F1 1 (QC). Winabumi: KL dept 2, Production 1. One spare in each region, one with no location, one retired.
const DEVICES = [
  pc('KL', 'PML'), pc('KL', 'PML', { deviceType: 'Desktop' }),
  pc('PML', 'PML'), pc('PML', 'PML'), pc('PML', 'QC'),
  pc('F1', 'QC'),
  pc('WINABUMI', 'KL'), pc('WINABUMI', 'KL'), pc('WINABUMI', 'Production'),
  pc('F3', null, { status: 'Spare' }), pc('WINABUMI', null, { status: 'Spare' }),
  pc('', 'HR'),
  pc('F1', 'QC', { status: 'Retired' }),
];
const KL = { name: 'KL', members: [{ region: 'Perak', location: 'KL' }, { region: 'Winabumi', location: 'WINABUMI', department: 'KL' }] };
const PML = { name: 'PML', members: [{ location: 'pml' }] };

describe('normaliseGroups', () => {
  it('reads saved JSON, fills in a piece\'s region from its site, drops repeats and unnamed groups', () => {
    const groups = normaliseGroups(JSON.stringify([PML, { ...KL, members: [...KL.members, { region: 'perak', location: 'kl' }] }, { name: ' ' }]));
    expect(groups.map((g) => g.name)).toEqual(['PML', 'KL']);
    expect(groups[0].members).toEqual([{ region: 'Perak', location: 'PML', department: '' }]);
    expect(groups[1].members).toHaveLength(2);
  });

  it('never gives a region piece a department', () => {
    expect(cleanMember({ region: 'Perak', department: 'QC' })).toEqual({ region: 'Perak', location: '', department: '' });
  });
});

describe('holds', () => {
  it('a region holds its sites, a site its departments, a department only itself', () => {
    expect(holds({ region: 'Perak' }, { region: 'Perak', location: 'F1', department: 'QC' })).toBe(true);
    expect(holds({ region: 'Perak', location: 'F1' }, { region: 'Perak', location: 'F1', department: 'QC' })).toBe(true);
    expect(holds({ region: 'Perak', location: 'F1', department: 'qc' }, { region: 'Perak', location: 'F1', department: 'QC' })).toBe(true);
    expect(holds({ region: 'Perak', location: 'F1', department: 'QC' }, { region: 'Perak', location: 'F1' })).toBe(false);
    expect(holds({ region: 'Winabumi' }, { region: 'Perak', location: 'KL' })).toBe(false);
  });
});

describe('groupView', () => {
  const view = groupView(DEVICES, [KL, PML]);

  it('mixes pieces from both regions into one group', () => {
    const [kl] = view.groups;
    expect(kl.rows.map((r) => [r.name, r.count])).toEqual([['Perak › KL', 2], ['Winabumi › KL', 2]]);
    expect(kl.count).toBe(4);
    expect(kl.laptops).toBe(3);
    expect(kl.desktops).toBe(1);
  });

  it('puts everything no group holds in the rest, stashes and no location included, so the totals agree', () => {
    expect(view.rest.rows.map((r) => [r.name, r.count]).sort()).toEqual([['Perak › F1', 1], ['Winabumi', 1]]);
    expect(view.rest.stash.map((s) => [s.region, s.count])).toEqual([['Perak', 1], ['Winabumi', 1]]);
    expect(view.rest.noLocation.count).toBe(1);
    const counted = view.groups.reduce((s, g) => s + g.count, 0) + view.rest.count;
    // 13 machines, 1 retired: 12, the same total the Regions view reaches.
    expect(view.total).toBe(12);
    expect(counted).toBe(12);
  });

  it('counts a machine once, in the first group that holds it, and names the overlap', () => {
    const everythingPerak = { name: 'All Perak', members: [{ region: 'Perak' }] };
    const overlapping = groupView(DEVICES, [KL, everythingPerak]);
    expect(overlapping.groups[0].count).toBe(4);
    // Perak minus the KL site the first group already took: PML 3 + F1 1.
    expect(overlapping.groups[1].count).toBe(4);
    expect(overlapping.overlaps).toEqual([{ group: 'All Perak', member: { region: 'Perak', location: '', department: '' }, countsIn: 'KL' }]);
  });

  it('adds an estimate to the group whose piece holds it, or to the rest', () => {
    const estimates = [
      { region: 'Winabumi', location: 'WINABUMI', department: 'KL', label: 'Company Z', laptops: 12, desktops: 0 },
      { region: 'Perak', location: 'F1', department: '', label: '', laptops: 2, desktops: 0 },
    ];
    const withEst = groupView(DEVICES, [KL, PML], estimates);
    expect(withEst.groups[0].rows[1].estimates).toHaveLength(1);
    expect(withEst.rest.rows.find((r) => r.name === 'Perak › F1').estimates).toHaveLength(1);
  });

  it('has nothing to say about overlaps when there are none', () => {
    expect(overlapsOf(normaliseGroups([KL, PML]))).toEqual([]);
  });
});
