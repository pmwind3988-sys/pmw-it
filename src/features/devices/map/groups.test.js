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
    expect(overlapping.overlaps).toEqual([{
      group: 'All Perak',
      member: { region: 'Perak', location: '', department: '' },
      kind: 'part',
      minus: [{ member: { region: 'Perak', location: 'KL', department: '' }, group: 'KL' }],
    }]);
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

describe('overlapsOf: part taken, or all taken', () => {
  // The user's own setup: KL from both regions, then Sarawak, then Winabumi as "the rest of Winabumi".
  const groups = normaliseGroups([
    KL,
    { name: 'Winabumi (Sarawak)', members: [{ region: 'Winabumi', location: 'WINABUMI', department: 'Sarawak' }] },
    { name: 'Winabumi', members: [{ region: 'Winabumi' }] },
    { name: 'Again', members: [{ region: 'Perak', location: 'KL' }] },
  ]);
  const found = overlapsOf(groups);

  it('says a whole region after KL and Sarawak is the region MINUS those two, not lost', () => {
    const winabumi = found.find((o) => o.group === 'Winabumi');
    expect(winabumi.kind).toBe('part');
    expect(winabumi.minus.map((m) => m.group)).toEqual(['KL', 'Winabumi (Sarawak)']);
  });

  it('warns when a whole piece is already in an earlier group', () => {
    expect(found.find((o) => o.group === 'Again')).toMatchObject({ kind: 'all', countsIn: 'KL' });
  });

  it('counts the rest of the region in the later group', () => {
    const devices = [...DEVICES, pc('WINABUMI', 'Sarawak')];
    const view = groupView(devices, groups);
    const winabumi = view.groups.find((g) => g.name === 'Winabumi');
    // Winabumi holds KL 2, Production 1, Sarawak 1: KL and Sarawak are taken earlier, Production is left.
    expect(winabumi.count).toBe(1);
  });
});

describe('estimate-label pieces', () => {
  const estimates = [
    { region: 'Winabumi', location: 'WINABUMI', department: 'Sarawak', label: 'Company Z', laptops: 12, desktops: 0 },
    { region: 'Perak', location: 'F1', department: '', label: 'company z', laptops: 3, desktops: 0 },
    { region: 'Perak', location: 'F1', department: '', label: '', laptops: 2, desktops: 0 },
  ];

  it('keeps a label piece apart from place pieces and names it as estimates', () => {
    const [g] = normaliseGroups([{ name: 'Company Z', members: [{ label: ' Company Z ' }, { label: 'company z' }] }]);
    expect(g.members).toEqual([{ label: 'Company Z' }]);
  });

  it('gathers every estimate with that label, from any place, and no machine', () => {
    const view = groupView(DEVICES, [{ name: 'Company Z', members: [{ label: 'Company Z' }] }], estimates);
    const [z] = view.groups;
    expect(z.count).toBe(0);
    expect(z.estimates.map((e) => e.laptops)).toEqual([12, 3]);
    expect(z.rows[0].name).toBe('Company Z (estimates)');
    // The unlabelled one stays where it was added, in the rest.
    expect(view.rest.rows.find((r) => r.name === 'Perak › F1').estimates).toHaveLength(1);
  });

  it('counts an estimate once, and names a label piece that comes too late to get it', () => {
    const view = groupView(DEVICES, [
      { name: 'F1', members: [{ region: 'Perak', location: 'F1' }] },
      { name: 'Company Z', members: [{ label: 'Company Z' }] },
    ], estimates);
    expect(view.groups[1].estimates.map((e) => e.laptops)).toEqual([12]);
    expect(view.overlaps).toContainEqual({ group: 'Company Z', member: { label: 'Company Z' }, kind: 'estimate', countsIn: 'F1' });
  });
});

describe('stash estimates in groups', () => {
  const estimates = [
    { region: 'Perak', place: 'stash', label: 'Old laptops', laptops: 6, desktops: 0 },
    { region: 'Winabumi', place: 'stash', label: '', laptops: 2, desktops: 0 },
  ];

  it('stay with their stash in the rest, even when a whole-region group exists', () => {
    const view = groupView(DEVICES, [{ name: 'All Perak', members: [{ region: 'Perak' }] }], estimates);
    expect(view.groups[0].estimates).toEqual([]);
    expect(view.rest.stash.find((s) => s.region === 'Perak').estimates).toHaveLength(1);
    expect(view.rest.stash.find((s) => s.region === 'Winabumi').estimates).toHaveLength(1);
  });

  it('go to a group that names their label', () => {
    const view = groupView(DEVICES, [{ name: 'Old kit', members: [{ label: 'Old laptops' }] }], estimates);
    expect(view.groups[0].estimates).toHaveLength(1);
    expect(view.rest.stash.find((s) => s.region === 'Perak').estimates).toEqual([]);
  });
});
