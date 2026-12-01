import { describe, it, expect } from 'vitest';
import { buildGroupExport, piecesCsv, EVERYTHING_ELSE } from './groupExport.js';

const pc = (computerName, location, department, over = {}) => ({
  id: computerName, computerName, location, department, deviceType: 'Laptop', status: null, owner: 'Owner', ...over,
});
const DEVICES = [
  pc('KL-B', 'KL', 'PML'), pc('KL-A', 'KL', 'PML', { deviceType: 'Desktop' }),
  pc('WB-1', 'WINABUMI', 'KL'), pc('WB-2', 'WINABUMI', 'Production'),
  pc('F1-1', 'F1', 'QC'), pc('F1-2', 'F1', 'Admin'),
  pc('SPARE', 'F3', null, { status: 'Spare' }),
  pc('OLD', 'F1', 'QC', { status: 'Retired' }),
];
// KL first, as IT set it up: then Winabumi is Winabumi minus its KL department.
const GROUPS = [
  { name: 'KL', members: [{ region: 'Perak', location: 'KL' }, { region: 'Winabumi', location: 'WINABUMI', department: 'KL' }] },
  { name: 'Winabumi', members: [{ region: 'Winabumi' }] },
];
const ESTIMATES = [{ region: 'Perak', location: 'KL', department: '', label: 'Company Z', laptops: 5, desktops: 0, note: '=SUM(A1)' }];
const out = buildGroupExport(DEVICES, GROUPS, ESTIMATES, { now: 0 });

describe('buildGroupExport', () => {
  it('lists groups largest first, Everything else last, and the totals agree', () => {
    expect(out.summary.map((s) => [s.group, s.total])).toEqual([['KL', 8], ['Winabumi', 1], [EVERYTHING_ELSE, 3]]);
    expect(out.summary.at(-1).group).toBe(EVERYTHING_ELSE);
    // 6 machines in use + 1 spare, retired left out; plus 5 estimated.
    expect(out.total).toBe(7);
    expect(out.summary.reduce((s, r) => s + r.total, 0)).toBe(12);
    expect(out.summary.reduce((s, r) => s + r.share, 0)).toBeCloseTo(1);
  });

  it('puts each group\'s pieces under it, largest first, with what kind of piece each is', () => {
    const kl = out.pieces.filter((p) => p.group === 'KL');
    expect(kl.map((p) => [p.piece, p.kind, p.machines, p.estimated])).toEqual([
      ['Perak › KL', 'Whole site', 2, 5],
      ['Winabumi › KL', 'Department', 1, 0],
    ]);
    expect(kl[0].estimateLabels).toBe('Company Z 5');
  });

  it('keeps every IT Stash in Everything else', () => {
    expect(out.pieces.find((p) => p.kind === 'IT Stash')).toMatchObject({ group: EVERYTHING_ELSE, region: 'Perak', machines: 1 });
  });

  it('lists every machine under its group and piece, sorted by department then computer, laptops and PCs named', () => {
    const kl = out.machines.filter((m) => m.group === 'KL');
    expect(kl.map((m) => [m.computer, m.type])).toEqual([['KL-A', 'PC'], ['KL-B', 'Laptop'], ['WB-1', 'Laptop']]);
    expect(out.machines.some((m) => m.computer === 'OLD')).toBe(false);
  });

  it('lists each estimate with the group it counts in', () => {
    expect(out.estimates).toEqual([expect.objectContaining({ group: 'KL', label: 'Company Z', addedTo: 'Perak › KL', total: 5 })]);
  });
});

describe('piecesCsv', () => {
  it('writes a header and one safe line per piece, readable as UTF-8 in Excel', () => {
    const csv = piecesCsv(buildGroupExport(DEVICES, [{ name: '=Danger, "quoted"', members: [{ region: 'Perak', location: 'F1' }] }]));
    expect(csv.startsWith('﻿Group,Piece,Kind')).toBe(true);
    expect(csv).toContain(`"'=Danger, ""quoted"""`);
    expect(csv.split('\r\n').length).toBeGreaterThan(2);
  });
});
