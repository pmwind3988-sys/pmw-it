import { describe, it, expect } from 'vitest';
import {
  regionOf, regionSummary, shareOf, pickRegion, regionNamedAfter, typeLine, transferChoices, ALL_REGIONS,
} from './regions.js';

const pc = (over) => ({ id: Math.random(), location: 'F1', department: 'QC', deviceType: 'Laptop', status: null, ...over });

describe('regionOf', () => {
  it('puts WINABUMI in Winabumi and every other site, or none, in Perak', () => {
    expect(regionOf('WINABUMI')).toBe('Winabumi');
    expect(regionOf('winabumi')).toBe('Winabumi');
    expect(regionOf('HQ OFFICE')).toBe('Perak');
    expect(regionOf('A SITE NOBODY HAS SEEN')).toBe('Perak');
    expect(regionOf(null)).toBe('Perak');
  });
});

describe('regionSummary', () => {
  const devices = [
    pc({ location: 'F1' }), pc({ location: 'F1', deviceType: 'Desktop' }), pc({ location: 'HQ OFFICE' }),
    pc({ location: 'WINABUMI' }),
    pc({ location: '' }),
    pc({ status: 'Spare', location: '' }), pc({ status: 'Spare', location: 'F3' }),
    pc({ status: 'Spare', location: 'WINABUMI' }),
    pc({ status: 'Retired' }),
  ];
  const s = regionSummary(devices);
  const [perak, winabumi] = s.regions;

  it('counts every stash and no location in the total, and never retired', () => {
    // Perak 3 sites + 2 spares, Winabumi 1 + 1 spare, 1 with no location; the retired one is left out.
    expect(s.total).toBe(8);
    expect(s.stash).toBe(3);
    expect(s.noLocation).toBe(1);
    expect(s.retired).toBe(1);
  });

  it('gives each region its own stash, by the spare machine\'s location', () => {
    expect(perak.stash).toBe(2);
    expect(winabumi.stash).toBe(1);
    expect(perak.count).toBe(5);
    expect(winabumi.count).toBe(2);
  });

  it('splits the sites by region, with each region\'s own figures', () => {
    expect(perak.machines).toBe(3);
    expect(perak.sites.map((t) => t.code)).toEqual(['F1', 'HQ OFFICE']);
    expect(perak.laptops).toBe(4); // 2 at the sites + 2 in its stash
    expect(perak.desktops).toBe(1);
    expect(winabumi.machines).toBe(1);
  });

  it('counts laptops and PCs at every level, the stash included', () => {
    // Perak: F1 laptop + desktop, HQ laptop, 2 spare laptops. Winabumi: 1 + 1 spare.
    expect(perak.laptops).toBe(4);
    expect(perak.desktops).toBe(1);
    expect(perak.stashTypes).toEqual({ laptops: 2, desktops: 0, other: 0 });
    expect(winabumi.laptops).toBe(2);
    expect(s.totalTypes).toEqual({ laptops: 7, desktops: 1, other: 0 });
  });

  it('keeps a region with no machines, at zero', () => {
    const only = regionSummary([pc({ location: 'F1' })]);
    expect(only.regions.find((r) => r.name === 'Winabumi').count).toBe(0);
  });
});

describe('typeLine', () => {
  it('says laptops and PCs, and anything unknown only when there is some', () => {
    expect(typeLine({ laptops: 33, desktops: 8 })).toBe('33 laptops · 8 PCs');
    expect(typeLine({ laptops: 1, desktops: 1, other: 2 })).toBe('1 laptop · 1 PC · 2 not known');
    expect(typeLine()).toBe('0 laptops · 0 PCs');
  });
});

describe('regionNamedAfter', () => {
  it('folds a site named like its region into the region', () => {
    expect(regionNamedAfter('WINABUMI')).toBe('Winabumi');
    expect(regionNamedAfter('winabumi')).toBe('Winabumi');
    expect(regionNamedAfter('F1')).toBeNull();
    expect(regionNamedAfter('')).toBeNull();
  });
});

describe('shareOf and pickRegion', () => {
  it('rounds a share and never divides by zero', () => {
    expect(shareOf(41, 137)).toBe(30);
    expect(shareOf(3, 0)).toBe(0);
  });

  it('reads the region from the address, or all of them', () => {
    expect(pickRegion('perak')).toBe('Perak');
    expect(pickRegion('Winabumi')).toBe('Winabumi');
    expect(pickRegion('')).toBe(ALL_REGIONS);
    expect(pickRegion('Mars')).toBe(ALL_REGIONS);
  });
});

describe('transferChoices', () => {
  const devices = [
    pc({ location: 'F1', department: 'QC' }), pc({ location: 'F1', department: 'QC' }), pc({ location: 'F1', department: 'Store' }),
    pc({ location: 'HQ OFFICE', department: 'HR' }),
    pc({ location: 'WINABUMI', department: 'Production' }),
  ];
  const [perak, winabumi] = transferChoices(devices);

  it('lists each region\'s sites, busiest first, with their departments', () => {
    expect(perak.fixedSite).toBeNull();
    expect(perak.sites.map((s) => s.code)).toEqual(['F1', 'HQ OFFICE']);
    expect(perak.sites[0].departments).toEqual(['QC', 'Store']);
  });

  it('fixes Winabumi to its one site, even before any machine is there', () => {
    expect(winabumi.fixedSite).toBe('WINABUMI');
    expect(winabumi.sites[0].departments).toEqual(['Production']);
    const empty = transferChoices([pc({ location: 'F1' })])[1];
    expect(empty.sites.map((s) => s.code)).toEqual(['WINABUMI']);
  });
});
