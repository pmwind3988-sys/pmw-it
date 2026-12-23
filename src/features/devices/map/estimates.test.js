import { describe, it, expect } from 'vitest';
import {
  layerKey, layerLabel, estimatesOn, estimatedAt, namesWithEstimates, estimateTag, estimateBreakdown, estimateKey, cleanCount,
} from './estimates.js';

const est = (region, location, department, laptops, desktops = 0, label = '') => ({ region, location, department, laptops, desktops, label });
const ESTIMATES = [
  est('Winabumi', 'WINABUMI', 'Production', 4, 1),
  est('Winabumi', 'WINABUMI', 'Store', 2),
  est('Winabumi', '', '', 3),
  est('Perak', 'F1', '', 0, 2),
  est('Perak', 'F1', 'QC', 1),
  est('Winabumi', 'WINABUMI', 'Sarawak', 12, 0, 'Company Z'),
  est('Winabumi', 'WINABUMI', 'Sarawak', 2, 1, 'Contractors'),
];

describe('layerKey and layerLabel', () => {
  it('keys a layer the same whatever its case or spacing', () => {
    expect(layerKey({ region: 'Winabumi', location: ' winabumi ', department: 'production' }))
      .toBe(layerKey({ region: 'winabumi', location: 'WINABUMI', department: 'Production' }));
  });

  it('names a layer for people, leaving out a site named like its region when asked', () => {
    expect(layerLabel({ region: 'Perak', location: 'f1', department: 'QC' })).toBe('Perak › F1 › QC');
    expect(layerLabel({ region: 'Winabumi', location: 'WINABUMI', department: 'Store' }, { hideLocation: true })).toBe('Winabumi › Store');
  });
});

describe('estimatedAt', () => {
  it('adds everything at a layer and below it', () => {
    expect(estimatedAt(ESTIMATES, { region: 'Winabumi' })).toMatchObject({ laptops: 23, desktops: 2, count: 25 });
    expect(estimatedAt(ESTIMATES, { region: 'Winabumi', location: 'WINABUMI' })).toMatchObject({ laptops: 20, desktops: 2, count: 22 });
    expect(estimatedAt(ESTIMATES, { region: 'Perak', location: 'F1' })).toMatchObject({ laptops: 1, desktops: 2, count: 3 });
    expect(estimatedAt(ESTIMATES, { region: 'Perak', location: 'F1', department: 'qc' }).count).toBe(1);
  });

  it('adds every region together for the whole company, and nothing where none is set', () => {
    expect(estimatedAt(ESTIMATES, {}).count).toBe(28);
    expect(estimatedAt(ESTIMATES, { region: 'Perak', location: 'HQ OFFICE' }).count).toBe(0);
  });
});

describe('estimatesOn', () => {
  it('lists every labelled estimate set on exactly this layer, largest first, not one set below it', () => {
    const sarawak = estimatesOn(ESTIMATES, { region: 'Winabumi', location: 'WINABUMI', department: 'sarawak' });
    expect(sarawak.map((e) => e.label)).toEqual(['Company Z', 'Contractors']);
    expect(estimatesOn(ESTIMATES, { region: 'Perak' })).toEqual([]);
  });

  it('tells two estimates on one layer apart by their label', () => {
    const [a, b] = estimatesOn(ESTIMATES, { region: 'Winabumi', location: 'WINABUMI', department: 'Sarawak' });
    expect(estimateKey(a)).not.toBe(estimateKey(b));
  });
});

describe('estimateBreakdown', () => {
  it('says what an estimate is made of, by label, largest first', () => {
    const sarawak = estimatedAt(ESTIMATES, { region: 'Winabumi', location: 'WINABUMI', department: 'Sarawak' });
    expect(sarawak.count).toBe(15);
    expect(estimateBreakdown(sarawak)).toBe('Company Z 12 · Contractors 3');
    expect(estimateBreakdown(estimatedAt(ESTIMATES, { region: 'Perak', location: 'F1' }))).toBe('3');
    // Labelled parts first, then the unlabelled ones as a bare number.
    expect(estimatedAt(ESTIMATES, { region: 'Winabumi' }).labels).toEqual([{ label: 'Company Z', count: 12 }, { label: 'Contractors', count: 3 }, { label: '', count: 10 }]);
  });
});

describe('namesWithEstimates', () => {
  it('adds a department with an estimate but no machine yet, once', () => {
    const extra = namesWithEstimates(
      ['Production', 'QAC'], ESTIMATES,
      (l) => l.region === 'Winabumi' && l.location === 'WINABUMI' && Boolean(l.department),
      (l) => l.department,
    );
    expect(extra).toEqual(['Store', 'Sarawak']);
  });
});

describe('estimateTag and cleanCount', () => {
  it('tags a count only when something is estimated', () => {
    expect(estimateTag({ count: 5 })).toBe('+5 est.');
    expect(estimateTag({ count: 0 })).toBe('');
  });

  it('keeps whole positive numbers only', () => {
    expect(cleanCount('12')).toBe(12);
    expect(cleanCount(2.7)).toBe(2);
    expect(cleanCount(-3)).toBe(0);
    expect(cleanCount('abc')).toBe(0);
  });
});

describe('estimates on an IT Stash', () => {
  const withStash = [
    { region: 'Perak', place: 'stash', label: 'Old laptops', laptops: 6, desktops: 1 },
    { region: 'Perak', location: 'F1', department: '', label: '', laptops: 2, desktops: 0 },
  ];

  it('counts in its stash and its region, never in a site', () => {
    expect(estimatedAt(withStash, { region: 'Perak', place: 'stash' }).count).toBe(7);
    expect(estimatedAt(withStash, { region: 'Perak' }).count).toBe(9);
    expect(estimatedAt(withStash, { region: 'Perak', location: 'F1' }).count).toBe(2);
    expect(estimatedAt(withStash, { region: 'Winabumi', place: 'stash' }).count).toBe(0);
  });

  it('is its own layer, named for people, and keeps older keys unchanged', () => {
    expect(layerLabel({ region: 'Perak', place: 'stash' })).toBe('Perak › IT Stash');
    expect(layerKey({ region: 'Perak', place: 'stash' })).toBe('perak|||stash');
    expect(layerKey({ region: 'Perak', location: 'F1' })).toBe('perak|f1|');
    expect(estimatesOn(withStash, { region: 'perak', place: 'stash' }).map((e) => e.label)).toEqual(['Old laptops']);
  });
});
