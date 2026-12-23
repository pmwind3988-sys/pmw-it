import { describe, it, expect } from 'vitest';
import { planEstimateSave, toEstimateItem, fromEstimateItem } from './estimatesStore.js';

const saved = [
  { id: 1, region: 'Winabumi', location: 'WINABUMI', department: 'Sarawak', label: 'Company Z', laptops: 12, desktops: 0 },
  { id: 2, region: 'Winabumi', location: 'WINABUMI', department: 'Sarawak', label: '', laptops: 3, desktops: 0 },
];
const sarawak = { region: 'Winabumi', location: 'winabumi', department: 'sarawak' };

describe('planEstimateSave', () => {
  it('adds a new label on a layer as a new row', () => {
    expect(planEstimateSave({ ...sarawak, label: 'Contractors', laptops: 2 }, saved)).toEqual({ action: 'insert' });
  });

  it('updates the one with the same layer and label, whatever the case', () => {
    expect(planEstimateSave({ ...sarawak, label: 'company z', laptops: 14 }, saved)).toEqual({ action: 'update', id: 1 });
  });

  it('removes one set to zero, and refuses an empty new one', () => {
    expect(planEstimateSave({ ...sarawak, label: 'Company Z', laptops: 0, desktops: 0 }, saved)).toEqual({ action: 'delete', id: 1 });
    expect(planEstimateSave({ ...sarawak, label: 'New', laptops: 0 }, saved).refusal).toMatch(/how many/);
  });

  it('renames one by its id, but not onto another label already there', () => {
    expect(planEstimateSave({ id: 1, ...sarawak, label: 'Company Y', laptops: 12 }, saved)).toEqual({ action: 'update', id: 1 });
    expect(planEstimateSave({ id: 2, ...sarawak, label: 'Company Z', laptops: 3 }, saved).refusal).toMatch(/already an estimate called "Company Z"/);
  });
});

describe('toEstimateItem and fromEstimateItem', () => {
  it('round-trips an estimate, with a readable title and whole numbers', () => {
    const item = toEstimateItem({ ...sarawak, label: ' Company Z ', laptops: '12', desktops: -1, note: 'per HR' }, { setBy: 'it@x', now: 0 });
    expect(item).toMatchObject({
      Title: 'Winabumi › WINABUMI › sarawak · Company Z', Location: 'WINABUMI', Label: 'Company Z', Laptops: 12, Desktops: 0, SetBy: 'it@x',
    });
    expect(fromEstimateItem({ Id: 7, ...item })).toMatchObject({ id: 7, location: 'WINABUMI', label: 'Company Z', laptops: 12, desktops: 0 });
  });
});

describe('a stash estimate', () => {
  it('round-trips its place, with a readable title', () => {
    const item = toEstimateItem({ region: 'Perak', place: 'stash', label: 'Old laptops', laptops: 6 }, { now: 0 });
    expect(item).toMatchObject({ Title: 'Perak › IT Stash · Old laptops', Place: 'stash', Location: '', Department: '' });
    expect(fromEstimateItem({ Id: 3, ...item })).toMatchObject({ place: 'stash', region: 'Perak', laptops: 6 });
  });

  it('is told apart from a whole-region estimate with the same label', () => {
    const saved = [{ id: 1, region: 'Perak', location: '', department: '', place: '', label: 'Old laptops', laptops: 2, desktops: 0 }];
    expect(planEstimateSave({ region: 'Perak', place: 'stash', label: 'Old laptops', laptops: 6 }, saved)).toEqual({ action: 'insert' });
  });
});
