import { describe, it, expect } from 'vitest';
import { planRefresh } from './planRefresh.js';

const app = (sourceId, version = '1') => ({ sourceId, version });
const copy = (sourceId, over) => ({ id: sourceId, sourceId, version: '1', gone: false, signaturePending: false, ...over });

describe('planRefresh', () => {
  it('adds what is new, updates what changed and skips the rest', () => {
    const plan = planRefresh([app('a'), app('b', '2'), app('c')], [copy('b'), copy('c')]);
    expect(plan.add.map((w) => w.record.sourceId)).toEqual(['a']);
    expect(plan.update.map((w) => w.copy.id)).toEqual(['b']);
    expect(plan).toMatchObject({ unchanged: 1, total: 3, held: 0 });
  });

  it('tries again when a signature is still to copy, or a removed record is back', () => {
    const plan = planRefresh([app('a'), app('b')], [copy('a', { signaturePending: true }), copy('b', { gone: true })]);
    expect(plan.update).toHaveLength(2);
  });

  it('marks a record the Power App no longer has, once', () => {
    expect(planRefresh([app('a')], [copy('a'), copy('b')]).remove.map((c) => c.id)).toEqual(['b']);
    expect(planRefresh([app('a')], [copy('a'), copy('b', { gone: true })]).remove).toEqual([]);
  });

  it('marks nothing when most of the list is missing at once', () => {
    const copies = Array.from({ length: 10 }, (_, i) => copy(`r${i}`));
    expect(planRefresh([app('r0'), app('r1')], copies)).toMatchObject({ remove: [], held: 8 });
  });

  it('keeps up one copy when a record was copied twice', () => {
    const plan = planRefresh([app('a', '2')], [copy('a', { id: 1 }), copy('a', { id: 2 })]);
    expect(plan.update.map((w) => w.copy.id)).toEqual([1]);
  });
});
