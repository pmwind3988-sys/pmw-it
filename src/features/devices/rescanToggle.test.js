import { describe, it, expect } from 'vitest';
import { needsRescan } from './rescanToggle.js';

describe('needsRescan', () => {
  it('flags v1, masterlist and unversioned rows', () => {
    expect(needsRescan({ scanVersion: '1' })).toBe(true);
    expect(needsRescan({ scanVersion: 'masterlist' })).toBe(true);
    expect(needsRescan({ scanVersion: null })).toBe(true);
    expect(needsRescan({})).toBe(true);
  });
  it('does not flag a v2 scan, basic or full', () => {
    expect(needsRescan({ scanVersion: '2' })).toBe(false);
    expect(needsRescan({ scanVersion: '2 basic' })).toBe(false);
  });
});
