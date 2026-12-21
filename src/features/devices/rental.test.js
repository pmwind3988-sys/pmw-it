import { describe, it, expect } from 'vitest';
import { isRental, rentalBrandOf } from './rental.js';

describe('rental', () => {
  it('is rental only when marked true', () => {
    expect(isRental({ rental: true })).toBe(true);
    expect(isRental({ rental: null })).toBe(false);
    expect(isRental({})).toBe(false);
  });
  it('reads the brand as DELL, HP or OTHERS', () => {
    expect(rentalBrandOf({ manufacturer: 'Dell Inc.' })).toBe('DELL');
    expect(rentalBrandOf({ manufacturer: 'HP', computerModel: 'HP ProBook 440' })).toBe('HP');
    expect(rentalBrandOf({ manufacturer: 'LENOVO' })).toBe('OTHERS');
    expect(rentalBrandOf({})).toBe('OTHERS');
  });
});
