import { describe, it, expect } from 'vitest';
import { readPastedPage, datesIn } from './readPastedPage.js';

const day = (y, m, d) => new Date(y, m - 1, d, 12).getTime();
const iso = (ms) => new Date(ms).toISOString().slice(0, 10);
const brief = (entries) => entries.map((e) => [e.name, iso(e.endsOn), e.main]);
const starts = (entries) => entries.map((e) => (e.startsOn ? iso(e.startsOn) : null));

describe('datesIn', () => {
  it('reads the formats Dell and HP print', () => {
    expect(datesIn('12 Mar 2027')[0].endsOn).toBe(day(2027, 3, 12));
    expect(datesIn('12-MAR-2027')[0].endsOn).toBe(day(2027, 3, 12));
    expect(datesIn('March 12, 2027')[0].endsOn).toBe(day(2027, 3, 12));
    expect(datesIn('2027-03-12')[0].endsOn).toBe(day(2027, 3, 12));
    expect(datesIn('12/03/2027')[0].endsOn).toBe(day(2027, 3, 12));
    expect(datesIn('03/25/2027')[0].endsOn).toBe(day(2027, 3, 25));
  });
  it('refuses impossible days', () => {
    expect(datesIn('31 Feb 2027')).toEqual([]);
  });
});

describe('readPastedPage', () => {
  it('reads a table row per warranty, the later date the end', () => {
    const text = [
      'Warranty Details',
      'Service\tStart Date\tEnd Date',
      'ProSupport\t01 Mar 2023\t28 Feb 2026',
      'Basic Hardware Service\t01 Mar 2023\t29 Feb 2024',
    ].join('\n');
    expect(brief(readPastedPage(text))).toEqual([
      ['ProSupport', '2026-02-28', true],
      ['Basic Hardware Service', '2024-02-29', false],
    ]);
  });

  it('reads label-above-value blocks and skips the start date', () => {
    const text = [
      'Warranty type',
      'Base Warranty',
      'Start date',
      'March 1, 2023',
      'End date',
      'February 28, 2026',
      'HP Care Pack - Next Business Day Onsite',
      'Start date',
      'March 1, 2026',
      'End date',
      'February 28, 2028',
    ].join('\n');
    expect(brief(readPastedPage(text))).toEqual([
      ['Base Warranty', '2026-02-28', false],
      ['HP Care Pack Next Business Day Onsite', '2028-02-28', true],
    ]);
  });

  it('keeps start dates, from a row or from the line above', () => {
    expect(starts(readPastedPage('ProSupport\t01 Mar 2023\t28 Feb 2026'))).toEqual(['2023-03-01']);
    expect(starts(readPastedPage('Base Warranty\nStart date\nMarch 1, 2023\nEnd date\nFebruary 28, 2026'))).toEqual(['2023-03-01']);
    expect(starts(readPastedPage('Ship Date: 10 Jan 2023\nProSupport expires 10 Jan 2027'))).toEqual([null]);
  });

  it('ignores purchase and ship dates', () => {
    const text = 'Ship Date: 10 Jan 2023\nPurchase date 05 Jan 2023\nProSupport Plus expires 10 Jan 2027';
    expect(brief(readPastedPage(text))).toEqual([['ProSupport Plus', '2027-01-10', true]]);
  });

  it('keeps one copy of a warranty printed twice', () => {
    const text = 'ProSupport 28 Feb 2026\nWarranty expires 28 Feb 2026\nProSupport\t01 Mar 2023\t28 Feb 2026';
    expect(readPastedPage(text)).toHaveLength(1);
  });

  it('finds nothing in text with no dates', () => {
    expect(readPastedPage('Sign in to see your warranty')).toEqual([]);
  });
});
