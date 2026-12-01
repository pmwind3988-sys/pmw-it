import { describe, it, expect } from 'vitest';
import { readMasterlist, findHeader, locationFor, isRoughEntry, MASTERLIST } from './readMasterlist.js';

// Shaped like the Winabumi masterlist of 01/12/2026: a blank row, the header, then people.
const SHEET = [
  ['', '', '', '', '', '', '', '', ''],
  ['NO', 'DEPARTMENT / SECTION', 'NAME', 'POSITION', 'PC / LAPTOP', 'BRAND', 'WINDOW VERSION', 'PROCESSOR', 'Remarks'],
  [1, 'Operation ', 'Ali', 'General Manager', 'Laptop', 'Victus', '', '', ''],
  [2, 'Operation', 'Bea', 'Operation Manager', 'Laptop', '', 'Window 11', 'AMD Ryzen 7 5825U with Radeon Graphics', 'Resigned 30/11/2026'],
  [3, 'HR', 'Chen', 'Senior HR', 'Laptop', 'hp', 'Window 11 Home Single Language', 'AMD Athlon Silver 7120U with Radeon Graphics 2.4 Ghz', ''],
  [4, 'Sales & Logistics', 'Dee', 'Exec', 'Laptop', 'Asus', 'Window 10', '12th Gen Intel(R) Core(TM) i5 -12500H 2.50 GHz', ''],
  [5, 'Maintenance', 'Eli', 'Tech', 'pc', '', '', '', ''],
  [6, 'sarawak', 'Faiz', 'Exec', 'Laptop', 'HP', '', '', ''],
  ['', '', '', '', '', '', '', '', ''],
];
const read = () => readMasterlist(SHEET, { fileName: 'Masterlist.xlsx', sheetName: 'pmw wbsb', now: 1 });

describe('findHeader', () => {
  it('finds the header below a blank row and ignores the position column', () => {
    const { index, at } = findHeader(SHEET);
    expect(index).toBe(1);
    expect(at).toEqual({ department: 1, name: 2, type: 4, brand: 5, windows: 6, cpu: 7, remarks: 8 });
  });
});

describe('readMasterlist', () => {
  it('makes one rough entry per named row, skipping blank rows', () => {
    const { devices, problem } = read();
    expect(problem).toBeNull();
    expect(devices).toHaveLength(6);
    expect(devices.every(isRoughEntry)).toBe(true);
    expect(devices[0].scanVersion).toBe(MASTERLIST);
  });

  it('uses the person as the computer name and owner, at the masterlist\'s location', () => {
    const [vincent] = read().devices;
    expect(vincent.computerName).toBe('Ali');
    expect(vincent.owner).toBe('Ali');
    expect(vincent.location).toBe('WINABUMI');
    expect(vincent.department).toBe('Operation');
    expect(vincent.manufacturer).toBe('HP');
    expect(vincent.computerModel).toBe('Victus');
  });

  it('reads Windows from the sheet\'s spelling, and the processor', () => {
    const { devices } = read();
    const chen = devices[2];
    expect(chen.manufacturer).toBe('HP');
    expect(chen.windowsMajor).toBe(11);
    expect(chen.osSupported).toBe(true);
    expect(chen.cpuVendor).toBe('AMD');
    const dee = devices[3];
    expect(dee.windowsMajor).toBe(10);
    expect(dee.osSupported).toBe(false);
    expect(dee.cpuVendor).toBe('Intel');
    expect(dee.cpuGenerationRank).toBe(12);
  });

  it('reads a processor typed with no spaces after (R) and (TM)', () => {
    const [d] = readMasterlist([SHEET[1], [1, 'Safety', 'Gopal', '', 'Laptop', '', 'window 11', 'Intel(R)Core(TM)Ultra 5 225U (1.50 GHz)', '']]).devices;
    expect(d.cpuVendor).toBe('Intel');
    expect(d.cpuGeneration).toBe('Ultra 2');
  });

  it('sends a resigned person\'s laptop to the IT Stash with no owner, and keeps their name', () => {
    const khoon = read().devices[1];
    expect(khoon.status).toBe('Spare');
    expect(khoon.owner).toBe('');
    expect(khoon.remarks).toBe('Resigned 30/11/2026 Was used by Bea.');
  });

  it('reads PC as a desktop and capitalises a department typed in lower case', () => {
    const { devices } = read();
    expect(devices[4].deviceType).toBe('Desktop');
    expect(devices[4].cpuModel).toBeNull();
    expect(devices[5].department).toBe('Sarawak');
  });

  it('says what is wrong with a sheet that is not a masterlist', () => {
    expect(readMasterlist([['a', 'b'], [1, 2]]).problem).toMatch(/No header row/);
  });
});

describe('locationFor', () => {
  it('places a Winabumi masterlist at WINABUMI, and anything else nowhere', () => {
    expect(locationFor('Masterlist.xlsx', 'pmw wbsb')).toBe('WINABUMI');
    expect(locationFor('Winabumi list.xlsx')).toBe('WINABUMI');
    expect(locationFor('Other.xlsx', 'Sheet1')).toBeNull();
  });
});
