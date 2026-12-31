import { describe, it, expect } from 'vitest';
import {
  countPrinters, filterOptions, guessRegion, pickPrinters, printersByRegion, regionOfPrinter, planPrinterImport, readColour, readPrinterSheets, readSerial, searchPrinters, sharedSerials, splitPlace,
} from './printerSheet.js';

const HEADER = ['No', 'Printer Name', 'Type', 'Company', 'Location / Dept', 'Serial No', 'Aug 2026 (RM)'];
const row = (name, company, place, serial) => ['1', name, 'Colour', company, place, serial, '1.00'];
const place = (raw, company) => {
  const { location, department } = splitPlace(raw, company);
  return [location, department];
};

describe('splitPlace', () => {
  it('separates a department from the place beside it', () => {
    expect(place('Finance Dept – Bemban, Batu Gajah', 'PMW Winabumi Sdn Bhd')).toEqual(['Bemban, Batu Gajah', 'Finance']);
  });

  it('puts a floor after the company, since a floor alone says nothing', () => {
    expect(place('Finance Dept - L1', 'PMW International Berhad')).toEqual(['PMW International Berhad, L1', 'Finance']);
    expect(place('Finance Ground Floor', 'PMW International Berhad')).toEqual(['PMW International Berhad, Ground Floor', 'Finance']);
  });

  it('uses the company, and says so, when only a department is given', () => {
    expect(place('New Production', 'PMW Concrete Industries Sdn Bhd')).toEqual(['PMW Concrete Industries Sdn Bhd', 'New Production']);
    expect(splitPlace('Production Dept', 'PMW Industries Sdn Bhd (Lot 133077)')).toEqual({
      location: 'PMW Industries Sdn Bhd, Lot 133077', department: 'Production', notes: ['The sheet gives no place, so the company is used.'],
    });
  });

  it('leaves the department blank, and says so, when only a place is given', () => {
    expect(splitPlace('F3', 'PMW Industries Sdn Bhd (Lot 66140)')).toEqual({
      location: 'F3', department: '', notes: ['The sheet gives no department.'],
    });
    expect(place('KKF1 (Front Office) – KKIP, Tuaran', 'Mega Summit Sdn Bhd (KM A/C A7S0895)')).toEqual(['KKF1 (Front Office), KKIP, Tuaran', '']);
  });

  it('uses the latest place of a printer that moved', () => {
    expect(place('Account Dept (HR Dept in Oct)', 'PMW Industries Sdn Bhd (Lot 133077)')).toEqual(['PMW Industries Sdn Bhd, Lot 133077', 'Human Resources']);
    const kl = splitPlace('Shah Alam – Seksyen 22 (Sep–Oct); Alam Impian, Seksyen 35 (Nov)', 'PMW Lighting Sdn Bhd (Synocopy Solutions)');
    expect(kl.location).toBe('Alam Impian, Seksyen 35');
    expect(kl.notes[0]).toMatch(/Moved/);
  });
});

describe('readSerial', () => {
  it('reads a serial and leaves a sentence blank', () => {
    expect(readSerial(' a123b456789 ')).toBe('A123B456789');
    expect(readSerial('Not stated on invoice')).toBe('');
    expect(readSerial('-')).toBe('');
  });
});

describe('readPrinterSheets', () => {
  const summary = {
    name: 'Summary',
    rows: [
      ['Printer Rental Summary'], [], HEADER,
      row('Ricoh MPC3504', 'PMW A', 'F3', 'S1'),
      row('Ricoh MP3554', 'PMW A', 'Admin Dept', 'Not stated on invoice'),
      ['', 'TOTAL', '', '', '', '', '2.00'],
      ['', 'Rental columns are 3-month totals.'],
    ],
  };

  it('reads every summary, skipping totals, footnotes and the monthly repeats', () => {
    const kl = { name: 'KL Summary', rows: [HEADER, row('bizhub C224e', 'PMW L', 'Shah Alam', 'S2')] };
    const month = { name: 'Aug 2026', rows: [HEADER, row('Ricoh MPC3504', 'PMW A', 'Elsewhere', 'S1')] };
    const { printers } = readPrinterSheets([summary, month, kl]);
    expect(printers.map((p) => [p.name, p.serial])).toEqual([['Ricoh MPC3504', 'S1'], ['Ricoh MP3554', ''], ['bizhub C224e', 'S2']]);
    expect(printers[1].notes[0]).toMatch(/no serial number/);
  });

  it('says when a spreadsheet has no printers in it', () => {
    expect(readPrinterSheets([{ name: 'Sheet1', rows: [['NAME', 'BRAND']] }]).problem).toMatch(/No table/);
  });
});

describe('planPrinterImport', () => {
  const printer = (over) => ({ name: 'Ricoh', serial: '', location: '', department: '', sheetText: '', ...over });

  it('leaves a printer already listed alone, even after IT corrected its place', () => {
    const saved = [printer({ serial: 'S1', location: 'F1', sheetText: 'old words' })];
    const { toAdd, listed } = planPrinterImport([printer({ serial: 's1', sheetText: 'new words' }), printer({ serial: 'S2' })], saved);
    expect(toAdd.map((p) => p.serial)).toEqual(['S2']);
    expect(listed).toHaveLength(1);
  });

  it('keeps two printers the sheet gave one serial, and finds both again', () => {
    const two = [printer({ serial: 'S1', sheetText: 'HR' }), printer({ serial: 'S1', sheetText: 'Finance' })];
    expect(planPrinterImport(two, []).toAdd).toHaveLength(2);
    expect(planPrinterImport(two, [two[0]]).toAdd).toEqual([two[1]]);
    expect(planPrinterImport(two, two).toAdd).toEqual([]);
    expect([...sharedSerials(two)]).toEqual(['s1']);
  });

  it('does not treat two printers without a serial as the same one', () => {
    const saved = [printer({ sheetText: 'Purchasing' })];
    expect(planPrinterImport([printer({ sheetText: 'Admin' })], saved).toAdd).toHaveLength(1);
  });
});

describe('searchPrinters', () => {
  it('matches every word in any field, ordered by location', () => {
    const list = [
      { name: 'Ricoh', serial: 'S1', location: 'F3', department: 'Finance' },
      { name: 'Ricoh', serial: 'S2', location: 'F1', department: 'Finance' },
      { name: 'Konica', serial: 'S3', location: 'F1', department: '' },
    ];
    expect(searchPrinters(list, 'finance ricoh').map((p) => p.serial)).toEqual(['S2', 'S1']);
    expect(searchPrinters(list, '')).toHaveLength(3);
  });
});

describe('readColour', () => {
  it('believes the Type column, then a colour charge, and otherwise says nothing', () => {
    expect(readColour('Colour', '')).toBe('Colour');
    expect(readColour('B&W', '-')).toBe('B&W');
    expect(readColour('', '1,652.00')).toBe('Colour');
    expect(readColour('', '-')).toBe('');
  });

  it('is read from a sheet with no Type column, and an unknown is noted', () => {
    const header = ['Printer Name', 'Location', 'Serial No', 'Colour Price (RM)'];
    const { printers } = readPrinterSheets([{ name: 'KL Summary', rows: [header, ['A', 'KL', 'S1', '599.40'], ['B', 'KL', 'S2', '-']] }]);
    expect(printers.map((p) => p.colour)).toEqual(['Colour', '']);
    expect(printers[1].notes).toContain('The sheet does not say colour or B&W.');
  });
});

describe('counting printers', () => {
  const list = [
    { location: 'F3', department: 'Finance', colour: 'Colour' },
    { location: 'F1', department: 'finance ', colour: 'B&W' },
    { location: 'F1', department: '', colour: '' },
  ];

  it('counts each value, most first and blanks last', () => {
    expect(countPrinters(list, 'department')).toEqual([
      { value: 'Finance', count: 2 }, { value: '', count: 1 },
    ]);
    expect(countPrinters(list, 'location').map((g) => [g.value, g.count])).toEqual([['F1', 2], ['F3', 1]]);
  });

  it('shows exactly the printers a count was made of', () => {
    expect(pickPrinters(list, { department: 'Finance' })).toHaveLength(2);
    expect(pickPrinters(list, { department: '' })).toEqual([list[2]]);
    expect(pickPrinters(list, { department: 'Finance', location: 'F1' })).toEqual([list[1]]);
    expect(pickPrinters(list, {})).toHaveLength(3);
  });

  it('offers only what the other filters leave, and always the value already picked', () => {
    expect(filterOptions(list, { location: 'F3' }, 'department')).toEqual([{ value: 'Finance', count: 1 }]);
    expect(filterOptions(list, { location: 'F3' }, 'location')).toHaveLength(2);
    expect(filterOptions(list, { location: 'F3', department: '' }, 'department')).toEqual([
      { value: 'Finance', count: 1 }, { value: '', count: 0 },
    ]);
  });
});

describe('a printer\'s region', () => {
  const at = (location, sheetText = '') => guessRegion({ location, department: '', sheetText });

  it('is read from the place and the sheet, and is Perak when nothing says otherwise', () => {
    expect(at('Bemban, Batu Gajah', 'PMW Winabumi Sdn Bhd · Finance Dept')).toBe('Perak');
    expect(at('KKF2, KKIP, Tuaran', 'PMW Winabumi Sdn Bhd · KKF2')).toBe('Sabah/Sarawak');
    expect(at('KKF1 (Front Office), KKIP, Tuaran', 'Mega Summit Sdn Bhd')).toBe('Sabah/Sarawak');
    expect(at('Lintas Office, Lintas Square, KK')).toBe('Sabah/Sarawak');
    expect(at('Kuching, Sarawak')).toBe('Sabah/Sarawak');
    expect(at('Alam Impian, Seksyen 35', 'PMW Lighting Sdn Bhd · Shah Alam')).toBe('KL');
    expect(at('Menglembu')).toBe('Perak');
    expect(at('F3')).toBe('Perak');
  });

  it('still reads a region saved under the earlier names', () => {
    expect(regionOfPrinter({ location: 'F3', region: 'Sabah' })).toBe('Sabah/Sarawak');
    expect(regionOfPrinter({ location: 'Bemban', region: 'Winabumi' })).toBe('Perak');
  });

  it('is the one IT chose, when they chose one', () => {
    const list = [{ location: 'F3', region: 'KL' }, { location: 'F3', region: '' }];
    expect(list.map(regionOfPrinter)).toEqual(['KL', 'Perak']);
    expect(printersByRegion(list)).toEqual([{ region: 'Perak', count: 1 }, { region: 'KL', count: 1 }]);
    expect(pickPrinters(list, { region: 'KL' })).toEqual([list[0]]);
  });
});
