import { describe, expect, it } from 'vitest';
import {
  ALL_COLUMNS, COLUMN_SETS, COLUMN_SET_IDS, DEFAULT_SET, columnsForKeys, columnsForSet,
  keysForSet, parseColumnSet, setMatching, toggleColumn, valueOfColumn,
} from './columnSets';

const allKeys = new Set(ALL_COLUMNS.map((column) => column.key));

describe('column sets', () => {
  it('every key a set names is a real column', () => {
    for (const id of COLUMN_SET_IDS) {
      const missing = COLUMN_SETS[id].keys.filter((key) => !allKeys.has(key));
      expect(missing, `set "${id}"`).toEqual([]);
    }
  });

  it('Everything draws every column except the frozen name', () => {
    const everything = columnsForSet('everything').map((column) => column.key);
    expect(everything).toEqual(ALL_COLUMNS.map((c) => c.key).filter((k) => k !== 'computerName'));
  });

  it('no set repeats a column', () => {
    for (const id of COLUMN_SET_IDS) {
      const keys = COLUMN_SETS[id].keys;
      expect(new Set(keys).size, `set "${id}"`).toBe(keys.length);
    }
  });

  it('Essentials is the default and shows the five grades, leaving warranty to its own set', () => {
    expect(DEFAULT_SET).toBe('essentials');
    const keys = COLUMN_SETS.essentials.keys;
    for (const grade of ['gradeCpu', 'gradeRam', 'gradeStorage', 'gradeGraphics', 'gradeWindows']) {
      expect(keys).toContain(grade);
    }
    for (const other of ['scannedOn', 'warrantyEnds', 'warrantyDays']) {
      expect(keys).not.toContain(other);
    }
  });

  it('Security names the risk column as Security risk', () => {
    const risk = columnsForSet('security').find((column) => column.key === 'riskLevel');
    expect(risk.label).toBe('Security risk');
  });

  it('hiding a column takes it out and keeps the rest in order', () => {
    const keys = ['status', 'owner', 'scannedOn'];
    expect(toggleColumn(keys, 'owner')).toEqual(['status', 'scannedOn']);
  });

  it('showing a column puts it where the full order has it, not after Scanned', () => {
    const keys = COLUMN_SETS.hardware.keys;
    const next = toggleColumn(keys, 'licenseStatus');
    expect(next.indexOf('licenseStatus')).toBeLessThan(next.indexOf('scannedOn'));
    expect(next.length).toBe(keys.length + 1);
  });

  it('a column earlier than everything shown goes first', () => {
    expect(toggleColumn(['scannedOn'], 'status')).toEqual(['status', 'scannedOn']);
  });

  it('the computer name and unknown keys are not choices', () => {
    const keys = ['status'];
    expect(toggleColumn(keys, 'computerName')).toBe(keys);
    expect(toggleColumn(keys, 'nonsense')).toBe(keys);
  });

  it('names the set a pick matches, and none once it is changed', () => {
    expect(setMatching(keysForSet('hardware'))).toBe('hardware');
    expect(setMatching(toggleColumn(keysForSet('hardware'), 'owner'))).toBeNull();
    expect(columnsForKeys(['owner', 'nonsense']).map((c) => c.key)).toEqual(['owner']);
  });

  it('an unknown or missing stored choice falls back to Essentials', () => {
    expect(parseColumnSet('hardware')).toBe('hardware');
    expect(parseColumnSet('nonsense')).toBe(DEFAULT_SET);
    expect(parseColumnSet(null)).toBe(DEFAULT_SET);
  });
});

describe('licence and serial sets', () => {
  it('sit after Security and before Everything', () => {
    expect(COLUMN_SET_IDS.slice(-4)).toEqual(['licences', 'serials', 'rental', 'everything']);
  });

  it('draw the licence and serial columns, never the frozen name', () => {
    const licences = keysForSet('licences');
    expect(licences).toEqual(expect.arrayContaining(['windowsLicenseType', 'windowsActivation', 'officeLicenseType', 'officeWarning', 'deviceJoin', 'softwareCount']));
    const serials = keysForSet('serials');
    expect(serials).toEqual(expect.arrayContaining(['manufacturer', 'productNumber', 'serialNumber', 'memoryParts', 'driveSerialList']));
    expect(licences).not.toContain('computerName');
    expect(serials).not.toContain('computerName');
  });

  it('a calculated column reads the machine through its own reader', () => {
    const column = ALL_COLUMNS.find((c) => c.key === 'officeWarning');
    expect(valueOfColumn(column, { officePersonal: true, officePersonalReason: 'A personal Microsoft account (x) is signed in to Office on this machine' }))
      .toBe('Personal account');
    expect(valueOfColumn(column, { officePersonal: false })).toBeNull();
  });
});
