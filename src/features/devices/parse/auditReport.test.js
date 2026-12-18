import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { parseReport } from './parseReport.js';
import { deriveDevice } from '../derive/deriveDevice.js';

const NAME = 'PMWL039-261001 (PMWL039 LTP-030726-3-SR-6).txt';
const text = readFileSync(fileURLToPath(new URL(`../__fixtures__/audit/${NAME}`, import.meta.url)), 'utf8');

describe('IT ASSET AUDIT REPORT layout', () => {
  it('is read as a report, with nothing left over', () => {
    const parsed = parseReport(text);
    expect(parsed.isReport).toBe(true);
    expect(parsed.unknownLabels).toEqual([]);
    expect(parsed.warnings).toEqual([]);
  });

  it('fills the fields the register shows', () => {
    const d = deriveDevice({ text, fileName: NAME, lastModified: 0 });
    expect(d.computerName).toBe('PMWL039');
    expect(d.computerModel).toBe('Precision 3490');
    expect(d.serialNumber).toBe('F4Q29K4');
    expect(d.manufacturer).toMatch(/Dell/);
    expect(d.cpuModel).toMatch(/Ultra 5 125U/);
    expect(d.installedRamGB).toBe(16);
    expect(d.storageTotalGB).toBe(477);
    expect(d.storageType).toBe('SSD only');
    expect(d.windowsVersion).toBe('Microsoft Windows 11 Pro');
    expect(d.ipAddress).toBe('192.168.1.185');
    expect(d.softwareCount).toBe(54);
    expect(d.installedSoftware.some((s) => /Dell Command \/ Update/.test(s.name))).toBe(true);
  });
});
