import { describe, it, expect } from 'vitest';
import { IN, OUT, INDIVIDUAL } from '../../forms/checklistForm.js';
import { cleanPreset } from '../../forms/links/linkRules.js';
import { validateChecklist } from '../../forms/validate.js';
import { checklistFromTill, checklistItemFor } from './checklistFromTill.js';

const ROWS = [
  { category: 'Laptop', name: 'Dell Latitude 5450', serial: '5CG4211XR2', qty: 1 },
  { category: 'Mouse', name: 'Logitech M90', serial: '', qty: 2 },
  { category: 'Phone', name: 'Samsung Galaxy A52', serial: 'R58R12ABCDE', qty: 1 },
  { category: 'Cable', name: 'HDMI cable 1.8 m', serial: '', qty: 1 },
  { category: 'Docking Station', name: 'Dell WD19S', serial: 'WD19S0042', qty: 1 },
];
const PERSON = { name: 'Aisyah Rahman', title: 'Finance Executive' };

describe('checklistItemFor', () => {
  it('puts each category where the checklist has a place for it', () => {
    expect(checklistItemFor({ category: 'Phone' }, IN)).toBe('Phone & Simcard');
    expect(checklistItemFor({ category: 'Desktop' }, IN)).toBeNull();
    expect(checklistItemFor({ category: 'Desktop' }, INDIVIDUAL)).toBe('Desktop');
    expect(checklistItemFor({ category: 'Cable', name: 'HDMI cable' }, INDIVIDUAL)).toBe('HDMI Cable');
    expect(checklistItemFor({ category: 'Cable', name: 'HDMI cable' }, IN)).toBeNull();
    expect(checklistItemFor({ category: 'Docking Station' }, IN)).toBeNull();
  });
});

describe('checklistFromTill', () => {
  it('ticks the boxes, names what has no box, and writes every serial (IN)', () => {
    const values = checklistFromTill({ formMode: IN, person: PERSON, rows: ROWS, date: '2026-10-07' });
    expect(values).toMatchObject({
      formMode: IN, employeeName: 'Aisyah Rahman', position: 'Finance Executive', formDate: '2026-10-07',
      employeeNo: '', entity: '', department: '',
      checkedItems: ['Laptop', 'Mouse', 'Phone & Simcard', 'Cable (HDMI cable 1.8 m)', 'Docking Station (Dell WD19S)'],
      otherRemarks: '',
    });
    expect(values.serialNumbers.split('\n')).toEqual([
      'Laptop · Dell Latitude 5450 · S/N 5CG4211XR2',
      'Phone · Samsung Galaxy A52 · S/N R58R12ABCDE',
      'Docking Station · Dell WD19S · S/N WD19S0042',
    ]);
  });

  it('lists item × quantity for an individual request', () => {
    const values = checklistFromTill({ formMode: INDIVIDUAL, person: PERSON, rows: ROWS });
    expect(values.items).toEqual([
      { item: 'Laptop', quantity: 1 },
      { item: 'Mouse', quantity: 2 },
      { item: 'Phone & Simcard', quantity: 1 },
      { item: 'HDMI Cable', quantity: 1 },
      { item: 'Docking Station (Dell WD19S)', quantity: 1 },
    ]);
  });

  it('a request of only a Wi-Fi adapter still has an item to sign for', () => {
    const values = checklistFromTill({
      formMode: INDIVIDUAL, person: PERSON, rows: [{ category: 'Wifi Adapter', name: 'TP-Link Archer T2U', serial: '', qty: 1 }],
    });
    expect(values.items).toEqual([{ item: 'Wifi Adapter (TP-Link Archer T2U)', quantity: 1 }]);
    expect(validateChecklist({ ...values, acknowledged: true, signature: 'x', employeeNo: '1', entity: 'PMW', department: 'IT' }).items).toBeUndefined();
  });

  it('names a returned dock on an OUT checklist', () => {
    const values = checklistFromTill({ formMode: OUT, person: PERSON, rows: [ROWS[4]] });
    expect(values.checkedItems).toEqual(['Docking Station (Dell WD19S)']);
  });

  it('survives the link’s own clean-up unchanged', () => {
    const values = checklistFromTill({ formMode: IN, person: PERSON, rows: ROWS });
    const preset = cleanPreset(values, null);
    expect(preset.checkedItems).toEqual(values.checkedItems);
    expect(preset.serialNumbers).toBe(values.serialNumbers);
    expect(preset.otherRemarks).toBe(values.otherRemarks);
  });
});
