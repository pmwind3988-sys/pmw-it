import { searchPrinters } from '../printers/printerSheet.js';

const COLUMNS = [
  { key: 'name', header: 'Name' },
  { key: 'serial', header: 'Serial No' },
  { key: 'colour', header: 'Colour or B&W' },
  { key: 'location', header: 'Location' },
  { key: 'department', header: 'Department' },
];

/** The printers as a sheet of their own, in the shape `addListSheet` reads. */
export function buildPrinterExport(printers) {
  return {
    sheet: 'Printers',
    title: 'Printers',
    headline: `${printers.length} printer${printers.length === 1 ? '' : 's'}`,
    columns: COLUMNS.map((column) => ({ ...column, type: 'plain', oneLine: false })),
    rows: searchPrinters(printers, '').map((printer) => COLUMNS.map(({ key }) => printer[key] || null)),
  };
}
