import { formatMYT } from '../../../utils/malaysiaTime.js';
import { regionOfPrinter, searchPrinters } from '../printers/printerSheet.js';

const COLUMNS = [
  { key: 'name', header: 'Name' },
  { key: 'serial', header: 'Serial No' },
  { key: 'colour', header: 'Colour or B&W' },
  { key: 'region', header: 'Region' },
  { key: 'location', header: 'Location' },
  { key: 'department', header: 'Department' },
];

/** The printers as a sheet of their own, in the shape `addListSheet` and `deviceCsv` read. */
export function buildPrinterExport(printers, { title = 'Printers', note = '', now = Date.now() } = {}) {
  const count = `${printers.length} printer${printers.length === 1 ? '' : 's'}`;
  return {
    sheet: 'Printers',
    title,
    madeOn: new Date(now),
    headline: [count, note, `made ${formatMYT(now, 'datetime12')}`].filter(Boolean).join(' · '),
    columns: COLUMNS.map((column) => ({ ...column, type: 'plain', oneLine: false })),
    rows: searchPrinters(printers, '').map((printer) => COLUMNS.map(({ key }) => (
      key === 'region' ? regionOfPrinter(printer) : printer[key] || null
    ))),
  };
}
