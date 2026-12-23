import { formatMYT } from '../../../utils/malaysiaTime.js';
import { itemTexts } from './recordModel.js';

/**
 * The records as rows for a file. Pure. Excel and CSV are both drawn from
 * these, in the shape `deviceWorkbook` and `deviceCsv` already read.
 */

const plain = (key, header, read) => ({ key, header, type: 'plain', read });
const orNull = (value) => (value === '' || value === undefined ? null : value);

const COLUMNS = [
  plain('type', 'Type', (r) => r.type),
  // Midnight UTC, because Excel shows the UTC clock of the date it is given.
  { key: 'day', header: 'Date', type: 'date', read: (r) => (r.day ? new Date(`${r.day}T00:00:00Z`) : null) },
  plain('name', 'Name', (r) => r.name),
  plain('employeeNo', 'Employee no.', (r) => r.employeeNo),
  plain('position', 'Position', (r) => r.position),
  plain('entity', 'Entity', (r) => r.entity),
  plain('department', 'Department', (r) => r.department),
  plain('items', 'Items', itemTexts),
  plain('serials', 'Serial numbers', (r) => (r.serials.length ? r.serials : null)),
  plain('remarks', 'Remarks', (r) => r.remarks),
  plain('signed', 'Signed', (r) => (r.signed ? 'Yes' : 'No')),
  plain('source', 'Source', (r) => r.source),
  plain('note', 'Note', (r) => (r.gone ? 'No longer in Power App' : r.edited)),
];

export function buildRecordExport(records, { title, note = '', now = Date.now() }) {
  const count = `${records.length} record${records.length === 1 ? '' : 's'}`;
  return {
    title,
    madeOn: new Date(now),
    headline: [count, note, `made ${formatMYT(now, 'datetime12')}`].filter(Boolean).join(' · '),
    sheet: 'In Out records',
    // Type, date and name stay on screen while the rest scrolls sideways.
    frozenColumns: 3,
    columns: COLUMNS.map(({ key, header, type }) => ({ key, header, type, oneLine: false })),
    rows: records.map((record) => COLUMNS.map((column) => orNull(column.read(record)))),
  };
}
