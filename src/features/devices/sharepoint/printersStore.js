import {
  spFetch, getFormDigest, listPath, ITEM_ACCEPT,
} from '../../sharepoint/spClient.js';
import { withRetry } from '../../sharepoint/writePool.js';
import { provisionSchema } from '../../sharepoint/provision.js';

/**
 * Printers: a name, a serial no., colour or B&W, a location and a department. Their own list,
 * so a printer is never graded, imported over by a scan, or counted as a PC.
 */
export const PRINTERS_LIST_NAME = 'IT Printers';

export const PRINTER_COLUMNS = [
  { StaticName: 'SerialNumber', Title: 'Serial No', kind: 'text' },
  // 'Colour' or 'B&W'; blank when nobody has said.
  { StaticName: 'PrintsIn', Title: 'Colour or B&W', kind: 'text' },
  // Blank until IT chooses one: the portal then works it out from the place.
  { StaticName: 'Region', Title: 'Region', kind: 'text' },
  { StaticName: 'Location', Title: 'Location', kind: 'text' },
  { StaticName: 'Department', Title: 'Department', kind: 'text' },
  // The spreadsheet's own words, so importing it again recognises the row.
  { StaticName: 'SheetText', Title: 'On The Spreadsheet', kind: 'note' },
];

const SCHEMA = {
  lists: [{
    title: PRINTERS_LIST_NAME,
    description: 'Printers shown under Devices in the IT portal',
    columns: PRINTER_COLUMNS,
  }],
  views: [{
    list: PRINTERS_LIST_NAME,
    isDefault: true,
    title: 'All Items',
    fields: ['LinkTitle', 'SerialNumber', 'PrintsIn', 'Region', 'Location', 'Department'],
  }],
};

const text = (value) => String(value ?? '').trim();

/** Only what the person can type; `sheetText` is written once, when a printer comes from a sheet. */
export function toPrinterItem(printer) {
  return {
    Title: text(printer.name),
    SerialNumber: text(printer.serial),
    PrintsIn: text(printer.colour),
    Region: text(printer.region),
    Location: text(printer.location),
    Department: text(printer.department),
    ...(printer.sheetText === undefined ? {} : { SheetText: text(printer.sheetText) }),
  };
}

export function fromPrinterItem(row) {
  return {
    id: row.Id ?? row.ID ?? null,
    name: row.Title ?? '',
    serial: row.SerialNumber ?? '',
    colour: row.PrintsIn ?? '',
    region: row.Region ?? '',
    location: row.Location ?? '',
    department: row.Department ?? '',
    sheetText: row.SheetText ?? '',
  };
}

/** Every printer; none at all (not an error) before the first one is saved. */
export async function readPrinters(siteUrl, token) {
  const response = await spFetch(siteUrl, `${listPath(PRINTERS_LIST_NAME)}/items?$top=2000`, { token });
  if (response.status === 404) return [];
  if (!response.ok) throw new Error(`Could not read the printers (${response.status})`);
  const data = await response.json();
  return (data.d?.results ?? []).map(fromPrinterItem);
}

function check(response, doing) {
  if (response.status === 403) throw new Error('You do not have edit rights on the IT Printers list. Ask IT.');
  if (!response.ok) throw new Error(`Could not ${doing} (${response.status})`);
}

const itemPath = (id = '') => `${listPath(PRINTERS_LIST_NAME)}/items${id === '' ? '' : `(${id})`}`;

/**
 * Adds or updates printers, one by one so a failure names its own printer and
 * the rest still save. Returns the ones that would not save.
 */
export async function savePrinters({ siteUrl, token, printers }) {
  const digest = await provisionSchema(siteUrl, token, SCHEMA);
  const failures = [];
  for (const printer of printers) {
    const isNew = printer.id == null;
    try {
      const response = await withRetry(() => spFetch(siteUrl, itemPath(isNew ? '' : printer.id), {
        token, digest, method: 'POST', accept: ITEM_ACCEPT, body: toPrinterItem(printer),
        ...(isNew ? {} : { headers: { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' } }),
      }));
      check(response, 'save the printer');
    } catch (failure) {
      failures.push({ printer, error: failure.message });
    }
  }
  return failures;
}

/** Into SharePoint's recycle bin, so a printer removed by mistake can be restored there. */
export async function removePrinter({ siteUrl, token, id }) {
  const digest = await getFormDigest(siteUrl, token);
  const response = await withRetry(() => spFetch(siteUrl, `${itemPath(id)}/recycle()`, { token, digest, method: 'POST' }));
  check(response, 'remove the printer');
}
