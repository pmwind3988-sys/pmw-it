import { deriveCpu } from '../derive/deriveCpu.js';
import { deriveHealth } from '../derive/deriveHealth.js';
import { SPARE } from '../lifecycle/status.js';

/**
 * A masterlist is a spreadsheet IT keeps by hand: who has which machine, with
 * a brand, a Windows version and a processor, and none of what a scan reads.
 * Each row becomes a ROUGH ENTRY in the device list. It has no computer name
 * and no serial, so the person's name stands in as the computer name until
 * that PC is scanned; `scanVersion: 'masterlist'` marks it, and ranks below
 * every real scan, so a scan never loses anything to it.
 *
 * Only the columns that describe the machine are read. Position, the row
 * number and anything else on the sheet are ignored.
 */
export const MASTERLIST = 'masterlist';

export const isRoughEntry = (device) => device?.scanVersion === MASTERLIST;

const COLUMNS = {
  department: /DEPARTMENT|SECTION/,
  name: /^NAME$/,
  type: /PC\s*\/?\s*LAPTOP|DEVICE\s*TYPE/,
  brand: /^BRAND$/,
  windows: /WINDOW/,
  cpu: /PROCESSOR|CPU/,
  remarks: /REMARK/,
};

const clean = (value) => String(value ?? '').replace(/\s+/g, ' ').trim();
const headerKey = (value) => clean(value).toUpperCase();

/** The header row: the first row naming both NAME and the PC / LAPTOP column. */
export function findHeader(rows) {
  for (let index = 0; index < Math.min(rows.length, 20); index += 1) {
    const keys = rows[index].map(headerKey);
    if (keys.some((k) => COLUMNS.name.test(k)) && keys.some((k) => COLUMNS.type.test(k))) {
      const at = {};
      for (const [field, pattern] of Object.entries(COLUMNS)) {
        const column = keys.findIndex((k) => pattern.test(k));
        if (column >= 0) at[field] = column;
      }
      return { index, at };
    }
  }
  return null;
}

const BRANDS = { hp: 'HP', asus: 'Asus', acer: 'Acer', lenovo: 'Lenovo', dell: 'Dell', msi: 'MSI' };
/** Victus is HP's gaming line: the maker is HP and Victus is the model. */
function readBrand(raw) {
  const text = clean(raw);
  if (!text) return { manufacturer: null, computerModel: null };
  if (/^victus$/i.test(text)) return { manufacturer: 'HP', computerModel: 'Victus' };
  return { manufacturer: BRANDS[text.toLowerCase()] ?? text, computerModel: null };
}

function readType(raw) {
  const text = clean(raw);
  if (/laptop|notebook/i.test(text)) return 'Laptop';
  if (/^(pc|desktop)$/i.test(text)) return 'Desktop';
  return 'Unknown';
}

/** "Window 11 Home" is how the sheet spells it; the Windows reader wants "Windows 11 Home". */
function readWindows(raw) {
  const text = clean(raw).replace(/^windows?\b/i, 'Windows');
  const { windowsVersion, windowsMajor, windowsEdition, osSupported } = deriveHealth({ 'Windows Version': text ? [text] : [] });
  return { windowsVersion, windowsMajor, windowsEdition, osSupported };
}

/** "sarawak" reads as "Sarawak"; a name typed in capitals or mixed case is left as it is. */
function readDepartment(raw) {
  const text = clean(raw);
  if (!text) return null;
  return text === text.toLowerCase() ? text.replace(/\b\w/g, (c) => c.toUpperCase()) : text;
}

/** "Intel(R)Core(TM)Ultra 5" typed without spaces reads as "Intel(R) Core(TM) Ultra 5". */
function readProcessor(raw) {
  const text = clean(raw).replace(/\((R|TM)\)(?=\S)/gi, '($1) ');
  return deriveCpu(text ? [text] : [], null);
}

/** A masterlist named for Winabumi (or WBSB, on its sheet) puts its machines there. */
export function locationFor(fileName = '', sheetName = '') {
  return /winabumi|wbsb/i.test(`${fileName} ${sheetName}`) ? 'WINABUMI' : null;
}

/**
 * Rows of cells (as a spreadsheet reader gives them) → device records for the
 * import review. Rows with no name are skipped; a row whose remarks say the
 * person resigned goes to the IT Stash with no owner, and keeps their name in
 * its remarks.
 */
export function readMasterlist(rows, { fileName = '', sheetName = '', now = Date.now() } = {}) {
  const header = findHeader(rows);
  if (!header) return { devices: [], problem: 'No header row with NAME and PC / LAPTOP columns.' };
  const { at } = header;
  const cell = (row, field) => (at[field] === undefined ? '' : row[at[field]]);
  const location = locationFor(fileName, sheetName);

  const devices = [];
  for (const row of rows.slice(header.index + 1)) {
    const name = clean(cell(row, 'name'));
    if (!name) continue;
    const remarksRaw = clean(cell(row, 'remarks'));
    const resigned = /resign/i.test(remarksRaw);

    devices.push({
      computerName: name,
      owner: resigned ? '' : name,
      ownerSource: 'Manual',
      department: readDepartment(cell(row, 'department')),
      location,
      deviceType: readType(cell(row, 'type')),
      ...readBrand(cell(row, 'brand')),
      ...readWindows(cell(row, 'windows')),
      ...readProcessor(cell(row, 'cpu')),
      remarks: [remarksRaw, resigned ? `Was used by ${name}.` : ''].filter(Boolean).join(' ') || null,
      ...(resigned ? { status: SPARE } : {}),
      serialNumber: null,
      scanVersion: MASTERLIST,
      scannedOn: null,
      importedOn: now,
      sourceFileName: fileName,
    });
  }
  return { devices, problem: devices.length ? null : 'The sheet has a header but no named rows.' };
}
