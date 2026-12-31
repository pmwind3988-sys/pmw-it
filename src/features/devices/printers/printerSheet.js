/**
 * The printer rental spreadsheet → the things the Printers list keeps:
 * name, serial no., colour or B&W, location and department. Pure; nothing here saves.
 *
 * The sheet has one "Location / Dept" cell and no rule for what goes in it
 * ("Finance Dept – Bemban, Batu Gajah", "F3", "New Production"), so the split
 * is a reading, not a fact. Every row carries `notes` saying what the reading
 * had to assume, and the review screen shows them beside the sheet's own words.
 */
const clean = (value) => String(value ?? '').replace(/\s+/g, ' ').trim();
const lower = (value) => clean(value).toLowerCase();

const COLUMNS = {
  name: /^printer( name)?$/i,
  company: /^company/i,
  place: /^location/i,
  serial: /^serial/i,
  type: /^type$/i,
  colourCharge: /^colour (?:price|charge) \(rm\)$/i,
};

/** What a printer prints. Blank means nobody has said. */
export const COLOUR = 'Colour';
export const MONO = 'B&W';

const MONTH = '(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*';
const DATED = new RegExp(`\\s*\\([^()]*\\b${MONTH}\\b[^()]*\\)`, 'gi');
const MOVED_TO = new RegExp(`\\(([^()]+?)\\s+in\\s+${MONTH}\\)`, 'i');

/** Departments the sheet names without the word "Dept". */
const BARE_DEPARTMENT = /^(new production|production|finance|accounts?|admin|purchasing|engineering)\b[\s,]*(.*)$/i;
const WITH_DEPT = /^(.+?)\s+dep(?:t|artment)\b\.?[\s,]*(.*)$/i;
const FLOOR = /^(l\d+|level \d+|ground floor|g\/f|\d+(?:st|nd|rd|th) floor)$/i;

/** The device list keeps full department names, never short forms. */
const FULL_NAMES = {
  hr: 'Human Resources',
  it: 'Information Technology',
  qc: 'Quality Control',
  'qa/qc': 'Quality Control',
  erd: 'Engineering Research & Development',
};
const fullName = (name) => FULL_NAMES[lower(name)] ?? clean(name);

/** Account numbers and suppliers in brackets are not part of a company's name; a lot number says where it is. */
function companyPlace(raw) {
  return clean(clean(raw).replace(/\s*\(([^()]*)\)/g, (_, inside) => (/^lot\b/i.test(inside) ? `, ${inside}` : '')));
}

const departmentIn = (text) => text.match(WITH_DEPT) ?? text.match(BARE_DEPARTMENT);

export function splitPlace(raw, company = '') {
  const notes = [];
  let text = clean(raw);
  let department = '';

  // Where it is NOW: the last of "A (Sep–Oct); B (Nov)", or "A (B Dept in Oct)".
  const stops = text.split(/\s*;\s*/).filter(Boolean);
  const movedTo = text.match(MOVED_TO);
  if (stops.length > 1 || movedTo) notes.push('Moved during these months. The latest place is used.');
  if (stops.length > 1) text = stops[stops.length - 1];
  text = clean(text.replace(DATED, ''));

  const places = [];
  for (const part of text.split(/\s+[–—-]\s+/).map(clean).filter(Boolean)) {
    const found = department ? null : departmentIn(part);
    if (!found) places.push(part);
    else {
      department = found[1];
      if (clean(found[2])) places.push(clean(found[2]));
    }
  }
  if (movedTo) department = departmentIn(movedTo[1])?.[1] ?? movedTo[1];

  const at = companyPlace(company);
  let location = places.join(', ');
  if (!location) {
    location = at;
    if (at) notes.push('The sheet gives no place, so the company is used.');
  } else if (FLOOR.test(location) && at) {
    location = `${at}, ${location}`;
  }
  if (!department) notes.push('The sheet gives no department.');
  return { location, department: fullName(department), notes };
}

/** "Not stated on invoice" is a sentence, not a serial number. */
export function readSerial(raw) {
  const text = clean(raw);
  return /\d/.test(text) && !/\s/.test(text) ? text.toUpperCase() : '';
}

/**
 * The Type column where there is one. The Sabah and KL sheets have none, so
 * there a colour charge proves colour; no charge proves nothing.
 */
export function readColour(type, colourCharge) {
  if (/colou?r/i.test(type)) return COLOUR;
  if (/b\s*[&/]\s*w|mono/i.test(type)) return MONO;
  return Number(clean(colourCharge).replace(/,/g, '')) > 0 ? COLOUR : '';
}

function headerOf(rows) {
  for (let index = 0; index < Math.min(rows.length, 20); index += 1) {
    const at = {};
    for (const [field, pattern] of Object.entries(COLUMNS)) {
      const column = rows[index].findIndex((cell) => pattern.test(clean(cell)));
      if (column >= 0) at[field] = column;
    }
    if (at.name !== undefined && at.serial !== undefined) return { index, at };
  }
  return null;
}

/** Same printer, same words on the sheet: how a row is recognised without a usable serial. */
const rowKey = (printer) => [printer.name, printer.serial, printer.sheetText].map(lower).join('|');

/**
 * `sheets` is [{ name, rows }], rows as arrays of cells. The monthly sheets
 * repeat the printers of their summary, so when there are summaries only they
 * are read.
 */
export function readPrinterSheets(sheets) {
  const withPrinters = sheets
    .map((sheet) => ({ ...sheet, header: headerOf(sheet.rows) }))
    .filter((sheet) => sheet.header);
  const summaries = withPrinters.filter((sheet) => /summary/i.test(sheet.name));

  const found = new Map();
  for (const { rows, header } of summaries.length ? summaries : withPrinters) {
    const cell = (row, field) => clean(header.at[field] === undefined ? '' : row[header.at[field]]);
    for (const row of rows.slice(header.index + 1)) {
      const name = cell(row, 'name');
      const place = cell(row, 'place');
      // Totals and footnotes sit in the name column with nothing beside them.
      if (!name || (!place && !cell(row, 'serial'))) continue;
      const company = cell(row, 'company');
      const { location, department, notes } = splitPlace(place, company);
      const serial = readSerial(cell(row, 'serial'));
      if (!serial) notes.unshift('The sheet gives no serial number.');
      const colour = readColour(cell(row, 'type'), cell(row, 'colourCharge'));
      if (!colour) notes.push('The sheet does not say colour or B&W.');
      const printer = {
        name, serial, colour, location, department, notes, sheetText: [company, place].filter(Boolean).join(' · '),
      };
      if (!found.has(rowKey(printer))) found.set(rowKey(printer), printer);
    }
  }
  const printers = [...found.values()];
  return { printers, problem: printers.length ? null : 'No table with Printer Name and Serial No columns was found.' };
}

/** Serial numbers written on more than one printer, in lower case. */
export function sharedSerials(printers) {
  const seen = new Set();
  const shared = new Set();
  for (const printer of printers) {
    const serial = lower(printer.serial);
    if (!serial) continue;
    if (seen.has(serial)) shared.add(serial);
    seen.add(serial);
  }
  return shared;
}

export const sharesSerial = (printer, shared) => shared.has(lower(printer.serial));

/**
 * Splits a sheet's printers into the ones to add and the ones already listed.
 * A listed printer is never rewritten, so a location IT corrected stays
 * corrected. A serial the sheet itself gives to two printers proves nothing,
 * so those are matched on the whole row instead.
 */
export function planPrinterImport(incoming, saved) {
  const shared = sharedSerials(incoming);
  const keys = new Set(saved.map(rowKey));
  const serials = new Set(saved.map((p) => lower(p.serial)).filter(Boolean));
  const isListed = (p) => keys.has(rowKey(p))
    || (Boolean(p.serial) && !sharesSerial(p, shared) && serials.has(lower(p.serial)));
  return { toAdd: incoming.filter((p) => !isListed(p)), listed: incoming.filter(isListed) };
}

/** Regions a printer can be in, in the order they are offered. */
const EAST = 'Sabah/Sarawak';
export const PRINTER_REGIONS = ['Perak', 'KL', EAST];

/**
 * The region the place and the sheet's own words point to. It is where the
 * printer STANDS, never whose it is: a PMW Winabumi printer in Batu Gajah is in
 * Perak (the user's call, 2026-12-31). Anything naming no other region is Perak.
 */
export function guessRegion(printer) {
  const text = [printer.location, printer.department, printer.sheetText].map(clean).join(' ');
  if (/\bkl\b|kuala lumpur|shah alam|alam impian|selangor/i.test(text)) return 'KL';
  if (/sabah|sarawak|\bkk\b|\bkkip\b|\bkkf\d|kota kinabalu|tuaran|kuching/i.test(text)) return EAST;
  return 'Perak';
}

/**
 * The region IT chose, or '' while nobody has. "Sabah" was a choice of its own
 * for a day; "Winabumi" was too, and is no longer one, so it counts as unchosen.
 */
export function chosenRegion(printer) {
  const region = clean(printer.region);
  if (region === 'Sabah') return EAST;
  return PRINTER_REGIONS.includes(region) ? region : '';
}

export const regionOfPrinter = (printer) => chosenRegion(printer) || guessRegion(printer);

/** [{ region, count }] for the regions that have printers. */
export function printersByRegion(printers) {
  return PRINTER_REGIONS
    .map((region) => ({ region, count: printers.filter((p) => regionOfPrinter(p) === region).length }))
    .filter(({ count }) => count > 0);
}

/** The printers a search shows, ordered by location, then department, then name. */
export function searchPrinters(printers, query) {
  const words = lower(query).split(' ').filter(Boolean);
  return printers
    .filter((p) => {
      const text = lower([p.name, p.serial, p.colour, regionOfPrinter(p), p.location, p.department].join(' '));
      return words.every((word) => text.includes(word));
    })
    .sort((a, b) => a.location.localeCompare(b.location, undefined, { numeric: true })
      || a.department.localeCompare(b.department) || a.name.localeCompare(b.name));
}

const fieldOf = (printer, field) => (field === 'region' ? regionOfPrinter(printer) : clean(printer[field]));

/** How many printers share each value of a field, most first, blanks last: [{ value, count }]. */
export function countPrinters(printers, field) {
  const groups = new Map();
  for (const printer of printers) {
    const value = fieldOf(printer, field);
    // "Finance" and "finance" are one department; the first spelling is shown.
    const group = groups.get(lower(value)) ?? { value, count: 0 };
    group.count += 1;
    groups.set(lower(value), group);
  }
  return [...groups.values()].sort((a, b) => (a.value === '') - (b.value === '')
    || b.count - a.count || a.value.localeCompare(b.value, undefined, { numeric: true }));
}

/** The printers holding every picked value; `{ location: '' }` picks the ones with none. */
export function pickPrinters(printers, picked) {
  return printers.filter((p) => Object.entries(picked).every(([field, value]) => lower(fieldOf(p, field)) === lower(value)));
}

/**
 * What one dropdown offers: the values still there under the OTHER filters,
 * each with its count, so no choice leads to an empty list. The value already
 * picked always stays, or the dropdown could not show it.
 */
export function filterOptions(printers, picked, field) {
  const { [field]: own, ...others } = picked;
  const options = countPrinters(pickPrinters(printers, others), field);
  if (own !== undefined && !options.some(({ value }) => lower(value) === lower(own))) options.push({ value: own, count: 0 });
  return options;
}
