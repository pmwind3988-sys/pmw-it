/**
 * The "IT ASSET AUDIT REPORT" layout: numbered sections (`[1] COMPUTER
 * IDENTITY`, `[5] STORAGE DEVICES (INTERNAL)` ...), `Label:   value` pairs and
 * fixed-width tables. A different tool from the PMW scan, so rather than teach
 * every reader a second layout, it is rewritten here into the scan's own
 * labels and ` | ` records, and parseReport reads that.
 *
 * It carries no `Scan Info`, so it ranks as a version 1 report and never
 * blanks what a v2 scan stored. The external drives section is left out on
 * purpose: on these machines it is IT's own USB disk (see derive/itMedia.js).
 */

const SECTION = /^\s*\[(\d+)\]\s+(.+?)\s*$/;
const RULE = /^[=-]{10,}\s*$/;

export function isAuditReport(text) {
  return /IT ASSET AUDIT REPORT/i.test(text) && /\[\d+\]\s+COMPUTER IDENTITY/i.test(text);
}

/** Section title -> its lines, rules and blanks removed. */
function sectionsOf(text) {
  const sections = new Map();
  let current = null;
  for (const raw of text.replace(/\r\n?/g, '\n').split('\n')) {
    const hit = SECTION.exec(raw);
    if (hit && /^[A-Z0-9 /&()-]+$/.test(hit[2])) {
      current = hit[2].toUpperCase();
      sections.set(current, []);
      continue;
    }
    if (/^\s*END OF REPORT\s*$/i.test(raw)) break;
    if (!current || RULE.test(raw) || !raw.trim()) continue;
    sections.get(current).push(raw.replace(/\s+$/, ''));
  }
  return sections;
}

const find = (sections, prefix) => {
  for (const [title, lines] of sections) if (title.startsWith(prefix)) return lines;
  return [];
};

/** `Label:   value` lines, first occurrence of each label wins. */
function pairsOf(lines) {
  const pairs = {};
  for (const line of lines) {
    const match = /^\s*([^:]{1,40}?):\s+(.*)$/.exec(line);
    if (match && !(match[1].trim() in pairs)) pairs[match[1].trim()] = match[2].trim();
  }
  return pairs;
}

/** All values of one label, in order (a GPU section names several cards). */
const allOf = (lines, label) => lines
  .map((line) => new RegExp(`^\\s*${label}:\\s+(.*)$`, 'i').exec(line)?.[1]?.trim())
  .filter(Boolean);

/**
 * A fixed-width table: the columns start where the header's titles start.
 * Positional, because a cell can hold a single space or a `|`
 * ("Dell Command | Update for Windows Universal").
 */
function tableOf(lines, titles) {
  const headerAt = lines.findIndex((line) => titles.every((title) => line.includes(title)));
  if (headerAt === -1) return [];
  const header = lines[headerAt];
  const starts = titles.map((title) => header.indexOf(title));
  return lines.slice(headerAt + 1)
    .filter((line) => !/^\s*Total applications/i.test(line))
    .map((line) => starts.map((start, i) => line.slice(start, starts[i + 1] ?? undefined).trim()));
}

const blank = (value) => (!value || value === '-' || /^n\/a\b/i.test(value) ? '' : value);
const cell = (value) => blank(value).replace(/\s*\|\s*/g, ' / ');

/** dd/mm/yyyy -> yyyy-mm-dd, which is how the scan writes dates. */
const isoDay = (value) => {
  const match = /^(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(value ?? '');
  return match ? `${match[3]}-${match[2].padStart(2, '0')}-${match[1].padStart(2, '0')}` : '';
};

const block = (label, lines) => [`${label}:`, ...lines.filter((line) => line !== undefined && line !== null)];

/** The audit report rewritten as a PMW scan report. */
export function auditToReport(text) {
  const sections = sectionsOf(text);
  const identity = pairsOf(find(sections, 'COMPUTER IDENTITY'));
  const windows = pairsOf(find(sections, 'WINDOWS VERSION'));
  const cpu = pairsOf(find(sections, 'PROCESSOR'));
  const ramLines = find(sections, 'RAM');
  const ram = pairsOf(ramLines);
  const network = pairsOf(find(sections, 'NETWORK'));
  const avLines = find(sections, 'ANTIVIRUS');

  const drives = tableOf(find(sections, 'STORAGE DEVICES (INTERNAL)'), ['Model', 'Size (GB)', 'Storage Type'])
    .filter(([model]) => model)
    .map(([model, size, type]) => `${cell(model)} | ${/ssd|nvme/i.test(type) ? 'SSD' : cell(type) || 'Unspecified'} | ${size} GB`);

  const sticks = tableOf(ramLines, ['Slot', 'Part Number', 'Size(GB)', 'Speed(MHz)', 'Manufacturer'])
    .filter(([, part]) => part && !/empty/i.test(part))
    .map(([, part, size, speed, maker]) => `${size} GB | ${cell(ram['RAM Type'])} | ${speed} MHz | ${cell(maker)} | ${cell(part)}`);
  const slotTotal = Number.parseInt(ram['Total RAM Slots'], 10);

  const connection = blank(network['Connection Type']).replace(/\s*\(.*\)$/, '') || cell(network.Adapter);
  const networkLine = network['IP Address']
    ? `${connection} | SSID:  | IP: ${network['IP Address']} | Unknown`
    : null;

  const av = [];
  const avPairs = pairsOf(avLines);
  if (blank(avPairs['AV Product'])) {
    av.push(`${cell(avPairs['AV Product'])} | ${/inactive|disabled|off/i.test(avPairs.Status ?? '') ? 'Disabled' : 'Enabled'}`);
  }
  for (const [label, value] of Object.entries(avPairs)) {
    if (['AV Product', 'Status'].includes(label) || /not installed/i.test(value)) continue;
    av.push(`${cell(label)} | ${/inactive|disabled|off/i.test(value) ? 'Disabled' : 'Enabled'}`);
  }

  const software = tableOf(find(sections, 'INSTALLED SOFTWARE'), ['Application Name', 'Version', 'Publisher', 'Install Date'])
    .filter(([name]) => name)
    .map(([name, version, publisher, date]) => `${cell(name)} | ${cell(version)} | ${cell(publisher)} | ${isoDay(date)}`);

  const chassis = /laptop|notebook/i.test(identity['Asset Type'] ?? '') ? 'Notebook' : cell(identity['Asset Type']);

  const out = [
    ...block('Computer Name', [cell(identity['Computer Name'])]),
    ...block('Computer Model', [cell(identity['Model Name'])]),
    ...block('Windows Version', [cell(windows['OS Name'])]),
    ...block('Processor', [cell(cpu.Name)]),
    ...block('GPU', allOf(find(sections, 'GRAPHICS'), 'Name').map(cell)),
    ...block('Total RAM', [blank(ram['Total RAM Installed']) ? `${ram['Total RAM Installed']}` : '']),
    ...block('RAM Slot Info', [
      ...sticks,
      Number.isFinite(slotTotal) ? `Total Slots: ${slotTotal} | Used Slots: ${sticks.length}` : null,
    ]),
    ...block('Storage Drives', drives),
    ...block('Network Information', [networkLine]),
    ...block('Antivirus', av),
    ...block('Monitor', allOf(find(sections, 'MONITORS'), 'Display Name').map(cell)),
    ...block('Serial Number', [cell(identity['Serial Number'])]),
    ...block('Manufacturer', [cell(identity.Manufacturer)]),
    ...block('Product Number', [cell(identity['Product Number'])]),
    ...block('Chassis', [chassis ? `${chassis} | Asset tag: None` : '']),
    ...block('Installed Software', software),
  ];
  return out.filter((line) => line !== '').join('\n');
}
