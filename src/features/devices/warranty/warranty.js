import { cleanSerial } from '../parse/placeholders.js';

/**
 * A machine's warranty: which maker to ask, where their check page is, and
 * what IT recorded from it. Pure.
 *
 * Nothing here talks to Dell or HP. Their check pages refuse automated
 * lookups, and their APIs need a key the company has not signed up for, so
 * the portal opens the right page with the serial filled in and IT writes
 * down what it says. If a key ever arrives, a lookup fills the same entries.
 */

export const SOON_DAYS = 90;
const DAY_MS = 86_400_000;

export const WARRANTY_STATUS = {
  expired: 'Expired',
  soon: 'Expires soon',
  ok: 'In warranty',
  unchecked: 'Not checked',
};

/** Worst first: what the List puts at the top when sorted by warranty. */
export const STATUS_ORDER = [
  WARRANTY_STATUS.expired, WARRANTY_STATUS.soon, WARRANTY_STATUS.unchecked, WARRANTY_STATUS.ok,
];

const VENDORS = {
  dell: { label: 'Dell', test: /\b(dell|alienware)\b/i },
  hp: { label: 'HP', test: /\b(hp|hpe|hewlett[- ]?packard)\b/i },
  lenovo: { label: 'Lenovo', test: /\blenovo\b/i },
};

/** 'dell' | 'hp' | 'lenovo' | null, from the maker and model the scan read. */
export function vendorOf(device) {
  const said = [device?.manufacturer, device?.computerModel, device?.motherboardVendor]
    .filter(Boolean).join(' ');
  return Object.keys(VENDORS).find((id) => VENDORS[id].test.test(said)) ?? null;
}

export const vendorLabel = (vendor) => VENDORS[vendor]?.label ?? null;

/** The serial a maker's page wants, or null when the scan had only filler. */
export const serialOf = (device) => cleanSerial(device?.serialNumber);

/**
 * The maker's own warranty page for this machine, serial filled in where the
 * page accepts it. Null when there is no maker or no usable serial.
 */
export function checkUrlOf(device) {
  const vendor = vendorOf(device);
  const serial = serialOf(device);
  if (!vendor || !serial) return null;
  const s = encodeURIComponent(serial);
  if (vendor === 'dell') return `https://www.dell.com/support/home/en-my/product-support/servicetag/${s}/overview`;
  if (vendor === 'hp') return `https://support.hp.com/my-en/check-warranty?serialnumber=${s}`;
  return `https://pcsupport.lenovo.com/my/en/warrantylookup#/?serial=${s}`;
}

const dayOrNull = (value) => (typeof value === 'number' && Number.isFinite(value) ? value : null);

/** One entry, tidied: a name, an optional start day, an end day (epoch ms) and whether it is the main one. */
export function cleanEntry(entry) {
  const name = String(entry?.name ?? '').trim();
  const startsOn = dayOrNull(entry?.startsOn);
  return {
    name, ...(startsOn !== null ? { startsOn } : {}), endsOn: dayOrNull(entry?.endsOn), main: entry?.main === true,
  };
}

/** Only entries with an end date count; a blank row on the form is nothing. */
export const cleanEntries = (entries) =>
  (entries ?? []).map(cleanEntry).filter((entry) => entry.endsOn !== null);

/**
 * The warranty that matters: the one IT marked main, else the one that lasts
 * longest (the base warranty and an extension: the extension is what covers it).
 */
export function mainOf(entries) {
  const clean = cleanEntries(entries);
  if (clean.length === 0) return null;
  return clean.find((entry) => entry.main)
    ?? clean.reduce((best, entry) => (entry.endsOn > best.endsOn ? entry : best));
}

/** Everything but the main one, latest ending first. */
export function othersOf(entries) {
  const main = mainOf(entries);
  return cleanEntries(entries)
    .filter((entry) => !(entry.name === main?.name && entry.endsOn === main?.endsOn))
    .sort((a, b) => b.endsOn - a.endsOn);
}

export function statusOf(entries, now = Date.now()) {
  const main = mainOf(entries);
  if (!main) return WARRANTY_STATUS.unchecked;
  if (main.endsOn < now) return WARRANTY_STATUS.expired;
  if (main.endsOn < now + SOON_DAYS * DAY_MS) return WARRANTY_STATUS.soon;
  return WARRANTY_STATUS.ok;
}

/** Whole days from now to the main warranty's end; negative once it has ended. */
export function daysLeft(entries, now = Date.now()) {
  const main = mainOf(entries);
  return main ? Math.ceil((main.endsOn - now) / DAY_MS) : null;
}

const dayText = (ms) => new Date(ms).toLocaleDateString('en-GB', { day: 'numeric', month: 'short', year: 'numeric' });
/** "1 Mar 2023 – 28 Feb 2026" with a start, "28 Feb 2026" without. */
const spanText = (e) => (e.startsOn ? `${dayText(e.startsOn)} – ${dayText(e.endsOn)}` : dayText(e.endsOn));

/**
 * The fields the List reads, hung on each machine. `warranty` is the stored
 * record (or null), the rest are worked out from it.
 */
export function withWarranty(device, record, now = Date.now()) {
  const entries = record?.entries ?? [];
  const main = mainOf(entries);
  return {
    ...device,
    warranty: record ?? null,
    warrantyStatus: statusOf(entries, now),
    warrantyEnds: main?.endsOn ?? null,
    warrantyDays: daysLeft(entries, now),
    warrantyMain: main ? `${main.name || 'Warranty'} · ${spanText(main)}` : null,
    warrantyOthers: othersOf(entries).map((e) => `${e.name || 'Warranty'} | ${spanText(e)}`),
  };
}

/** Join every machine to its record by device id. */
export function joinWarranties(devices, records, now = Date.now()) {
  const byId = new Map((records ?? []).map((record) => [record.deviceId, record]));
  return devices.map((device) => withWarranty(device, byId.get(device.id) ?? null, now));
}

/** The List columns drawn by WarrantyCell rather than as plain values. */
export const WARRANTY_KEYS = new Set(['warrantyStatus', 'warrantyEnds', 'warrantyDays', 'warrantyMain', 'warrantyOthers']);
