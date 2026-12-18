import { spFetch, listPath, ITEM_ACCEPT } from '../../sharepoint/spClient.js';
import { withRetry } from '../../sharepoint/writePool.js';
import { provisionSchema } from '../../sharepoint/provision.js';
import { cleanEntries, mainOf, vendorOf, serialOf } from '../warranty/warranty.js';

/**
 * One row per machine, tied by DeviceId. Its own list rather than columns on
 * IT Device List because an import rewrites every device column: a warranty
 * kept there would be blanked by the next scan.
 */
export const WARRANTY_LIST_NAME = 'IT Device Warranties';

export const WARRANTY_COLUMNS = [
  { StaticName: 'DeviceId', Title: 'Device ID', kind: 'number' },
  { StaticName: 'SerialNumber', Title: 'Serial Number', kind: 'text' },
  { StaticName: 'Vendor', Title: 'Vendor', kind: 'text' },
  // JSON: [{ name, endsOn (epoch ms), main }]. Readable copy in MainEndsOn.
  { StaticName: 'Entries', Title: 'Warranties', kind: 'note' },
  { StaticName: 'MainName', Title: 'Main Warranty', kind: 'text' },
  { StaticName: 'MainEndsOn', Title: 'Main Warranty Ends', kind: 'datetime' },
  { StaticName: 'Note', Title: 'Note', kind: 'note' },
  { StaticName: 'CheckedBy', Title: 'Checked By', kind: 'text' },
  { StaticName: 'CheckedOn', Title: 'Checked On', kind: 'datetime' },
];

export function toWarrantyItem(device, record, { checkedBy = '', now = Date.now() } = {}) {
  const entries = cleanEntries(record.entries);
  const main = mainOf(entries);
  return {
    Title: device.computerName ?? '',
    DeviceId: device.id,
    SerialNumber: serialOf(device) ?? '',
    Vendor: vendorOf(device) ?? '',
    Entries: JSON.stringify(entries),
    MainName: main?.name ?? '',
    ...(main ? { MainEndsOn: new Date(main.endsOn).toISOString() } : {}),
    Note: String(record.note ?? '').trim(),
    CheckedBy: checkedBy,
    CheckedOn: new Date(now).toISOString(),
  };
}

function parseEntries(raw) {
  try {
    const value = JSON.parse(raw || '[]');
    return Array.isArray(value) ? cleanEntries(value) : [];
  } catch {
    return [];
  }
}

export function fromWarrantyItem(row) {
  return {
    id: row.Id ?? row.ID ?? null,
    deviceId: row.DeviceId ?? null,
    serialNumber: row.SerialNumber ?? '',
    entries: parseEntries(row.Entries),
    note: row.Note ?? '',
    checkedBy: row.CheckedBy ?? '',
    checkedOn: row.CheckedOn ? new Date(row.CheckedOn).getTime() : null,
  };
}

/** Every record; none (not an error) before the first is saved. */
export async function readWarranties(siteUrl, token) {
  const response = await spFetch(siteUrl, `${listPath(WARRANTY_LIST_NAME)}/items?$top=5000`, { token });
  if (response.status === 404) return [];
  if (!response.ok) throw new Error(`Could not read the warranties (${response.status})`);
  const data = await response.json();
  return (data.d?.results ?? []).map(fromWarrantyItem);
}

/** Insert, update or (no entries and no note) remove. Pure. */
export function planWarrantySave(record, existing) {
  const empty = cleanEntries(record.entries).length === 0 && !String(record.note ?? '').trim();
  if (existing?.id != null) return { action: empty ? 'delete' : 'update', id: existing.id };
  return empty ? { action: 'none' } : { action: 'insert' };
}

export async function saveWarranty({
  siteUrl, token, device, record, existing, checkedBy, now = Date.now(),
}) {
  if (device?.id == null) throw new Error('This machine has no id, so its warranty cannot be saved.');
  const plan = planWarrantySave(record, existing);
  if (plan.action === 'none') return plan.action;

  const digest = await provisionSchema(siteUrl, token, {
    lists: [{
      title: WARRANTY_LIST_NAME,
      description: 'Maker warranties for each machine on the device list, entered from the maker\'s check page',
      columns: WARRANTY_COLUMNS,
    }],
  });
  const items = `${listPath(WARRANTY_LIST_NAME)}/items`;
  const send = (path, body, method) => withRetry(() => spFetch(siteUrl, path, {
    token, digest, method: 'POST', accept: ITEM_ACCEPT, body,
    ...(method ? { headers: { 'X-HTTP-Method': method, 'IF-MATCH': '*' } } : {}),
  }));

  const body = () => toWarrantyItem(device, record, { checkedBy, now });
  let response;
  if (plan.action === 'delete') response = await send(`${items}(${plan.id})`, undefined, 'DELETE');
  else if (plan.action === 'update') response = await send(`${items}(${plan.id})`, body(), 'MERGE');
  else response = await send(items, body());

  if (response.status === 403) throw new Error('You do not have edit rights on the IT Device Warranties list. Ask IT.');
  if (!response.ok) throw new Error(`Could not save the warranty (${response.status})`);
  return plan.action;
}
