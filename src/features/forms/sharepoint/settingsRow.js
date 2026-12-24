import { spFetch, listPath, ITEM_ACCEPT } from '../../sharepoint/spClient.js';
import { provisionSchema } from '../../sharepoint/provision.js';
import { withRetry } from '../../sharepoint/writePool.js';
import { SETTINGS_LIST_NAME } from '../links/emailSettings.js';

export const SETTINGS_COLUMNS = [
  { StaticName: 'SettingValue', Title: 'Value', kind: 'note' },
];

/**
 * One value in `IT Portal Settings`, read and saved as the signed-in person.
 * `Title` is the key and `SettingValue` the value; SharePoint decides who may
 * save. `what` names the setting in an error, for the person reading it.
 */

async function findRow(siteUrl, token, key, what) {
  const filter = encodeURIComponent(`Title eq '${key}'`);
  const response = await spFetch(siteUrl, `${listPath(SETTINGS_LIST_NAME)}/items?$filter=${filter}&$top=1`, {
    token, accept: ITEM_ACCEPT,
  });
  // Nobody has saved a setting yet, so the list does not exist.
  if (response.status === 404) return null;
  if (!response.ok) throw new Error(`Could not read ${what} (${response.status})`);
  return (await response.json()).value?.[0] ?? null;
}

export async function readSettingValue({ siteUrl, token, key, what }) {
  return (await findRow(siteUrl, token, key, what))?.SettingValue ?? null;
}

export async function saveSettingValue({
  siteUrl, token, key, value, what,
}) {
  const digest = await provisionSchema(siteUrl, token, {
    lists: [{
      title: SETTINGS_LIST_NAME,
      description: 'IT Service Portal settings shared by everyone in IT',
      columns: SETTINGS_COLUMNS,
    }],
  });
  const row = await findRow(siteUrl, token, key, what);
  const items = `${listPath(SETTINGS_LIST_NAME)}/items`;
  const response = await withRetry(() => spFetch(siteUrl, row ? `${items}(${Number(row.Id ?? row.ID)})` : items, {
    token,
    digest,
    method: 'POST',
    accept: ITEM_ACCEPT,
    body: { Title: key, SettingValue: value },
    headers: row ? { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' } : undefined,
  }));
  if (response.status === 403) throw new Error('You do not have edit rights on the IT Portal Settings list. Ask IT.');
  if (!response.ok) throw new Error(`Could not save ${what} (${response.status})`);
}
