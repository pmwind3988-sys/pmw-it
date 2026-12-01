import { spFetch, listPath, ITEM_ACCEPT } from '../../sharepoint/spClient.js';
import { provisionSchema } from '../../sharepoint/provision.js';
import { withRetry } from '../../sharepoint/writePool.js';
import { SETTINGS_LIST_NAME } from '../../forms/links/emailSettings.js';
import { SETTINGS_COLUMNS } from '../../forms/sharepoint/emailSettings.js';
import { normaliseGroups } from '../map/groups.js';

/**
 * The custom groups of Places' Groups view, saved as ONE JSON value in
 * `IT Portal Settings` under `placesGroups`, so everyone in IT sees the same
 * groups in the same order and a save replaces them all at once.
 */
export const GROUPS_SETTING_KEY = 'placesGroups';

async function findRow(siteUrl, token) {
  const filter = encodeURIComponent(`Title eq '${GROUPS_SETTING_KEY}'`);
  const response = await spFetch(siteUrl, `${listPath(SETTINGS_LIST_NAME)}/items?$filter=${filter}&$top=1`, {
    token, accept: ITEM_ACCEPT,
  });
  // No settings list yet: there are simply no groups.
  if (response.status === 404) return null;
  if (!response.ok) throw new Error(`Could not read the Places groups (${response.status})`);
  return (await response.json()).value?.[0] ?? null;
}

export async function readPlaceGroups({ siteUrl, token }) {
  const row = await findRow(siteUrl, token);
  return normaliseGroups(row?.SettingValue ?? []);
}

export async function savePlaceGroups({ siteUrl, token, groups }) {
  const digest = await provisionSchema(siteUrl, token, {
    lists: [{
      title: SETTINGS_LIST_NAME,
      description: 'IT Service Portal settings shared by everyone in IT',
      columns: SETTINGS_COLUMNS,
    }],
  });
  const clean = normaliseGroups(groups);
  const row = await findRow(siteUrl, token);
  const path = row
    ? `${listPath(SETTINGS_LIST_NAME)}/items(${Number(row.Id ?? row.ID)})`
    : `${listPath(SETTINGS_LIST_NAME)}/items`;
  const response = await withRetry(() => spFetch(siteUrl, path, {
    token,
    digest,
    method: 'POST',
    accept: ITEM_ACCEPT,
    body: { Title: GROUPS_SETTING_KEY, SettingValue: JSON.stringify(clean) },
    headers: row ? { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' } : undefined,
  }));
  if (response.status === 403) throw new Error('You do not have edit rights on the IT Portal Settings list. Ask IT.');
  if (!response.ok) throw new Error(`Could not save the Places groups (${response.status})`);
  return clean;
}
