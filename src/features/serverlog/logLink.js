import { spFetch, listPath, ITEM_ACCEPT } from '../sharepoint/spClient.js';
import { provisionSchema } from '../sharepoint/provision.js';
import { withRetry } from '../sharepoint/writePool.js';
import { SETTINGS_LIST_NAME } from '../forms/links/emailSettings.js';
import { SETTINGS_COLUMNS } from '../forms/sharepoint/emailSettings.js';
import { newLinkCode } from '../forms/links/linkCode.js';
import { LOG_LINK_KEY, linkCodeOf } from './logRules.js';

/**
 * The one link to the public form, saved in `IT Portal Settings` under
 * `serverLogLink` as the signed-in person. The server reads it on every visit,
 * so replacing it stops the old link at once.
 */

export const logUrl = (code) => `${window.location.origin}/log/${code}`;

async function findRow(siteUrl, token) {
  const filter = encodeURIComponent(`Title eq '${LOG_LINK_KEY}'`);
  const response = await spFetch(siteUrl, `${listPath(SETTINGS_LIST_NAME)}/items?$filter=${filter}&$top=1`, {
    token, accept: ITEM_ACCEPT,
  });
  if (response.status === 404) return null;
  if (!response.ok) throw new Error(`Could not read the form's link (${response.status})`);
  return (await response.json()).value?.[0] ?? null;
}

/** The current link's code, or null when none has been made yet. */
export async function readLogLink({ siteUrl, token }) {
  return linkCodeOf((await findRow(siteUrl, token))?.SettingValue);
}

/** A new code, replacing any before it. */
export async function makeLogLink({ siteUrl, token }) {
  const digest = await provisionSchema(siteUrl, token, {
    lists: [{
      title: SETTINGS_LIST_NAME,
      description: 'IT Service Portal settings shared by everyone in IT',
      columns: SETTINGS_COLUMNS,
    }],
  });
  const code = newLinkCode();
  const row = await findRow(siteUrl, token);
  const items = `${listPath(SETTINGS_LIST_NAME)}/items`;
  const response = await withRetry(() => spFetch(siteUrl, row ? `${items}(${Number(row.Id ?? row.ID)})` : items, {
    token,
    digest,
    method: 'POST',
    accept: ITEM_ACCEPT,
    body: { Title: LOG_LINK_KEY, SettingValue: JSON.stringify({ code }) },
    headers: row ? { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' } : undefined,
  }));
  if (response.status === 403) throw new Error('You do not have edit rights on the IT Portal Settings list. Ask IT.');
  if (!response.ok) throw new Error(`Could not save the form's link (${response.status})`);
  return code;
}
