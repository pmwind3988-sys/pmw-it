import { spFetch, listPath, ITEM_ACCEPT } from '../../sharepoint/spClient.js';
import { withRetry } from '../../sharepoint/writePool.js';
import { CHECKLIST_LIST_NAME } from '../../forms/sharepoint/checklistSchema.js';
import { SETTINGS_LIST_NAME } from '../../forms/links/emailSettings.js';
import { fromChecklist, byNewest } from './recordModel.js';
import { RECORDS_LIST_NAME, fromListItem } from './recordSchema.js';

/** Whichever refresh ran last, kept beside the portal's other shared settings. */
export const REFRESH_SETTING_KEY = 'inOutRecordsRefresh';

async function readAll(siteUrl, token, list) {
  const rows = [];
  let url = `${siteUrl}${listPath(list)}/items?$top=1000`;
  while (url) {
    const response = await spFetch('', url, { token, accept: ITEM_ACCEPT });
    // Not created yet: nothing has been copied, or nothing signed.
    if (response.status === 404) return [];
    if (!response.ok) throw new Error(`Could not read "${list}" (${response.status})`);
    const data = await response.json();
    rows.push(...(data.value ?? []));
    url = data['odata.nextLink'] ?? null;
  }
  return rows;
}

export async function readCopies(siteUrl, token) {
  return (await readAll(siteUrl, token, RECORDS_LIST_NAME)).map(fromListItem);
}

async function findRefresh(siteUrl, token) {
  const filter = encodeURIComponent(`Title eq '${REFRESH_SETTING_KEY}'`);
  const response = await spFetch(siteUrl, `${listPath(SETTINGS_LIST_NAME)}/items?$filter=${filter}&$top=1`, {
    token, accept: ITEM_ACCEPT,
  });
  return response.ok ? (await response.json()).value?.[0] ?? null : null;
}

/** When Refresh last finished, as an instant, or null. */
async function readLastRefresh(siteUrl, token) {
  try {
    const at = Number(JSON.parse((await findRefresh(siteUrl, token))?.SettingValue ?? '{}').at);
    return Number.isFinite(at) ? at : null;
  } catch {
    return null;
  }
}

export async function saveLastRefresh({ siteUrl, token, digest, at }) {
  const row = await findRefresh(siteUrl, token);
  const base = `${listPath(SETTINGS_LIST_NAME)}/items`;
  const response = await withRetry(() => spFetch(siteUrl, row ? `${base}(${Number(row.Id ?? row.ID)})` : base, {
    token,
    digest,
    method: 'POST',
    accept: ITEM_ACCEPT,
    body: { Title: REFRESH_SETTING_KEY, SettingValue: JSON.stringify({ at }) },
    headers: row ? { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' } : undefined,
  }));
  if (!response.ok) throw new Error(`Could not save when the refresh ran (${response.status})`);
}

const oncePerSource = (rows) => [...new Map([...rows].reverse().map((row) => [row.key, row])).values()];

/**
 * Both kinds of record in one list, newest first. One list failing does not
 * hide the other: `problems` says what is missing from the page.
 */
export async function readRecords(siteUrl, token) {
  const [copies, checklists, refreshedAt] = await Promise.allSettled([
    readCopies(siteUrl, token),
    readAll(siteUrl, token, CHECKLIST_LIST_NAME),
    readLastRefresh(siteUrl, token),
  ]);

  const problems = [];
  if (copies.status === 'rejected') problems.push('The records copied from the Power App could not be read.');
  if (checklists.status === 'rejected') problems.push('The checklists signed in the portal could not be read.');

  return {
    records: [
      ...oncePerSource(copies.value ?? []),
      ...(checklists.value ?? []).map(fromChecklist),
    ].sort(byNewest),
    refreshedAt: refreshedAt.value ?? null,
    problems,
  };
}
