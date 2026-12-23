import { spFetch, getFormDigest, listPath, ITEM_ACCEPT } from '../../sharepoint/spClient.js';
import { provisionSchema } from '../../sharepoint/provision.js';
import { withRetry } from '../../sharepoint/writePool.js';
import { missingOut, samePerson } from './missingOut.js';
import { readRecords } from './readRecords.js';
import { ADDED_PREFIX, RECORDS_LIST_NAME, RECORDS_LIST, RECORD_VIEWS, toListItem } from './recordSchema.js';

/**
 * OUT records IT adds for somebody who left without one. Kept in the same list
 * as the copies, under an id of their own so a refresh leaves them alone.
 */

/** Read again first: somebody else may have added this person's OUT since the page loaded. */
export async function addOut({ siteUrl, token, record, addedBy, id = crypto.randomUUID() }) {
  const { records, problems } = await readRecords(siteUrl, token);
  if (problems.length) throw new Error(`${problems.join(' ')} Nothing was added.`);
  if (!missingOut(records).some((row) => samePerson(row, record))) {
    throw new Error(`${record.name} already has an OUT record. Nothing was added.`);
  }

  const digest = await provisionSchema(siteUrl, token, { lists: [RECORDS_LIST], views: RECORD_VIEWS });
  const response = await withRetry(() => spFetch(siteUrl, `${listPath(RECORDS_LIST_NAME)}/items`, {
    token,
    digest,
    method: 'POST',
    accept: ITEM_ACCEPT,
    body: { ...toListItem({ ...record, sourceId: `${ADDED_PREFIX}${id}` }), AddedBy: addedBy.slice(0, 255) },
  }));
  if (!response.ok) throw new Error(`The OUT record could not be saved (${response.status}).`);
}

/** To the site's recycle bin, and only ever a record IT added itself. */
export async function removeAddedOut({ siteUrl, token, record }) {
  if (!record.added) throw new Error('Only a record IT added can be removed here.');
  const digest = await getFormDigest(siteUrl, token);
  const response = await withRetry(() => spFetch(
    siteUrl, `${listPath(RECORDS_LIST_NAME)}/items(${Number(record.id)})/recycle()`, { token, digest, method: 'POST' },
  ));
  if (!response.ok) throw new Error(`The record could not be removed (${response.status}).`);
}
