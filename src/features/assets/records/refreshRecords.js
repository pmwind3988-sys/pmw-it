import { spFetch, listPath, ITEM_ACCEPT } from '../../sharepoint/spClient.js';
import { provisionSchema } from '../../sharepoint/provision.js';
import { runPool, withRetry } from '../../sharepoint/writePool.js';
import { SIGNATURE_LIBRARY_NAME } from '../../forms/sharepoint/checklistSchema.js';
import { dataUrlToBytes, signatureFolder, uploadSignatureFile } from '../../forms/sharepoint/submitChecklist.js';
import { SETTINGS_LIST_NAME } from '../../forms/links/emailSettings.js';
import { SETTINGS_COLUMNS } from '../../forms/sharepoint/emailSettings.js';
import { PowerAppError, readPowerAppRecords, readUserSignature } from './dataverse.js';
import { planRefresh } from './planRefresh.js';
import { readCopies, saveLastRefresh } from './readRecords.js';
import { RECORDS_LIST_NAME, RECORD_COLUMNS, RECORD_VIEWS, toListItem } from './recordSchema.js';

const LISTS = [
  {
    title: RECORDS_LIST_NAME,
    description: 'IN / OUT / Request records copied from the IT Inventory Power App',
    columns: RECORD_COLUMNS,
  },
  { title: SIGNATURE_LIBRARY_NAME, description: 'Signature images from the asset checklists', library: true },
  {
    title: SETTINGS_LIST_NAME,
    description: 'IT Service Portal settings shared by everyone in IT',
    columns: SETTINGS_COLUMNS,
  },
];

const extensionOf = (bytes) => (bytes[0] === 0xff && bytes[1] === 0xd8 ? 'jpg' : 'png');

async function save(siteUrl, token, digest, body, id) {
  const base = `${listPath(RECORDS_LIST_NAME)}/items`;
  const response = await withRetry(() => spFetch(siteUrl, id ? `${base}(${Number(id)})` : base, {
    token,
    digest,
    method: 'POST',
    accept: ITEM_ACCEPT,
    body,
    headers: id ? { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' } : undefined,
  }));
  if (!response.ok) throw new Error(`SharePoint refused it (${response.status})`);
}

/**
 * One refresh: read the Power App, copy what is new or changed.
 *
 * Safe to stop and safe to repeat. Each record is saved on its own, so what
 * has landed stays, and whatever did not is simply still missing next time.
 * `signal` stops it between records, never halfway through one.
 *
 * `onStep({ text, done, total })` is what the dialog shows.
 */
export async function refreshRecords({
  siteUrl, getAppToken, getToken, signal, onStep = () => {}, now = Date.now,
}) {
  onStep({ text: 'Checking your access' });
  const appToken = await getAppToken();
  const { accessToken: token } = await getToken();

  onStep({ text: 'Reading the list' });
  const incoming = await readPowerAppRecords({
    token: appToken, signal, onCount: (n) => onStep({ text: `Reading the list, ${n} so far` }),
  });

  onStep({ text: 'Getting the portal ready' });
  let digest;
  try {
    digest = await provisionSchema(siteUrl, token, { lists: LISTS, views: RECORD_VIEWS });
  } catch (failure) {
    if (/\((401|403)\)/.test(failure.message)) {
      throw new PowerAppError('Your account can open the IT helpdesk site but not add to it, so the records have nowhere to go. Ask IT for edit access.');
    }
    throw failure;
  }
  const existing = await readCopies(siteUrl, token);
  if (!incoming.length && existing.length) {
    throw new PowerAppError('The Power App showed your account no records at all, so nothing was changed. Your access to it may have been limited.');
  }

  const plan = planRefresh(incoming, existing);
  const work = [...plan.add, ...plan.update];
  const folder = work.length ? await signatureFolder(siteUrl, token) : '';
  const failures = [];
  let added = 0;
  let updated = 0;

  /** The picture's place in SharePoint. On a failure the old one, if any, is kept and it is tried again next time. */
  const copySignature = async (record, readBytes, who, kept) => {
    try {
      const bytes = await readBytes();
      const name = `powerapp-${record.sourceId}-${who}.${extensionOf(bytes)}`;
      return { url: await uploadSignatureFile(siteUrl, token, digest, folder, bytes, name), pending: false };
    } catch (failure) {
      console.error('[In/Out records] Signature not copied:', failure);
      failures.push({ name: record.name, what: who === 'it' ? 'IT signature' : 'signature' });
      return { url: kept ?? '', pending: true };
    }
  };

  const copyOne = async ({ record, copy }) => {
    if (signal?.aborted) return;
    const nothing = { url: '', pending: false };
    const user = record.signed
      ? await copySignature(record, () => readUserSignature({ token: appToken, sourceId: record.sourceId }), 'employee', copy?.signatureUrl)
      : nothing;
    const it = record.itSignature
      ? await copySignature(record, async () => dataUrlToBytes(record.itSignature), 'it', copy?.itSignatureUrl)
      : nothing;

    try {
      await save(siteUrl, token, digest, toListItem(record, {
        signatureUrl: user.url, itSignatureUrl: it.url, signaturePending: user.pending || it.pending,
      }), copy?.id);
      if (copy) updated += 1;
      else added += 1;
    } catch (failure) {
      console.error('[In/Out records] Record not copied:', failure);
      failures.push({ name: record.name, what: 'record' });
    }
  };

  const progress = (done) => onStep({
    text: `Checking record ${plan.unchanged + done} of ${plan.total}`, done: plan.unchanged + done, total: plan.total,
  });
  progress(0);
  await runPool(work, copyOne, { onProgress: progress });

  let marked = 0;
  if (!signal?.aborted) {
    await runPool(plan.remove, async (copy) => {
      try {
        await save(siteUrl, token, digest, { NotInPowerApp: true }, copy.id);
        marked += 1;
      } catch {
        failures.push({ name: copy.name, what: 'record' });
      }
    });
    // Only a note of the time. Losing it must not make a good refresh read as a failed one.
    await saveLastRefresh({ siteUrl, token, digest, at: now() }).catch((failure) => {
      console.error('[In/Out records]', failure);
    });
  }

  return {
    added, updated, unchanged: plan.unchanged, marked, held: plan.held, failures, stopped: Boolean(signal?.aborted),
  };
}
