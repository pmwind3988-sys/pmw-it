import { spFetch, listPath, ITEM_ACCEPT } from '../../sharepoint/spClient.js';
import { withRetry } from '../../sharepoint/writePool.js';
import { provisionSchema } from '../../sharepoint/provision.js';
import { estimateKey, layerOf, cleanCount } from '../map/estimates.js';

/**
 * "+ Estimate" rows: machines IT knows of but has not listed, as a number of
 * laptops and PCs on a layer of Places (map/estimates.js). Their own list, so
 * an estimate can never be mistaken for a machine in IT Device List.
 */
export const ESTIMATES_LIST_NAME = 'IT Device Estimates';

export const ESTIMATE_COLUMNS = [
  { StaticName: 'Region', Title: 'Region', kind: 'text' },
  { StaticName: 'Location', Title: 'Location', kind: 'text' },
  { StaticName: 'Department', Title: 'Department', kind: 'text' },
  // 'stash' for an estimate on a region's IT Stash; blank for a region, site or department.
  { StaticName: 'Place', Title: 'Place', kind: 'text' },
  { StaticName: 'Label', Title: 'Label', kind: 'text' },
  { StaticName: 'Laptops', Title: 'Laptops', kind: 'number' },
  { StaticName: 'Desktops', Title: 'PCs', kind: 'number' },
  { StaticName: 'Note', Title: 'Note', kind: 'note' },
  { StaticName: 'SetBy', Title: 'Set By', kind: 'text' },
  { StaticName: 'SetOn', Title: 'Set On', kind: 'datetime' },
];

export function toEstimateItem(estimate, { setBy = '', now = Date.now() } = {}) {
  const layer = layerOf(estimate);
  const label = String(estimate.label ?? '').trim();
  return {
    // Readable in SharePoint itself: "Winabumi › WINABUMI › Sarawak · Company Z".
    Title: (layer.place ? `${layer.region} › IT Stash` : [layer.region, layer.location, layer.department].filter(Boolean).join(' › '))
      + (label ? ` · ${label}` : ''),
    Region: layer.region,
    Location: layer.location,
    Department: layer.department,
    Place: layer.place,
    Label: label,
    Laptops: cleanCount(estimate.laptops),
    Desktops: cleanCount(estimate.desktops),
    Note: String(estimate.note ?? '').trim(),
    SetBy: setBy,
    SetOn: new Date(now).toISOString(),
  };
}

export function fromEstimateItem(row) {
  return {
    id: row.Id ?? row.ID ?? null,
    region: row.Region ?? '',
    location: row.Location ?? '',
    department: row.Department ?? '',
    place: row.Place ?? '',
    label: row.Label ?? '',
    laptops: cleanCount(row.Laptops),
    desktops: cleanCount(row.Desktops),
    note: row.Note ?? '',
    setBy: row.SetBy ?? '',
    setOn: row.SetOn ? new Date(row.SetOn).getTime() : null,
  };
}

/** Every estimate; none at all (not an error) before the first one is saved. */
export async function readEstimates(siteUrl, token) {
  const response = await spFetch(siteUrl, `${listPath(ESTIMATES_LIST_NAME)}/items?$top=2000`, { token });
  if (response.status === 404) return [];
  if (!response.ok) throw new Error(`Could not read the estimates (${response.status})`);
  const data = await response.json();
  return (data.d?.results ?? []).map(fromEstimateItem);
}

/**
 * What saving one estimate does, given what is already saved. Pure.
 * Same layer and label as one already there: that one is UPDATED (or removed,
 * if both numbers are now 0). Otherwise a new row, unless it is all zeros.
 */
export function planEstimateSave(estimate, existing) {
  const key = estimateKey(estimate);
  // Editing an estimate may change its label: the row being edited is the one with its id.
  const same = (estimate.id != null ? existing.find((e) => e.id === estimate.id) : null)
    ?? existing.find((e) => estimateKey(e) === key) ?? null;
  const clash = existing.find((e) => estimateKey(e) === key && e.id !== same?.id);
  if (clash) return { refusal: `There is already an estimate called "${clash.label || 'no label'}" here. Change that one instead.` };
  const empty = cleanCount(estimate.laptops) + cleanCount(estimate.desktops) === 0;
  if (empty) return same ? { action: 'delete', id: same.id } : { refusal: 'Enter how many laptops or PCs.' };
  return same ? { action: 'update', id: same.id } : { action: 'insert' };
}

export async function saveEstimate({
  siteUrl, token, estimate, existing, setBy, now = Date.now(),
}) {
  const plan = planEstimateSave(estimate, existing);
  if (plan.refusal) throw new Error(plan.refusal);

  const digest = await provisionSchema(siteUrl, token, {
    lists: [{
      title: ESTIMATES_LIST_NAME,
      description: 'Machines known about but not yet listed, added to a region, site or department on Places',
      columns: ESTIMATE_COLUMNS,
    }],
  });
  const items = `${listPath(ESTIMATES_LIST_NAME)}/items`;
  const send = (path, body, method) => withRetry(() => spFetch(siteUrl, path, {
    token, digest, method: 'POST', accept: ITEM_ACCEPT, body,
    ...(method ? { headers: { 'X-HTTP-Method': method, 'IF-MATCH': '*' } } : {}),
  }));

  let response;
  if (plan.action === 'delete') response = await send(`${items}(${plan.id})`, undefined, 'DELETE');
  else if (plan.action === 'update') response = await send(`${items}(${plan.id})`, toEstimateItem(estimate, { setBy, now }), 'MERGE');
  else response = await send(items, toEstimateItem(estimate, { setBy, now }));

  if (response.status === 403) throw new Error('You do not have edit rights on the IT Device Estimates list. Ask IT.');
  if (!response.ok) throw new Error(`Could not save the estimate (${response.status})`);
  return plan.action;
}

