import { spFetch, listPath, ITEM_ACCEPT, getFormDigest } from '../../sharepoint/spClient.js';
import { ORG_SITE_URL } from '../../forms/orgDirectory.js';
import { DIRECTORY_LIST, mapColumns, planEmployeeNo, toPerson } from '../employee/employeeDirectory.js';

/**
 * HR's directory, on HR's site, with the signed-in person's own rights. The
 * portal's token covers the whole SharePoint domain, so whoever may open the
 * list there may read it here, and whoever may edit it there may edit it here.
 */
const LIST = listPath(DIRECTORY_LIST);

const readFailure = (status) => new Error(status === 401 || status === 403
  ? 'Your account cannot open HR’s directory. Ask HR for access to the Approval Directory list.'
  : `HR’s directory could not be read (${status}).`);

export async function readDirectory(token) {
  const fieldsResponse = await spFetch(ORG_SITE_URL,
    `${LIST}/fields?$select=Title,InternalName,StaticName,EntityPropertyName&$top=5000`, { token, accept: ITEM_ACCEPT });
  if (!fieldsResponse.ok) throw readFailure(fieldsResponse.status);
  const columns = mapColumns((await fieldsResponse.json()).value);
  if (!columns.email || !columns.employeeNo) {
    throw new Error('HR’s directory has no email or employee no. column.');
  }

  const select = ['Id', ...Object.values(columns).filter(Boolean)].join(',');
  const people = [];
  let url = `${ORG_SITE_URL}${LIST}/items?$select=${select}&$top=5000`;
  while (url) {
    const response = await spFetch('', url, { token, accept: ITEM_ACCEPT });
    if (!response.ok) throw readFailure(response.status);
    const data = await response.json();
    people.push(...(data.value ?? []).map((item) => toPerson(item, columns)));
    url = data['odata.nextLink'] ?? null;
  }
  return { columns, people };
}

const CHANGED = 'Someone changed this person in HR’s directory just now. Refresh and try again.';

/**
 * Save one person's number in HR's directory. The list is read again first,
 * and the write carries the row's version, so nobody's change is overwritten.
 * Never retried: a create that landed but answered late would add them twice.
 */
export async function saveEmployeeNo({
  token, email, name, employeeNo, expected,
}) {
  const { people, columns } = await readDirectory(token);
  const plan = planEmployeeNo({ people, columns, email, name, employeeNo, expected });
  if (plan.error) throw new Error(plan.error);
  if (plan.action === 'none') return plan.action;

  let path = `${LIST}/items`;
  let headers;
  if (plan.action === 'update') {
    path = `${LIST}/items(${plan.id})`;
    const row = await spFetch(ORG_SITE_URL, path, { token });
    if (!row.ok) throw readFailure(row.status);
    const item = (await row.json()).d ?? {};
    if (toPerson(item, columns).employeeNo !== String(expected ?? '').trim()) throw new Error(CHANGED);
    headers = { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': item.__metadata?.etag ?? '*' };
  }

  const digest = await getFormDigest(ORG_SITE_URL, token);
  const response = await spFetch(ORG_SITE_URL, path, {
    token, digest, method: 'POST', accept: ITEM_ACCEPT, body: plan.body, headers,
  });
  if (response.status === 412) throw new Error(CHANGED);
  if (response.status === 401 || response.status === 403) {
    throw new Error('Your account can read HR’s directory but not change it. Ask HR for edit rights on the Approval Directory list.');
  }
  if (!response.ok) throw new Error(`HR’s directory did not accept the change (${response.status}).`);
  return plan.action;
}
