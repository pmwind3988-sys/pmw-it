import { fromPowerApp } from './recordModel.js';

/**
 * Reading the "IT Inventory" Power App's own table, as the signed-in person.
 * Reading only: nothing here can change the Power App.
 */

export const DATAVERSE_URL = 'https://org07dd3269.crm5.dynamics.com';
export const DATAVERSE_REQUEST = { scopes: [`${DATAVERSE_URL}/user_impersonation`] };

const TABLE = `${DATAVERSE_URL}/api/data/v9.2/cr336_itassetinouts`;
const FIELDS = [
  'itassetinoutid', 'name', 'employeeno', 'position', 'entity', 'type', 'datesubmitted',
  'laptop', 'mouse', 'monitor', 'keyboard', 'speaker', 'earphone', 'phonesimcard', 'lockerkey',
  'itemrequest1', 'itemrequest2', 'itemrequest3', 'quantity1', 'quantity2', 'quantity3',
  'serialnumbers', 'remarks', 'itsignature', 'usersignatureid',
].map((name) => `cr336_${name}`).concat('versionnumber'); // Without it no change is ever noticed.

/** Said in words somebody can act on; `message` is shown as it is. */
export class PowerAppError extends Error {}

/** What a refused or failed permission request means for the person who pressed Refresh. */
export function explainTokenFailure(error) {
  const text = `${error?.errorCode ?? ''} ${error?.errorMessage ?? ''} ${error?.message ?? ''}`;
  if (/AADSTS(65001|650057|65005|500011|90094)|consent_required|invalid_resource/i.test(text)) {
    return 'The portal is not allowed to read the Power App yet. An administrator has to add that permission in Azure once.';
  }
  if (/timed.?out|timeout|network|fetch/i.test(text)) {
    return 'Microsoft did not answer in time. Check the connection and try again.';
  }
  if (/interaction_required|login_required|AADSTS/i.test(text)) {
    return 'Microsoft wants you to sign in again before the Power App can be read. Sign out of the portal, sign in, then try again.';
  }
  return 'Access to the Power App could not be checked. Try again in a moment.';
}

function explainStatus(status) {
  if (status === 401 || status === 403) {
    return 'Your account cannot read the Power App\'s records. Ask whoever owns the "IT Inventory" app to give you access.';
  }
  if (status === 404) return 'The Power App\'s list was not found. It may have been moved or renamed.';
  if (status === 429) return 'The Power App is busy. Wait a minute and try again.';
  return `The Power App could not be read (${status}). Try again in a moment.`;
}

async function get(url, { token, signal, prefer, accept = 'application/json' }) {
  const headers = { Accept: accept, Authorization: `Bearer ${token}` };
  if (prefer) headers.Prefer = prefer;
  try {
    return await fetch(url, { headers, signal });
  } catch (failure) {
    if (failure.name === 'AbortError') throw failure;
    throw new PowerAppError('The Power App could not be reached. Check the connection and try again.');
  }
}

/** Every record, or an error: a list cut short is never handed back as if it were whole. */
export async function readPowerAppRecords({ token, signal, onCount }) {
  const rows = [];
  let url = `${TABLE}?$select=${FIELDS.join(',')}`;

  while (url) {
    const response = await get(url, {
      token,
      signal,
      prefer: 'odata.maxpagesize=500,odata.include-annotations="OData.Community.Display.V1.FormattedValue"',
    });
    if (!response.ok) throw new PowerAppError(explainStatus(response.status));

    const data = await response.json();
    if (!Array.isArray(data.value)) throw new PowerAppError('The Power App answered with something that is not a list. Try again in a moment.');
    rows.push(...data.value);
    onCount?.(rows.length);

    url = data['@odata.nextLink'] ?? null;
    // The next page is asked for with the same token, so it may only be the same service.
    if (url && !url.startsWith(`${DATAVERSE_URL}/`)) throw new PowerAppError('The Power App sent the next page from an unexpected address.');
  }

  return rows.map(fromPowerApp);
}

/** The signature at its full size. The list itself only carries a thumbnail. */
export async function readUserSignature({ token, signal, sourceId }) {
  const response = await get(`${TABLE}(${sourceId})/cr336_usersignature/$value?size=full`, {
    token, signal, accept: 'application/octet-stream',
  });
  if (!response.ok || response.status === 204) throw new PowerAppError(explainStatus(response.status));
  const bytes = new Uint8Array(await response.arrayBuffer());
  if (!bytes.length) throw new PowerAppError('The signature came back empty.');
  return bytes;
}
