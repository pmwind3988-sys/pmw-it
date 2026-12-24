import { servicesFromEnv, send, readBody } from './linkHandler.js';
import { claimsOf, bearer } from './mailHandler.js';

/**
 * HTTP around `createServerLogApi`.
 *
 * `/api/log/<code>` is the public form: no sign-in, it can check the link and
 * add one visit, and it never answers with a record.
 *
 * `/api/server-log` is the portal's: reading the log, and adding, editing
 * and removing records (`action` in a POST; none means add).
 * It needs the person's SHAREPOINT token, and SharePoint itself says what they
 * may do on the IT helpdesk site: whoever can open the site may read the log,
 * whoever can edit it may change it. The server's own identity can do both for
 * anybody, so without this check any sign-in in the company could.
 */

const SHAREPOINT_APP = '00000003-0000-0ff1-ce00-000000000000';
// SP.PermissionKind 3, EditListItems, as a bit of the low half.
const EDIT_ITEMS = 0x4;

export function createSiteCaller({
  tenantId, portalClientId, siteUrl, fetchImpl = globalThis.fetch, now = Date.now,
}) {
  return async function verifyCaller(token) {
    const claims = token && tenantId && portalClientId ? claimsOf(token) : null;
    if (!claims) return null;
    const audience = String(claims.aud ?? '').replace(/\/$/, '');
    if (claims.tid !== tenantId) return null;
    if ((claims.appid ?? claims.azp) !== portalClientId) return null;
    if (audience !== SHAREPOINT_APP && audience !== new URL(siteUrl).origin) return null;
    if (Number(claims.exp) * 1000 <= now()) return null;

    // The claims are only believed because SharePoint accepts the token here.
    const response = await fetchImpl(
      `${siteUrl.replace(/\/$/, '')}/_api/web?$select=EffectiveBasePermissions,CurrentUser/Title&$expand=CurrentUser`,
      { headers: { Authorization: `Bearer ${token}`, Accept: 'application/json;odata=nometadata' } },
    ).catch(() => null);
    if (!response?.ok) {
      console.warn(`[server-log] SharePoint refused the caller's token (${response?.status ?? 'no answer'})`);
      return null;
    }
    const web = await response.json();
    return {
      name: web.CurrentUser?.Title || claims.name || 'IT',
      canAdd: (Number(web.EffectiveBasePermissions?.Low ?? 0) & EDIT_ITEMS) !== 0,
    };
  };
}

const UNAVAILABLE = 'The server log cannot be reached right now. Please try again in a moment.';

async function answer(req, res, services, routes) {
  if (!services) {
    send(res, 503, { error: 'The portal server is not set up yet. Please let IT know.' });
    return;
  }
  const route = routes[req.method];
  if (!route) {
    res.setHeader('Allow', Object.keys(routes).join(', '));
    send(res, 405, { error: 'Method not allowed' });
    return;
  }
  try {
    let input;
    if (req.method === 'POST') {
      try {
        input = await readBody(req);
      } catch {
        send(res, 400, { error: 'The form could not be read. Please try again.' });
        return;
      }
    }
    const { status, body } = await route(input);
    send(res, status, body);
  } catch (error) {
    console.error('[server-log] request failed', error);
    send(res, 502, { error: UNAVAILABLE });
  }
}

export function handleLogForm(req, res, code, { services, env = process.env } = {}) {
  const ready = services ?? servicesFromEnv(env);
  return answer(req, res, ready, {
    GET: () => ready.log.open(code),
    POST: (input) => ready.log.submit(code, input),
  });
}

export function handleLogRecords(req, res, { services, verifyCaller, env = process.env } = {}) {
  const ready = services ?? servicesFromEnv(env);
  const asCaller = (run) => async (input) => {
    const caller = await (verifyCaller ?? createSiteCaller(ready.config))(bearer(req));
    if (!caller) {
      return { status: 401, body: { error: 'Your access to the IT helpdesk site could not be confirmed. Reload the page and try again.' } };
    }
    return run(caller, input);
  };
  return answer(req, res, ready, {
    GET: asCaller(async (caller) => {
      const { status, body } = await ready.log.list();
      return { status, body: { ...body, canAdd: caller.canAdd } };
    }),
    POST: asCaller((caller, input) => {
      if (!caller.canAdd) {
        return { status: 403, body: { error: 'You need edit rights on the IT helpdesk site to change the log.' } };
      }
      const act = { add: ready.log.add, edit: ready.log.edit, remove: ready.log.remove }[input?.action ?? 'add'];
      return act ? act(input, caller) : { status: 400, body: { error: 'Unknown action' } };
    }),
  });
}
