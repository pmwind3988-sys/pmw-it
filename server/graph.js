import { ConflictError, LockedError } from './errors.js';
import { LINKS_LIST_NAME } from '../src/features/forms/links/linkSchema.js';
import {
  CHECKLIST_LIST_NAME, SIGNATURE_LIBRARY_NAME,
} from '../src/features/forms/sharepoint/checklistSchema.js';
import { HANDOVER_LIST_NAME } from '../src/features/assets/sharepoint/handoverSchema.js';
import { SETTINGS_LIST_NAME } from '../src/features/forms/links/emailSettings.js';

/**
 * SharePoint, reached through Microsoft Graph under the portal's OWN identity
 * rather than a signed-in person's.
 *
 * Graph and not SharePoint's REST API, because SharePoint REST refuses an
 * app-only token obtained with a client secret ("Unsupported app only token")
 * and would need a certificate. Graph takes the secret. The app is granted
 * `Sites.Selected` and write on the IThelpdesk site only — see
 * `docs/checklist-links-setup.md`.
 *
 * Exposes exactly the calls the link handlers and the mailer need, so the
 * fake in `fakeGraph.js` can stand in for it method for method.
 *
 * Sending mail needs one more permission than the rest: `Mail.Send`
 * (application), limited by an Exchange application access policy to the
 * one mailbox it sends from — see `docs/checklist-links-setup.md`.
 */

const GRAPH = 'https://graph.microsoft.com/v1.0';

export function createGraph({
  tenantId, clientId, clientSecret, siteUrl, fetchImpl = globalThis.fetch,
}) {
  let token = null;
  let tokenExpires = 0;
  const cache = new Map();

  async function accessToken() {
    if (token && Date.now() < tokenExpires) return token;

    const response = await fetchImpl(`https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/token`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({
        grant_type: 'client_credentials',
        client_id: clientId,
        client_secret: clientSecret,
        scope: 'https://graph.microsoft.com/.default',
      }),
    });
    if (!response.ok) {
      throw new Error(`Graph sign-in refused (${response.status}): ${await response.text()}`);
    }
    const data = await response.json();
    token = data.access_token;
    // A minute early, so a token never expires halfway through a submission.
    tokenExpires = Date.now() + (Number(data.expires_in) - 60) * 1000;
    return token;
  }

  async function call(path, { method = 'GET', body, headers = {}, raw = false } = {}) {
    const response = await fetchImpl(path.startsWith('http') ? path : `${GRAPH}${path}`, {
      method,
      headers: {
        Authorization: `Bearer ${await accessToken()}`,
        ...(body !== undefined && !raw ? { 'Content-Type': 'application/json' } : null),
        ...headers,
      },
      body: body === undefined ? undefined : (raw ? body : JSON.stringify(body)),
    });

    if (response.status === 412) throw new ConflictError();
    if (!response.ok) {
      const error = new Error(`Graph ${method} ${path} failed (${response.status}): ${await response.text()}`);
      error.status = response.status;
      throw error;
    }
    return response;
  }

  /** The site's own document library, addressed by a path inside it. */
  const docPath = async (path) => (
    `/sites/${await siteId()}/drive/root:/${path.split('/').map(encodeURIComponent).join('/')}:`
  );

  const orMissing = async (load, missing) => {
    try {
      return await load();
    } catch (error) {
      if (error.status === 404) return missing;
      throw error;
    }
  };

  const once = (key, load) => {
    if (!cache.has(key)) {
      cache.set(key, load().catch((error) => {
        cache.delete(key);
        throw error;
      }));
    }
    return cache.get(key);
  };

  const siteId = () => once('site', async () => {
    const { host, pathname } = new URL(siteUrl);
    const response = await call(`/sites/${host}:${pathname.replace(/\/$/, '')}?$select=id`);
    return (await response.json()).id;
  });

  // Looked up by display name once per instance: Graph addresses lists by id.
  const listId = (title) => once(`list:${title}`, async () => {
    const filter = encodeURIComponent(`displayName eq '${title.replace(/'/g, "''")}'`);
    const response = await call(`/sites/${await siteId()}/lists?$filter=${filter}&$select=id`);
    const found = (await response.json()).value?.[0];
    if (!found) throw new Error(`The list "${title}" does not exist yet — create a link from the portal first`);
    return found.id;
  });

  const signatureDrive = () => once('drive', async () => {
    const response = await call(`/sites/${await siteId()}/lists/${await listId(SIGNATURE_LIBRARY_NAME)}/drive?$select=id`);
    return (await response.json()).id;
  });

  const itemsPath = async (title) => `/sites/${await siteId()}/lists/${await listId(title)}/items`;
  const filePath = async (fileName) => `/drives/${await signatureDrive()}/root:/${encodeURIComponent(fileName)}:`;

  return {
    async findLink(code) {
      // `code` has already passed `isLinkCode`, so it holds no quote to escape.
      const filter = encodeURIComponent(`fields/Title eq '${code}'`);
      const response = await call(`${await itemsPath(LINKS_LIST_NAME)}?$expand=fields&$filter=${filter}&$top=1`, {
        // Title is not indexed on a fresh list; small lists answer regardless.
        headers: { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' },
      });
      const item = (await response.json()).value?.[0];
      return item ? { id: item.id, eTag: item.eTag, fields: item.fields } : null;
    },

    async updateLink(id, fields, { eTag } = {}) {
      await call(`${await itemsPath(LINKS_LIST_NAME)}/${id}/fields`, {
        method: 'PATCH',
        body: fields,
        headers: eTag ? { 'If-Match': eTag } : {},
      });
    },

    async createLink(fields) {
      await call(await itemsPath(LINKS_LIST_NAME), { method: 'POST', body: { fields } });
    },

    async createChecklist(fields) {
      const response = await call(await itemsPath(CHECKLIST_LIST_NAME), {
        method: 'POST',
        body: { fields },
      });
      return { id: (await response.json()).id };
    },

    async updateChecklist(id, fields) {
      await call(`${await itemsPath(CHECKLIST_LIST_NAME)}/${id}/fields`, {
        method: 'PATCH',
        body: fields,
      });
    },

    async uploadSignature(fileName, bytes) {
      const response = await call(`${await filePath(fileName)}/content`, {
        method: 'PUT',
        body: bytes,
        raw: true,
        headers: { 'Content-Type': 'image/png' },
      });
      const data = await response.json();
      // Stored server-relative, like a signature saved from inside the portal.
      return { serverRelativeUrl: decodeURIComponent(new URL(data.webUrl).pathname) };
    },

    /**
     * The employee's signature onto one till handover row, in `field`
     * (IssueSignature or ReturnSignature) — only where none is there yet.
     * Returns whether it wrote.
     */
    async signHandover(id, field, url) {
      const path = `${await itemsPath(HANDOVER_LIST_NAME)}/${encodeURIComponent(id)}`;
      const response = await call(`${path}?$expand=fields($select=${field})`);
      const current = (await response.json()).fields?.[field];
      if (String(current ?? '').trim()) return false;
      await call(`${path}/fields`, { method: 'PATCH', body: { [field]: url } });
      return true;
    },

    /** One link row by its item id, in the same shape as `findLink`. */
    async getLink(id) {
      try {
        const response = await call(`${await itemsPath(LINKS_LIST_NAME)}/${encodeURIComponent(id)}?$expand=fields`);
        const item = await response.json();
        return { id: item.id, eTag: item.eTag, fields: item.fields };
      } catch (error) {
        if (/(404)/.test(String(error?.message))) return null;
        throw error;
      }
    },

    /**
     * One value from `IT Portal Settings`, or null when nobody has saved it —
     * including when the list itself does not exist yet.
     */
    async readSetting(key) {
      let path;
      try {
        path = await itemsPath(SETTINGS_LIST_NAME);
      } catch {
        return null;
      }
      // `key` is one of this app's constants, never a visitor's input.
      const filter = encodeURIComponent(`fields/Title eq '${key.replace(/'/g, "''")}'`);
      const response = await call(`${path}?$expand=fields($select=Title,SettingValue)&$filter=${filter}&$top=1`, {
        headers: { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' },
      });
      return (await response.json()).value?.[0]?.fields?.SettingValue ?? null;
    },

    /**
     * An email from `from` (a mailbox the app may send as). `attachments` are
     * `{ name, contentType, bytes, contentId }`; one with a `contentId` is
     * inline, which is how the signature shows in the body.
     */
    async sendMail({ from, to, subject, html, attachments = [] }) {
      await call(`/users/${encodeURIComponent(from)}/sendMail`, {
        method: 'POST',
        body: {
          message: {
            subject,
            body: { contentType: 'HTML', content: html },
            toRecipients: to.map((address) => ({ emailAddress: { address } })),
            attachments: attachments.map((file) => ({
              '@odata.type': '#microsoft.graph.fileAttachment',
              name: file.name,
              contentType: file.contentType,
              contentBytes: Buffer.from(file.bytes).toString('base64'),
              ...(file.contentId ? { isInline: true, contentId: file.contentId } : {}),
            })),
          },
          saveToSentItems: true,
        },
      });
    },

    /** `{ eTag, bytes, webUrl }` of a file in the document library, or null. */
    async readDocument(path) {
      return orMissing(async () => {
        const base = await docPath(path);
        // The eTag first: if the file changes before its content is read, the
        // save that follows is refused and tried again, never blindly kept.
        const meta = await (await call(`${base}?$select=eTag,webUrl`)).json();
        const content = await call(`${base}/content`);
        return { eTag: meta.eTag, webUrl: meta.webUrl, bytes: new Uint8Array(await content.arrayBuffer()) };
      }, null);
    },

    /**
     * Saves a file, making its folders. With an `eTag` it replaces exactly
     * that version; without one the file must not exist yet. Either way a
     * mismatch is a ConflictError, and a file open in Excel a LockedError.
     * Through an upload session, because that is the upload Graph documents
     * `If-Match` for.
     */
    async writeDocument(path, bytes, { eTag } = {}) {
      const refused = (status) => {
        if (status === 409 || status === 412) return new ConflictError('The file changed while it was being saved');
        if (status === 423) return new LockedError();
        return null;
      };
      let session;
      try {
        session = await (await call(`${await docPath(path)}/createUploadSession`, {
          method: 'POST',
          body: { item: { '@microsoft.graph.conflictBehavior': eTag ? 'replace' : 'fail' } },
          headers: eTag ? { 'If-Match': eTag } : {},
        })).json();
      } catch (error) {
        throw refused(error.status) ?? error;
      }
      // The upload address carries its own permission; a token must not be sent to it.
      const response = await fetchImpl(session.uploadUrl, {
        method: 'PUT',
        headers: { 'Content-Range': `bytes 0-${bytes.length - 1}/${bytes.length}` },
        body: bytes,
      });
      if (!response.ok) {
        throw refused(response.status) ?? new Error(`Saving ${path} failed (${response.status}): ${await response.text()}`);
      }
    },

    /** File names in a folder of the document library; none when it does not exist. */
    async listDocuments(folder) {
      return orMissing(async () => {
        const response = await call(`${await docPath(folder)}/children?$select=name&$top=200`);
        return (await response.json()).value.map((file) => file.name);
      }, []);
    },

    async deleteDocument(path) {
      await orMissing(async () => { await call((await docPath(path)).slice(0, -1), { method: 'DELETE' }); });
    },

    async readSignature(fileName) {
      try {
        const response = await call(`${await filePath(fileName)}/content`);
        return new Uint8Array(await response.arrayBuffer());
      } catch {
        return null;
      }
    },
  };
}
