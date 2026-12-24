/**
 * Reading and adding to the server log, through the portal's own server. The
 * SharePoint token only proves who is asking (`server/serverLogHandler.js`).
 */
async function call(token, body) {
  // MSAL's whole answer sent by mistake reads "[object Object]" and is refused as if the person had no access.
  if (typeof token !== 'string' || !token) throw new TypeError('The server log needs the access token itself.');
  let response;
  try {
    response = await fetch('/api/server-log', {
      method: body ? 'POST' : 'GET',
      headers: { Authorization: `Bearer ${token}`, ...(body ? { 'Content-Type': 'application/json' } : null) },
      body: body ? JSON.stringify(body) : undefined,
      cache: 'no-store',
    });
  } catch {
    throw new Error('The portal could not be reached. Check the connection and try again.');
  }
  const answer = await response.json().catch(() => null);
  if (response.ok && answer) return answer;
  const error = new Error(answer?.error || `The server log could not be reached (${response.status}).`);
  error.fields = answer?.errors;
  throw error;
}

export const fetchLog = (token) => call(token);
export const addOldRecord = (token, record) => call(token, { ...record, action: 'add' });
export const editRecord = (token, record) => call(token, { ...record, action: 'edit' });
export const removeRecord = (token, ref) => call(token, { ref, action: 'remove' });
