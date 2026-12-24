/** One call to the portal's server: `{ status, body }`. Throws only when offline. */
export async function request(path, options) {
  const response = await fetch(path, {
    ...options,
    headers: { Accept: 'application/json', ...(options?.body ? { 'Content-Type': 'application/json' } : null) },
    cache: 'no-store',
    referrerPolicy: 'no-referrer',
  });
  let body = {};
  try {
    body = await response.json();
  } catch {
    // An answer that is not JSON is the host failing, not the form.
  }
  return { status: response.status, body };
}
