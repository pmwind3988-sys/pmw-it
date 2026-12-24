import { handleLogForm } from '../../server/serverLogHandler.js';

/** `/api/log/:code` — the server log's public form. No sign-in; see `server/serverLogHandler.js`. */
export default function handler(req, res) {
  return handleLogForm(req, res, String(req.query?.code ?? ''));
}
