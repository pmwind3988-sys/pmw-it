import { handleLogRecords } from '../server/serverLogHandler.js';

/** `/api/server-log` — reading the server log and adding old records. Needs the portal's sign-in. */
export default function handler(req, res) {
  return handleLogRecords(req, res);
}
