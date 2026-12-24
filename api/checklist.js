import { handleOpenChecklist } from '../server/linkHandler.js';

/** `/api/checklist` — the open checklist's form. No sign-in; see `server/openChecklistApi.js`. */
export default function handler(req, res) {
  return handleOpenChecklist(req, res);
}
