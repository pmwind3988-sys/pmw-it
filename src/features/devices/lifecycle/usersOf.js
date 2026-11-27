import { stintsOf, currentStint } from './stints.js';
import { inFleet, statusOf, SPARE, RETIRED } from './status.js';

const ended = (stint) => stint.endedOn !== null && stint.endedOn !== undefined;
const same = (a, b) => String(a ?? '').trim().toLowerCase() === String(b ?? '').trim().toLowerCase();

/** What "Current user" says when nobody has the machine. */
const noneReason = (device) => {
  if (statusOf(device) === SPARE) return 'In the IT Stash';
  if (statusOf(device) === RETIRED) return 'Retired';
  return 'Not assigned to anyone';
};

/**
 * Who has this machine now and who had it before, for the (i) dialog.
 * `current` is null when it is in the stash, retired or has no owner;
 * `previous` is the latest ended stint of somebody else, or null.
 */
export function usersOf(device, stints = []) {
  const name = String(device?.owner ?? '').trim();
  const open = inFleet(device) && name ? currentStint(device, stints) : null;
  const current = inFleet(device) && name
    ? { name, since: open?.assignedOn ?? null, sinceApprox: Boolean(open?.assignedOnApprox) }
    : null;
  const before = stintsOf(device.id, stints)
    .find((stint) => ended(stint) && stint.owner && !(current && same(stint.owner, current.name)));
  const previous = before
    ? { name: before.owner, from: before.assignedOn ?? null, to: before.endedOn ?? null }
    : null;
  return { current, previous, noneReason: current ? '' : noneReason(device) };
}
