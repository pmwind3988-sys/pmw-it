import { spFetch, listPath, ITEM_ACCEPT } from '../../sharepoint/spClient.js';
import { provisionLists } from './provisionLists.js';
import {
  DEVICE_LIST_NAME, CHANGE_LIST_NAME, V2_FIELDS, toListItem,
} from './deviceSchema.js';
import { readAllDevices } from './readDevices.js';
import { readAssignments } from './readAssignments.js';
import { diffDevice } from './diffDevice.js';
import { stintWrites, writeStints, lifecycleItem } from './writeLifecycle.js';
import { runPool, withRetry } from '../../sharepoint/writePool.js';
import { formatMYT } from '../../../utils/malaysiaTime.js';
import { matchIncoming, SKIPPED_KINDS } from '../lifecycle/matchIncoming.js';
import { replacementsFor, ANSWERS } from '../lifecycle/replacements.js';
import { planLifecycle, ACTIONS } from '../lifecycle/planLifecycle.js';
import { currentStint } from '../lifecycle/stints.js';
import { inFleet, IN_USE } from '../lifecycle/status.js';
import { cleanLocation } from '../map/locations.js';
import { scanRank } from '../derive/deriveScanInfo.js';
import { withPreviousName } from '../previousNames.js';
import { resolveDetectedEmail } from '../employee/detectedEmail.js';

/**
 * A field somebody corrected by hand outranks what the scan file says about
 * it. Without this the Edit button in the register would be a trap: the next
 * import of the same unchanged file would silently undo the correction.
 *
 * Only the named fields are held back, and the list itself is carried forward
 * so that updating anything else does not wipe it.
 */
export function applyManualOverrides(incoming, existing) {
  const manual = existing?.manualFields;
  if (!Array.isArray(manual) || !manual.length) return incoming;

  const merged = { ...incoming, manualFields: manual };
  for (const field of manual) {
    // A name left over from a field that no longer exists is skipped rather
    // than writing `undefined` over a real value.
    if (field in existing) merged[field] = existing[field];
  }
  return merged;
}

/**
 * A report from an OLDER scan knows nothing of the version 2 blocks, so its
 * licence, hardware and software fields are empty, not "removed". Writing them
 * would blank what a v2 scan stored, and every machine scanned before its
 * re-import would lose its Office and Windows licence detail. So a report
 * ranked below the stored one keeps the stored version 2 fields, scan version
 * included, which then still says what those fields came from.
 *
 * Only what the lower report left EMPTY is carried: a basic scan after a full
 * one still brings its own licences and software list, and loses only the
 * serials and drives that cmd cannot read.
 *
 * A report of the same or a higher rank writes as normal.
 */
const saidNothing = (value) => value == null || value === '' || value === 'Unknown'
  || (Array.isArray(value) && value.length === 0);

export function carryV2Fields(incoming, existing) {
  if (!existing) return incoming;
  if (scanRank(incoming.scanVersion) >= scanRank(existing.scanVersion)) return incoming;

  const merged = { ...incoming, scanVersion: existing.scanVersion };
  for (const key of V2_FIELDS) {
    if (saidNothing(incoming[key])) merged[key] = existing[key] ?? null;
  }
  return merged;
}

const ownerKey = (owner) => String(owner ?? '').trim().replace(/\s+/g, ' ').toLowerCase();

/**
 * Pure: every decision an import makes, in one place, so all of it is
 * testable without a token. Replaces planSync, which matched by name only.
 */
export function planImport(incoming, existing, {
  stints = [], answers = {}, targets = {}, now = Date.now(), recordedBy = '',
} = {}) {
  const matches = matchIncoming(incoming, existing, targets);
  const prompts = replacementsFor(matches, existing);
  const inserts = [];
  const updates = [];
  const changeRows = [];
  const stintOps = [];
  const retirements = [];
  const skipped = [];

  const replacing = new Set(prompts
    .filter((prompt) => answers[prompt.key] && answers[prompt.key] !== ANSWERS.KEEP)
    .map((prompt) => prompt.sourceFileName));

  for (const match of matches) {
    const { existing: row, kind } = match;
    // A location typed in the review grid is stored as an upper-case code.
    const device = { ...match.device, location: cleanLocation(match.device.location) };
    const on = device.scannedOn ?? now;
    const holder = { owner: device.owner, location: device.location ?? null, department: device.department ?? null };

    if (SKIPPED_KINDS.has(kind)) {
      skipped.push({ computerName: device.computerName, reason: match.note });
      continue;
    }

    if (!row) {
      const insertKey = `insert:${inserts.length}`;
      inserts.push({
        key: insertKey,
        computerName: device.computerName,
        // A masterlist row for somebody who left arrives as Spare; everything else starts in use.
        body: toListItem({ ...device, status: device.status ?? IN_USE, statusChangedOn: on }),
      });
      if (device.owner) {
        stintOps.push({
          computerName: device.computerName,
          workKey: insertKey,
          deviceId: null,
          close: null,
          open: {
            deviceId: null, computerName: device.computerName, ...holder,
            assignedOn: on, assignedOnApprox: !replacing.has(device.sourceFileName),
            endedOn: null, endReason: null, note: null, recordedBy,
          },
        });
      }
      continue;
    }

    // An older report carries no location or serial; it must not erase them.
    const carried = {
      ...device,
      location: device.location ?? row.location ?? null,
      serialNumber: device.serialNumber ?? row.serialNumber ?? null,
    };
    let resolved = applyManualOverrides(carryV2Fields(carried, row), row);
    // A report never knows the names a machine had; the row does. A serial
    // match under a new Windows name is a rename too, and keeps the old one.
    resolved.previousNames = withPreviousName(row.previousNames, row.computerName, resolved.computerName);
    const wasActive = inFleet(row);
    // A report scanned before the machine went to the stash or the graveyard
    // describes it as it was; it updates the specs but does not bring it back.
    const older = !wasActive && row.statusChangedOn !== null && row.statusChangedOn !== undefined
      && on <= row.statusChangedOn;
    if (older) {
      resolved.owner = row.owner ?? '';
      resolved.department = row.department ?? null;
      if ('ownerSource' in row) resolved.ownerSource = row.ownerSource;
      resolved.status = row.status ?? null;
      resolved.statusChangedOn = row.statusChangedOn;
    } else {
      resolved.status = wasActive ? (row.status ?? null) : IN_USE;
      if (!wasActive) resolved.statusChangedOn = on;
    }

    // After the owner is settled: a new owner drops an email typed for the old one.
    resolved = resolveDetectedEmail(resolved, row);

    const changes = diffDevice(row, resolved);
    const updateKey = changes.length ? `update:${row.id}` : null;
    if (changes.length) {
      updates.push({ key: updateKey, computerName: device.computerName, id: row.id, body: toListItem(resolved) });
      for (const change of changes) changeRows.push({ computerName: device.computerName, deviceId: row.id, ...change });
    }

    const who = { owner: resolved.owner, location: resolved.location ?? null, department: resolved.department ?? null };
    const startFor = () => ({
      deviceId: row.id, computerName: resolved.computerName, ...who,
      assignedOn: on, assignedOnApprox: false, endedOn: null, endReason: null, note: null, recordedBy,
    });

    if (wasActive && resolved.owner && ownerKey(row.owner) !== ownerKey(resolved.owner)) {
      const stint = currentStint(row, stints);
      stintOps.push({
        computerName: resolved.computerName,
        workKey: updateKey,
        deviceId: row.id,
        close: stint ? { stint, endedOn: on, endReason: 'Reassigned', note: null } : null,
        open: startFor(),
      });
    } else if (!wasActive && !older && resolved.owner) {
      stintOps.push({ computerName: resolved.computerName, workKey: updateKey, deviceId: row.id, close: null, open: startFor() });
    }
  }

  const handled = new Set();
  for (const prompt of prompts) {
    const answer = answers[prompt.key];
    if (!answer || answer === ANSWERS.KEEP || handled.has(prompt.old.id)) continue;
    handled.add(prompt.old.id);

    const old = existing.find((row) => row.id === prompt.old.id);
    const incomingScan = incoming.find((device) => device.sourceFileName === prompt.sourceFileName);
    const plan = planLifecycle({
      device: old,
      stints,
      action: answer === ANSWERS.RETIRE ? ACTIONS.RETIRE : ACTIONS.TO_STASH,
      input: { endReason: 'Replaced', on: incomingScan?.scannedOn ?? now },
      now,
      recordedBy,
    });
    if (plan.refusal) continue;

    retirements.push({ key: `retire:${old.id}`, id: old.id, computerName: old.computerName, body: lifecycleItem(plan.fields), changes: plan.changes });
    stintOps.push({
      computerName: old.computerName, workKey: `retire:${old.id}`, deviceId: old.id, close: plan.close, open: null,
    });
  }

  return { matches, prompts, inserts, updates, changeRows, stintOps, retirements, skipped };
}

const itemPath = (listName) => `${listPath(listName)}/items`;

/**
 * Progress is reported as `{ phase, done, total }` rather than a bare pair,
 * because the row writes are the short part. A first run spends over a minute
 * provisioning ~70 columns before the first row moves, and a bar that sits at
 * "0 of 3" throughout is indistinguishable from a hang.
 */
export async function syncDevices({
  siteUrl, token, devices, changedBy, onProgress, answers = {}, targets = {},
}) {
  const report = (phase, done = 0, total = 0) => onProgress?.({ phase, done, total });

  report('provisioning');
  const digest = await provisionLists(siteUrl, token, {
    onProgress: (done, total) => report('provisioning', done, total),
  });

  report('reading');
  const existing = await readAllDevices(siteUrl, token);
  const stints = await readAssignments(siteUrl, token);
  const plan = planImport(devices, existing, {
    stints, answers, targets, recordedBy: changedBy ?? '',
  });

  const post = (path, body) =>
    withRetry(() => spFetch(siteUrl, path, { token, digest, method: 'POST', body, accept: ITEM_ACCEPT }));
  const merge = (id, body) =>
    withRetry(() => spFetch(siteUrl, `${itemPath(DEVICE_LIST_NAME)}(${id})`, {
      token, digest, method: 'POST', body, accept: ITEM_ACCEPT,
      // A SharePoint update is a POST wearing these two headers.
      headers: { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' },
    }));

  const work = [
    ...plan.inserts.map((entry) => ({ ...entry, action: 'insert' })),
    ...plan.updates.map((entry) => ({ ...entry, action: 'update' })),
    ...plan.retirements.map((entry) => ({ ...entry, action: 'retire' })),
  ];

  report('writing', 0, work.length);
  const results = await runPool(
    work,
    async (entry) => {
      const response = entry.action === 'insert'
        ? await post(itemPath(DEVICE_LIST_NAME), entry.body)
        : await merge(entry.id, entry.body);
      if (!response.ok) throw new Error(`${response.status}: ${await response.text()}`);
      if (entry.action !== 'insert') return { id: entry.id };
      const created = await response.json().catch(() => ({}));
      return { id: created?.Id ?? created?.d?.Id ?? null };
    },
    { concurrency: 4, onProgress: (done, total) => report('writing', done, total) },
  );

  // A new machine's first stint can only point at it once SharePoint has
  // given the row an id; a machine whose row failed gets no history at all.
  // Keyed by the work entry, never by computer name: a replaced machine and
  // its successor can share a name, and one's success must not vouch for the
  // other's write.
  const idOf = new Map();
  const landed = new Set();
  results.forEach((result, index) => {
    if (result.error) return;
    landed.add(work[index].key);
    if (work[index].action === 'insert') idOf.set(work[index].key, result.value?.id ?? null);
  });

  let stintsWritten = 0;
  let stintFailures = 0;
  for (const op of plan.stintOps) {
    // A null workKey means the row needed no write (nothing about it changed).
    if (op.workKey && !landed.has(op.workKey)) continue;
    const deviceId = op.deviceId ?? idOf.get(op.workKey);
    if (deviceId === null || deviceId === undefined) {
      stintFailures += 1;
      continue;
    }
    const writes = stintWrites({ close: op.close, open: op.open ? { ...op.open, deviceId } : null });
    try {
      await writeStints({ siteUrl, token, digest, writes });
      stintsWritten += writes.length;
    } catch {
      stintFailures += 1;
    }
  }

  const retirementRows = plan.retirements.flatMap((entry) => entry.changes.map((change) => ({
    computerName: entry.computerName, deviceId: entry.id, ...change,
  })));
  const changeRows = [...plan.changeRows, ...retirementRows];

  const changedOn = Date.now();
  if (changeRows.length) report('logging', 0, changeRows.length);
  const changeResults = await runPool(changeRows, async (row) => {
    const response = await post(itemPath(CHANGE_LIST_NAME), {
      Title: row.computerName,
      DeviceId: row.deviceId ?? null,
      FieldName: row.fieldName,
      OldValue: row.oldValue,
      NewValue: row.newValue,
      ChangeType: row.changeType,
      ChangedOn: new Date(changedOn).toISOString(),
      ChangedOnMYT: formatMYT(changedOn, 'datetime12'),
      ChangedBy: changedBy ?? '',
    });
    if (!response.ok) throw new Error(String(response.status));
    return true;
  }, {
    concurrency: 4,
    onProgress: (done, total) => report('logging', done, total),
  });

  return {
    results: results.map((result, index) => ({
      computerName: work[index].computerName,
      action: work[index].action,
      error: result.error ? result.error.message : null,
    })),
    changeCount: changeRows.length,
    changeFailures: changeResults.filter((result) => result.error).length,
    unchanged: devices.length - plan.inserts.length - plan.updates.length - plan.skipped.length,
    stintsWritten,
    stintFailures,
    skipped: plan.skipped,
  };
}
