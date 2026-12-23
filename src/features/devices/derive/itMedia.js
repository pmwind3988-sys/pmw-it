import { cleanValue } from '../parse/placeholders.js';
import { splitParts } from '../parse/parts.js';
import { parseDriveSerials } from './deriveHardwareIds.js';

/**
 * Disks that belong to IT, not to the machine being scanned.
 *
 * The scan is run from media carried desk to desk — a USB hard disk and a USB
 * flash drive — so those turn up in `Storage Drives` on whichever machines
 * happened to be scanned with them plugged in. Counted as the machine's own
 * storage they do three wrong things at once: they add capacity the machine
 * does not have, they make an all-SSD laptop read "Mixed", and — because
 * Win32_DiskDrive reports them as `Unspecified`, which this project reads as
 * mechanical — they charge the machine 10 risk points for a spinning disk that
 * is not in it.
 *
 * Matching is on the exact model string, not on "WDC" or on the size, so a
 * genuine 1 TB Western Digital disk inside a desktop still counts.
 *
 * The list is for reports that say nothing about how a drive is connected. A
 * version 2 scan does say, in `Drive Serials`, and there any drive on USB is
 * left out whatever it is called: see `externalFlags`.
 */
export const IT_TOOL_DRIVES = [
  'WDC WD10 JPVX-60JC3T1',
  // The flash drive the scan is launched from. No internal disk reports this
  // model, so an exact match cannot swallow a machine's real storage.
  'USB DISK 2.0',
];

const normalise = (model) => String(model ?? '').replace(/\s+/g, ' ').trim().toLowerCase();

const KNOWN = new Set(IT_TOOL_DRIVES.map(normalise));

/** Windows' older drive list ends the name of anything on USB with this. */
const USB_SUFFIX = / usb device$/;

/** True for a disk IT carries, or one whose own name says it is on USB — a
 *  drive to report but never to count. */
export const isItToolDrive = (model) => {
  const name = normalise(model);
  return KNOWN.has(name) || USB_SUFFIX.test(name);
};

/**
 * For each `Storage Drives` line, whether that drive is plugged in rather than
 * fitted inside. The connection is only in `Drive Serials`, which the scan
 * writes from the same list in the same order, so the two are joined on the
 * model, and the second drive of a model with the second entry of it.
 */
export function externalFlags(driveLines, serialLines = []) {
  const buses = new Map();
  for (const { model, bus } of parseDriveSerials(serialLines)) {
    const name = normalise(model);
    buses.set(name, [...(buses.get(name) ?? []), bus]);
  }

  return driveLines.map((line) => {
    const model = cleanValue(splitParts(line)[0]);
    const bus = buses.get(normalise(model))?.shift();
    return /^usb$/i.test(bus ?? '') || isItToolDrive(model);
  });
}
