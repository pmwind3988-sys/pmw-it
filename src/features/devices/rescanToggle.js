import { scanRank } from './derive/deriveScanInfo.js';

/**
 * Whether the List highlights machines with no version 2 scan (no licences,
 * software or part serials yet): a v1 report, a masterlist rough entry, or a
 * row from before scans were versioned. A basic v2 scan counts as scanned.
 * OFF until turned on, remembered per browser.
 */
export const RESCAN_STORAGE_KEY = 'deviceHighlightRescan';

export function needsRescan(device) {
  return scanRank(device?.scanVersion) < 2;
}

export function readHighlightRescan() {
  try {
    return window.localStorage.getItem(RESCAN_STORAGE_KEY) === 'on';
  } catch {
    return false;
  }
}

export function writeHighlightRescan(on) {
  try {
    window.localStorage.setItem(RESCAN_STORAGE_KEY, on ? 'on' : 'off');
  } catch {
    // Not remembered; the toggle still works for this visit.
  }
}
