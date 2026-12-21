import { vendorOf } from './warranty/warranty.js';

/**
 * Rental laptops: a machine IT does not own but rents. Marked by hand from the
 * List's ticks (stored as `Rental` on the device row, never touched by an
 * import), and read here. Pure.
 */

/** "Highlight rental" in the List, OFF until turned on, remembered per browser. */
export const RENTAL_HIGHLIGHT_KEY = 'deviceHighlightRental';

export function readHighlightRental() {
  try { return window.localStorage.getItem(RENTAL_HIGHLIGHT_KEY) === 'on'; } catch { return false; }
}

export function writeHighlightRental(on) {
  try { window.localStorage.setItem(RENTAL_HIGHLIGHT_KEY, on ? 'on' : 'off'); } catch { /* this visit only */ }
}

export const RENTAL_BRANDS = ['DELL', 'HP', 'OTHERS'];

export const isRental = (device) => device?.rental === true;

/** DELL, HP or OTHERS, from the maker and model the scan read. */
export function rentalBrandOf(device) {
  const vendor = vendorOf(device);
  if (vendor === 'dell') return 'DELL';
  if (vendor === 'hp') return 'HP';
  return 'OTHERS';
}
