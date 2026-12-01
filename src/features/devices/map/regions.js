import { cleanLocation } from './locations.js';
import { worldTiles } from './zones.js';
import { statusOf, SPARE } from '../lifecycle/status.js';

/**
 * Regions group the sites. Every site is in Perak unless a region below names
 * it, so a new site needs no change here; a new region is one more entry.
 * Kept as data so it can move into a SharePoint setting without touching the
 * views.
 */
export const DEFAULT_REGION = 'Perak';
export const REGIONS = [
  { name: 'Perak', locations: [] },
  { name: 'Winabumi', locations: ['WINABUMI'] },
];
export const ALL_REGIONS = 'all';

export function regionOf(code, regions = REGIONS) {
  const wanted = cleanLocation(code ?? '');
  return regions.find((r) => r.locations.some((l) => cleanLocation(l) === wanted))?.name ?? DEFAULT_REGION;
}

const sum = (rows, key) => rows.reduce((total, row) => total + row[key], 0);

/**
 * The figures the Places bars draw. The company total counts every machine IT
 * looks after: each region's sites, each region's own IT Stash, and the
 * machines with no location. Retired machines are reported, never counted.
 *
 * A spare machine belongs to the region of the location it carries (a
 * Winabumi laptop handed back stays in Winabumi's stash); one with no location
 * is in the default region's stash. A machine in use with no location belongs
 * to no region and is counted once, company-wide.
 */
export function regionSummary(devices, regions = REGIONS) {
  const world = worldTiles(devices);
  const spares = devices.filter((d) => statusOf(d) === SPARE);
  const byRegion = regions.map((r) => {
    const sites = world.locations.filter((tile) => regionOf(tile.code, regions) === r.name);
    const stash = spares.filter((d) => regionOf(d.location, regions) === r.name).length;
    const machines = sum(sites, 'count');
    return {
      name: r.name,
      sites,
      stash,
      machines,
      count: machines + stash,
      laptops: sum(sites, 'laptops'),
      desktops: sum(sites, 'desktops'),
    };
  });
  const noLocation = world.noLocation?.count ?? 0;
  return {
    regions: byRegion,
    stash: sum(byRegion, 'stash'),
    noLocation,
    retired: world.graveyard?.count ?? 0,
    total: sum(byRegion, 'count') + noLocation,
  };
}

/**
 * A site with the same name as its region (WINABUMI in Winabumi) is not a level
 * of its own: the region IS that site, so Places goes Winabumi › department,
 * never Winabumi › WINABUMI › department. Returns the region's name, or null
 * for an ordinary site.
 */
export function regionNamedAfter(code, regions = REGIONS) {
  const wanted = cleanLocation(code ?? '');
  if (!wanted) return null;
  return regions.find((r) => cleanLocation(r.name) === wanted)?.name ?? null;
}

/** A whole-number share, and 0 rather than NaN when there is nothing to share. */
export function shareOf(part, whole) {
  return whole ? Math.round((part / whole) * 100) : 0;
}

/** The region the address asks for, or all of them when it names none we know. */
export function pickRegion(param, regions = REGIONS) {
  return regions.find((r) => r.name.toLowerCase() === String(param ?? '').toLowerCase())?.name ?? ALL_REGIONS;
}
