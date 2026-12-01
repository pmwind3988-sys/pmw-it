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
/** How many laptops, PCs and anything else in a set of machines. */
export function typesOf(devices) {
  const types = { laptops: 0, desktops: 0, other: 0 };
  for (const d of devices) {
    if (d.deviceType === 'Laptop') types.laptops += 1;
    else if (d.deviceType === 'Desktop') types.desktops += 1;
    else types.other += 1;
  }
  return types;
}

const addTypes = (...sets) => ({
  laptops: sum(sets, 'laptops'), desktops: sum(sets, 'desktops'), other: sum(sets, 'other'),
});

/**
 * "33 laptops · 8 PCs", with "· 2 not known" only when some machines have no
 * type. The words every level of Places uses, so they cannot drift apart.
 */
export function typeLine({ laptops = 0, desktops = 0, other = 0 } = {}) {
  const parts = [
    `${laptops} ${laptops === 1 ? 'laptop' : 'laptops'}`,
    `${desktops} ${desktops === 1 ? 'PC' : 'PCs'}`,
  ];
  if (other) parts.push(`${other} not known`);
  return parts.join(' · ');
}

export function regionSummary(devices, regions = REGIONS) {
  const world = worldTiles(devices);
  const spares = devices.filter((d) => statusOf(d) === SPARE);
  const byRegion = regions.map((r) => {
    const sites = world.locations.filter((tile) => regionOf(tile.code, regions) === r.name);
    const stashed = spares.filter((d) => regionOf(d.location, regions) === r.name);
    const stashTypes = typesOf(stashed);
    const machines = sum(sites, 'count');
    return {
      name: r.name,
      sites,
      stash: stashed.length,
      stashTypes,
      machines,
      count: machines + stashed.length,
      // Everything the region holds, its stash included.
      ...addTypes(...sites, stashTypes),
    };
  });
  const noLocation = world.noLocation?.count ?? 0;
  const noLocationTypes = world.noLocation
    ? { laptops: world.noLocation.laptops, desktops: world.noLocation.desktops, other: world.noLocation.other }
    : { laptops: 0, desktops: 0, other: 0 };
  return {
    regions: byRegion,
    stash: sum(byRegion, 'stash'),
    noLocation,
    noLocationTypes,
    retired: world.graveyard?.count ?? 0,
    total: sum(byRegion, 'count') + noLocation,
    totalTypes: addTypes(...byRegion, noLocationTypes),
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

/**
 * What the Transfer dialog offers: every region, the sites the device list
 * already has in it (busiest first), and the departments at each site. A
 * region named after one site (Winabumi) has that site fixed, and a region
 * with no machines yet still offers its own named site so it can be moved to.
 */
export function transferChoices(devices, regions = REGIONS) {
  const bySite = new Map();
  for (const d of devices) {
    const code = cleanLocation(d.location ?? '');
    if (!code) continue;
    if (!bySite.has(code)) bySite.set(code, { code, count: 0, departments: new Map() });
    const site = bySite.get(code);
    site.count += 1;
    const dept = String(d.department ?? '').trim();
    if (dept) site.departments.set(dept, (site.departments.get(dept) ?? 0) + 1);
  }
  return regions.map((r) => {
    // Winabumi names WINABUMI as its site: the region IS that site.
    const own = cleanLocation(r.name);
    const fixed = r.locations.some((l) => cleanLocation(l) === own) ? own : null;
    const sites = [...bySite.values()]
      .filter((s) => regionOf(s.code, regions) === r.name)
      .sort((a, b) => b.count - a.count || a.code.localeCompare(b.code));
    const listed = fixed && !sites.some((s) => s.code === fixed) ? [{ code: fixed, count: 0, departments: new Map() }, ...sites] : sites;
    return {
      name: r.name,
      fixedSite: fixed,
      sites: listed.map((s) => ({
        code: s.code,
        departments: [...s.departments.entries()].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0])).map(([name]) => name),
      })),
    };
  });
}

/** A whole-number share, and 0 rather than NaN when there is nothing to share. */
export function shareOf(part, whole) {
  return whole ? Math.round((part / whole) * 100) : 0;
}

/** The region the address asks for, or all of them when it names none we know. */
export function pickRegion(param, regions = REGIONS) {
  return regions.find((r) => r.name.toLowerCase() === String(param ?? '').toLowerCase())?.name ?? ALL_REGIONS;
}
