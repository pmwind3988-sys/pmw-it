import { cleanLocation } from './locations.js';
import { regionOf, typesOf, REGIONS } from './regions.js';
import { layerOf, layerKey, layerLabel } from './estimates.js';
import { labelOf } from '../deviceFilters.js';
import { inFleet, statusOf, SPARE } from '../lifecycle/status.js';

/**
 * Custom groups for Places: an optional way to read the fleet beside the
 * regions, made of pieces IT picks -- a whole region, a site, or one
 * department at a site -- from any region. "KL" can be Perak › KL plus
 * Winabumi › KL; "PML" can be Perak › PML alone.
 *
 * Two rules keep the numbers honest:
 *  1. Nothing is counted twice. Groups are read in order; a machine (or an
 *     estimate) counts in the FIRST group with a piece that holds it, and
 *     `overlaps` names every piece a later group also claims.
 *  2. Everything is still counted. What no group holds -- including every IT
 *     Stash and the machines with no location -- is in `rest`, so the Groups
 *     view adds up to the same company total as the Regions view.
 */

const text = (value) => String(value ?? '').trim();
const same = (a, b) => text(a).toLowerCase() === text(b).toLowerCase();

/** A piece in its plain shape: a region, a site in it, or a department at that site. */
export function cleanMember(member) {
  const l = layerOf(member);
  const region = l.region || (l.location ? regionOf(l.location) : '');
  return { region, location: l.location, department: l.location ? l.department : '' };
}

/** Groups as saved, tidied: named, each piece once, empty groups kept (they are being built). */
export function normaliseGroups(raw) {
  let list = raw;
  if (typeof raw === 'string') {
    try { list = JSON.parse(raw); } catch { list = []; }
  }
  if (!Array.isArray(list)) list = list?.groups ?? [];
  return list
    .map((g, i) => {
      const seen = new Set();
      const members = (g?.members ?? []).map(cleanMember).filter((m) => {
        const key = layerKey(m);
        if (!m.region || seen.has(key)) return false;
        seen.add(key);
        return true;
      });
      return { id: text(g?.id) || `g${i + 1}`, name: text(g?.name), members };
    })
    .filter((g) => g.name);
}

/** Does this piece hold this place? A region holds its sites; a site holds its departments. */
export function holds(member, place) {
  const m = cleanMember(member);
  const p = layerOf(place);
  if (!same(m.region, p.region)) return false;
  if (m.location && m.location !== p.location) return false;
  if (m.department && !same(m.department, p.department)) return false;
  return true;
}

/** Two pieces that would count some of the same machines. */
const intersects = (a, b) => holds(a, b) || holds(b, a);

/** Every piece a later group shares with an earlier one, for the editor to warn about. */
export function overlapsOf(groups) {
  const found = [];
  groups.forEach((g, gi) => {
    for (const member of g.members) {
      const earlier = groups.slice(0, gi).find((e) => e.members.some((m) => intersects(m, member)));
      if (earlier) found.push({ group: g.name, member, countsIn: earlier.name });
    }
  });
  return found;
}

const placeOfDevice = (d) => {
  const location = cleanLocation(d.location ?? '') ?? '';
  return { region: regionOf(location), location, department: labelOf(d.department) };
};

/** The first group (and its first piece) that holds a place, or null. */
function claim(groups, place) {
  for (const group of groups) {
    const member = group.members.find((m) => holds(m, place));
    if (member) return { group, member };
  }
  return null;
}

const blankTally = () => ({ devices: [], estimates: [] });

/**
 * Everything the Groups view draws. Pure: `devices` as useDevices gives them,
 * `groups` as saved, `estimates` as saved.
 */
export function groupView(devices, rawGroups, estimates = [], regions = REGIONS) {
  const groups = normaliseGroups(rawGroups);
  const pieces = new Map(); // `${groupId}|${memberKey}` -> tally
  const rest = new Map(); // site code (or `region:<name>` for a region-only estimate) -> tally
  const stash = new Map(regions.map((r) => [r.name, []]));
  const noLocation = [];

  const tallyFor = (map, key) => {
    if (!map.has(key)) map.set(key, blankTally());
    return map.get(key);
  };

  for (const d of devices) {
    if (statusOf(d) === SPARE) {
      const region = regionOf(d.location);
      if (!stash.has(region)) stash.set(region, []);
      stash.get(region).push(d);
      continue;
    }
    if (!inFleet(d)) continue;
    const place = placeOfDevice(d);
    if (!place.location) { noLocation.push(d); continue; }
    const hit = claim(groups, place);
    if (hit) tallyFor(pieces, `${hit.group.id}|${layerKey(hit.member)}`).devices.push(d);
    else tallyFor(rest, place.location).devices.push(d);
  }

  for (const e of estimates) {
    const place = layerOf(e);
    const hit = claim(groups, place);
    if (hit) tallyFor(pieces, `${hit.group.id}|${layerKey(hit.member)}`).estimates.push(e);
    else tallyFor(rest, place.location || `region:${place.region}`).estimates.push(e);
  }

  const summarise = (tally) => {
    const types = typesOf(tally.devices);
    const departments = new Map();
    for (const d of tally.devices) {
      const name = labelOf(d.department);
      departments.set(name, (departments.get(name) ?? 0) + 1);
    }
    return {
      count: tally.devices.length,
      ...types,
      departments: [...departments.entries()]
        .sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]))
        .map(([name, count]) => ({ name, count })),
      estimates: tally.estimates,
    };
  };

  const shapedGroups = groups.map((group) => {
    const rows = group.members.map((member) => ({
      key: layerKey(member),
      member,
      name: layerLabel(member),
      ...summarise(pieces.get(`${group.id}|${layerKey(member)}`) ?? blankTally()),
    }));
    return {
      id: group.id,
      name: group.name,
      members: group.members,
      rows,
      count: rows.reduce((s, r) => s + r.count, 0),
      laptops: rows.reduce((s, r) => s + r.laptops, 0),
      desktops: rows.reduce((s, r) => s + r.desktops, 0),
      other: rows.reduce((s, r) => s + r.other, 0),
      estimates: rows.flatMap((r) => r.estimates),
    };
  });

  const restRows = [...rest.entries()].map(([key, tally]) => {
    const location = key.startsWith('region:') ? '' : key;
    const region = location ? regionOf(location) : key.slice('region:'.length);
    const member = { region, location, department: '' };
    return { key: `rest|${key}`, member, name: layerLabel(member), ...summarise(tally) };
  });

  const stashRows = [...stash.entries()]
    .filter(([, list]) => list.length)
    .map(([region, list]) => ({ key: `stash|${region}`, region, count: list.length, ...typesOf(list) }));

  const realTotal = devices.filter((d) => inFleet(d) || statusOf(d) === SPARE).length;
  return {
    groups: shapedGroups,
    rest: {
      rows: restRows,
      stash: stashRows,
      noLocation: { count: noLocation.length, ...typesOf(noLocation) },
      count: restRows.reduce((s, r) => s + r.count, 0) + stashRows.reduce((s, r) => s + r.count, 0) + noLocation.length,
    },
    total: realTotal,
    overlaps: overlapsOf(groups),
  };
}
