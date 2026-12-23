import { cleanLocation } from './locations.js';

/**
 * "+ Estimate": machines IT knows are there but has not listed yet, added to a
 * layer of Places as a number of laptops and PCs. An estimate is never a row
 * of its own -- no machine, no line in the List, no row in Places -- it only
 * ADDS to the count of the layer it is on and of every layer above it.
 *
 * A layer is `{ region, location, department }`: a region alone, a site in a
 * region, or a department at a site. A layer can carry SEVERAL estimates, each
 * with its own label ("Company Z", "Contractors"); saving one with the same
 * label on the same layer replaces it.
 */

const text = (value) => String(value ?? '').trim();

/**
 * A layer: a region, a site, a department at a site -- or a region's IT STASH
 * (`place: 'stash'`), which is part of its region but of no site. A stash layer
 * never carries a site or a department.
 */
export function layerOf({ region, location, department, place } = {}) {
  if (text(place).toLowerCase() === 'stash') return { region: text(region), location: '', department: '', place: 'stash' };
  return {
    region: text(region),
    location: cleanLocation(location ?? '') ?? '',
    department: text(department),
    place: '',
  };
}

export const isStashLayer = (layer) => layerOf(layer).place === 'stash';

/** The one key per layer, case-insensitive: "Winabumi|WINABUMI|production". */
export function layerKey(layer) {
  const l = layerOf(layer);
  const key = [l.region.toLowerCase(), l.location.toLowerCase(), l.department.toLowerCase()].join('|');
  // Only a stash layer gets the extra part, so every key saved before stashes had estimates still matches.
  return l.place ? `${key}|stash` : key;
}

/**
 * "Perak › F1 › QC", for a dialog title. A site named like its region
 * (WINABUMI in Winabumi) is left out, as it is everywhere else on Places.
 */
export function layerLabel(layer, { hideLocation = false } = {}) {
  const l = layerOf(layer);
  if (l.place === 'stash') return `${l.region} › IT Stash`;
  const hide = hideLocation || (l.location && l.location === l.region.toUpperCase());
  return [l.region, hide ? '' : l.location, l.department].filter(Boolean).join(' › ');
}

const NONE = Object.freeze({ laptops: 0, desktops: 0, count: 0, labels: [] });

/** What tells two estimates on one layer apart: the layer and the label. */
export function estimateKey(estimate) {
  return `${layerKey(estimate)}|${text(estimate.label).toLowerCase()}`;
}

/** The estimates set on exactly this layer (not on anything below it), largest first. */
export function estimatesOn(estimates, layer) {
  const key = layerKey(layer);
  return estimates
    .filter((e) => layerKey(e) === key)
    .sort((a, b) => ((b.laptops ?? 0) + (b.desktops ?? 0)) - ((a.laptops ?? 0) + (a.desktops ?? 0)));
}

/**
 * Everything estimated at this layer AND below it: a region adds its own and
 * every one of its sites', departments' and its IT Stash's; a site adds its own
 * and its departments'; a department only its own; a stash only its own.
 */
export function estimatedAt(estimates, layer) {
  const want = layerOf(layer);
  let laptops = 0;
  let desktops = 0;
  const byLabel = new Map();
  for (const e of estimates) {
    const at = layerOf(e);
    if (want.place === 'stash' && at.place !== 'stash') continue;
    if (want.region && at.region.toLowerCase() !== want.region.toLowerCase()) continue;
    if (want.location && at.location !== want.location) continue;
    if (want.department && at.department.toLowerCase() !== want.department.toLowerCase()) continue;
    const add = (Number(e.laptops) || 0) + (Number(e.desktops) || 0);
    laptops += Number(e.laptops) || 0;
    desktops += Number(e.desktops) || 0;
    // An unlabelled estimate keeps its label hidden: it is drawn with the number only.
    const label = text(e.label);
    byLabel.set(label, (byLabel.get(label) ?? 0) + add);
  }
  if (!laptops && !desktops) return NONE;
  // Which labels the number is made of, largest first: "Company Z 12 · Contractors 3".
  const labels = [...byLabel.entries()]
    .sort((a, b) => Number(!a[0]) - Number(!b[0]) || b[1] - a[1])
    .map(([label, count]) => ({ label, count }));
  return { laptops, desktops, count: laptops + desktops, labels };
}

/**
 * The names a list of rows should have once estimates are counted: the real
 * ones, plus any department (or site) that has an estimate but no machine yet,
 * so the number has somewhere to show. `nameOf(estimate)` picks the field.
 */
export function namesWithEstimates(realNames, estimates, inLayer, nameOf) {
  const seen = new Set(realNames.map((n) => String(n).toLowerCase()));
  const extra = [];
  for (const e of estimates) {
    if (!inLayer(layerOf(e))) continue;
    const name = nameOf(layerOf(e));
    if (name && !seen.has(name.toLowerCase())) {
      seen.add(name.toLowerCase());
      extra.push(name);
    }
  }
  return extra;
}

/** "+5 est." for a count, or '' when nothing is estimated. */
export const estimateTag = (estimate) => (estimate?.count ? `+${estimate.count} est.` : '');

/** "Company Z 12 · Contractors 3 · 4": what an estimate is made of, the unlabelled part as a bare number, or ''. */
export const estimateBreakdown = (estimate) => (estimate?.labels ?? [])
  .map(({ label, count }) => (label ? `${label} ${count}` : String(count))).join(' · ');

/** Whole, non-negative numbers only; anything else is 0. */
export function cleanCount(value) {
  const n = Math.floor(Number(value));
  return Number.isFinite(n) && n > 0 ? n : 0;
}
