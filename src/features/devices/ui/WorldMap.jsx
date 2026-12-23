import { useMemo } from 'react';
import { Link } from 'react-router-dom';
import PlaceBars from './PlaceBars';
import { PLACES, locationTiles } from '../map/zones';
import {
  regionSummary, shareOf, pickRegion, regionNamedAfter, typeLine, ALL_REGIONS,
} from '../map/regions';
import { estimatedAt, namesWithEstimates, estimateTag } from '../map/estimates';
import { mapHref } from '../map/mapLinks';
import { plural } from '../../../utils/plural';

const EMPTY_TILE = (code) => ({ code, count: 0, laptops: 0, desktops: 0, other: 0, chips: [] });

/**
 * The top of the Places tab: every site as a ranked bar, grouped by region,
 * each region with its own IT Stash, and a switch for all regions or one. The
 * total counts the stashes and the machines with no location; retired
 * machines are listed, never counted. "+ Estimate" numbers add to every count
 * they sit under, drawn dashed, and are never rows of their own.
 */
export default function WorldMap({
  devices, params, regionName, estimates = [], onEstimate, switcher,
}) {
  const summary = useMemo(() => regionSummary(devices), [devices]);
  const picked = regionName ?? pickRegion(params?.get('region'));
  const region = summary.regions.find((r) => r.name === picked);
  const est = (layer) => estimatedAt(estimates, layer);
  const allEst = est({});
  const whole = region ? region.count + est({ region: region.name }).count : summary.total + allEst.count;
  const byTotal = (a, b) => (b.count + (b.estimate?.count ?? 0)) - (a.count + (a.estimate?.count ?? 0));

  const siteRow = (tile, regionOfSite) => {
    const layer = { region: regionOfSite, location: tile.code };
    const estimate = est(layer);
    return {
      key: tile.code,
      name: tile.code,
      sub: tile.count ? typeLine(tile) : 'estimated only',
      count: tile.count,
      estimate,
      layer,
      share: shareOf(tile.count + estimate.count, whole),
      to: mapHref({ location: tile.code }),
      segments: tile.chips.map((chip) => ({
        key: chip.name,
        name: chip.name,
        count: chip.count,
        to: mapHref({ location: tile.code, department: chip.name }),
      })),
    };
  };
  const stashRow = (r) => {
    // A region's IT Stash can carry "+ Estimate" spares too; they count in the region, not in any site.
    const layer = { region: r.name, place: 'stash' };
    const estimate = est(layer);
    return {
      key: `stash-${r.name}`,
      kind: 'stash',
      name: 'IT Stash',
      sub: r.stash ? `ready to hand out · ${typeLine(r.stashTypes)}` : (estimate.count ? 'estimated only' : 'empty'),
      count: r.stash,
      estimate,
      layer,
      share: shareOf(r.stash + estimate.count, whole),
      to: mapHref({ place: PLACES.STASH, region: r.name }),
    };
  };
  // A site named like its region (WINABUMI in Winabumi) folds away: its
  // departments become the region's own rows, so there is no Winabumi › WINABUMI step.
  const departmentRows = (tile, regionOfSite) => {
    const { departments, unassigned } = locationTiles(devices, tile.code);
    const real = [...departments, ...(unassigned ? [unassigned] : [])];
    // A department with an estimate but no machine yet still gets its row.
    const onlyEstimated = namesWithEstimates(
      real.map((d) => d.name), estimates,
      (l) => l.region.toLowerCase() === regionOfSite.toLowerCase() && l.location === tile.code && Boolean(l.department),
      (l) => l.department,
    ).map((name) => ({ name, count: 0, laptops: 0, desktops: 0, other: 0 }));
    return [...real, ...onlyEstimated].map((dept) => {
      const to = mapHref({ location: tile.code, department: dept.name });
      const layer = { region: regionOfSite, location: tile.code, department: dept.name };
      const estimate = est(layer);
      return {
        key: `${tile.code}|${dept.name}`,
        kind: dept === unassigned ? 'none' : undefined,
        name: dept.name,
        sub: dept.count ? typeLine(dept) : 'estimated only',
        count: dept.count,
        estimate,
        layer,
        share: shareOf(dept.count + estimate.count, whole),
        to,
        segments: dept.count ? [{ key: dept.name, name: dept.name, count: dept.count, to }] : [],
      };
    });
  };
  const regionGroup = (r) => {
    const own = regionNamedAfter(r.name) === r.name ? r.name.toUpperCase() : null;
    // A site with an estimate but no machine yet still gets its row.
    const extraSites = namesWithEstimates(
      r.sites.map((t) => t.code), estimates,
      (l) => l.region.toLowerCase() === r.name.toLowerCase() && Boolean(l.location) && l.location !== own,
      (l) => l.location,
    ).map(EMPTY_TILE);
    const tiles = [...r.sites, ...extraSites];
    if (own && !tiles.some((t) => t.code === own) && estimates.some((e) => String(e.location).toUpperCase() === own)) {
      tiles.push(EMPTY_TILE(own));
    }
    const estimate = est({ region: r.name });
    return {
      key: r.name,
      title: r.name,
      layer: { region: r.name },
      estimate,
      figure: `${plural(r.count, 'machine')}${region ? '' : ` · ${shareOf(r.count + estimate.count, whole)}%`} · ${typeLine(r)}`,
      rows: [
        ...tiles
          .flatMap((tile) => (regionNamedAfter(tile.code) === r.name ? departmentRows(tile, r.name) : [siteRow(tile, r.name)]))
          .sort(byTotal),
        stashRow(r),
      ],
    };
  };

  const groups = region
    ? [regionGroup(region)]
    : [
      ...summary.regions.map(regionGroup),
      {
        key: 'company',
        title: 'Whole company',
        rows: [{
          key: 'nolocation',
          kind: 'none',
          name: 'No location',
          sub: summary.noLocation ? `give these a place · ${typeLine(summary.noLocationTypes)}` : 'none right now',
          count: summary.noLocation,
          share: shareOf(summary.noLocation, whole),
          to: mapHref({ place: PLACES.NO_LOCATION }),
        }],
      },
    ];
  const max = Math.max(1, ...groups.flatMap((g) => g.rows.map((r) => r.count + (r.estimate?.count ?? 0))));
  const tabs = [
    [ALL_REGIONS, 'All regions', summary.total, allEst.count],
    ...summary.regions.map((r) => [r.name, r.name, r.count, est({ region: r.name }).count]),
  ];
  const regionEst = region ? est({ region: region.name }) : null;

  return (
    <section className="dm">
      <header className="pl-head">
        <div className="dm-head">
          <h2 className="dm-title">Where the machines are</h2>
          <p className="dm-sub">
            {region
              ? `${plural(region.count, 'machine')}${regionEst.count ? ` ${estimateTag(regionEst)}` : ''} in ${region.name} · ${typeLine(region)} · ${plural(region.stash, 'spare')} in its IT Stash`
              : `${plural(summary.total, 'machine')}${allEst.count ? ` ${estimateTag(allEst)}` : ''} across all regions, their IT Stashes and no location · ${typeLine(summary.totalTypes)}`}
          </p>
        </div>
        <div className="pl-head-tools">
        {switcher}
        <nav className="pl-regions" aria-label="Region">
          {tabs.map(([key, name, n, e]) => (
            <Link
              key={key}
              to={key === ALL_REGIONS ? mapHref() : mapHref({ region: key })}
              className={`pl-region${picked === key ? ' pl-region-on' : ''}`}
              aria-current={picked === key ? 'page' : undefined}
            >
              {name}<span>{n}{e ? ` +${e}` : ''}</span>
            </Link>
          ))}
        </nav>
        </div>
      </header>

      {region && summary.noLocation > 0 && (
        <p className="pl-note">
          Showing {region.name} only. {plural(summary.noLocation, 'machine')} with no location belong to no region and appear under All regions.
        </p>
      )}

      {region && region.count === 0 && !regionEst.count
        ? <p className="dm-empty">Nothing is recorded in {region.name} yet.</p>
        : <PlaceBars groups={groups} max={max} label="Places, largest first" onEstimate={onEstimate} />}

      <p className="pl-foot">
        {!region && (
          <>
            <Link to={mapHref({ place: PLACES.GRAVEYARD })}>{plural(summary.retired, 'retired machine')}</Link>, not counted.{' '}
          </>
        )}
        Each bar is split by department; select a piece to see its machines. Dashed pieces are estimates, added with + Estimate.
      </p>
    </section>
  );
}
