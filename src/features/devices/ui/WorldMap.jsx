import { useMemo } from 'react';
import { Link } from 'react-router-dom';
import PlaceBars from './PlaceBars';
import { PLACES, locationTiles } from '../map/zones';
import {
  regionSummary, shareOf, pickRegion, regionNamedAfter, typeLine, ALL_REGIONS,
} from '../map/regions';
import { mapHref } from '../map/mapLinks';
import { plural } from '../../../utils/plural';

/**
 * The top of the Places tab: every site as a ranked bar, grouped by region,
 * each region with its own IT Stash, and a switch for all regions or one. The
 * total counts the stashes and the machines with no location; retired
 * machines are listed, never counted.
 */
export default function WorldMap({ devices, params, regionName }) {
  const summary = useMemo(() => regionSummary(devices), [devices]);
  const picked = regionName ?? pickRegion(params?.get('region'));
  const region = summary.regions.find((r) => r.name === picked);
  const whole = region ? region.count : summary.total;

  const siteRow = (tile) => ({
    key: tile.code,
    name: tile.code,
    sub: typeLine(tile),
    count: tile.count,
    share: shareOf(tile.count, whole),
    to: mapHref({ location: tile.code }),
    segments: tile.chips.map((chip) => ({
      key: chip.name,
      name: chip.name,
      count: chip.count,
      to: mapHref({ location: tile.code, department: chip.name }),
    })),
  });
  const stashRow = (r) => ({
    key: `stash-${r.name}`,
    kind: 'stash',
    name: 'IT Stash',
    sub: r.stash ? `ready to hand out · ${typeLine(r.stashTypes)}` : 'empty',
    count: r.stash,
    share: shareOf(r.stash, whole),
    to: mapHref({ place: PLACES.STASH, region: r.name }),
  });
  // A site named like its region (WINABUMI in Winabumi) folds away: its
  // departments become the region's own rows, so there is no Winabumi › WINABUMI step.
  const departmentRows = (tile) => {
    const { departments, unassigned } = locationTiles(devices, tile.code);
    return [...departments, ...(unassigned ? [unassigned] : [])].map((dept) => {
      const to = mapHref({ location: tile.code, department: dept.name });
      return {
        key: `${tile.code}|${dept.name}`,
        kind: dept === unassigned ? 'none' : undefined,
        name: dept.name,
        sub: typeLine(dept),
        count: dept.count,
        share: shareOf(dept.count, whole),
        to,
        segments: [{ key: dept.name, name: dept.name, count: dept.count, to }],
      };
    });
  };
  const regionGroup = (r) => ({
    key: r.name,
    title: r.name,
    figure: `${plural(r.count, 'machine')}${region ? '' : ` · ${shareOf(r.count, whole)}%`} · ${typeLine(r)}`,
    rows: [
      ...r.sites
        .flatMap((tile) => (regionNamedAfter(tile.code) === r.name ? departmentRows(tile) : [siteRow(tile)]))
        .sort((a, b) => b.count - a.count),
      stashRow(r),
    ],
  });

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
  const max = Math.max(1, ...groups.flatMap((g) => g.rows.map((r) => r.count)));
  const tabs = [[ALL_REGIONS, 'All regions', summary.total], ...summary.regions.map((r) => [r.name, r.name, r.count])];

  return (
    <section className="dm">
      <header className="pl-head">
        <div className="dm-head">
          <h2 className="dm-title">Where the machines are</h2>
          <p className="dm-sub">
            {region
              ? `${plural(region.count, 'machine')} in ${region.name} · ${typeLine(region)} · ${plural(region.stash, 'spare')} in its IT Stash`
              : `${plural(summary.total, 'machine')} across all regions, their IT Stashes and no location · ${typeLine(summary.totalTypes)}`}
          </p>
        </div>
        <nav className="pl-regions" aria-label="Region">
          {tabs.map(([key, name, n]) => (
            <Link
              key={key}
              to={key === ALL_REGIONS ? mapHref() : mapHref({ region: key })}
              className={`pl-region${picked === key ? ' pl-region-on' : ''}`}
              aria-current={picked === key ? 'page' : undefined}
            >
              {name}<span>{n}</span>
            </Link>
          ))}
        </nav>
      </header>

      {region && summary.noLocation > 0 && (
        <p className="pl-note">
          Showing {region.name} only. {plural(summary.noLocation, 'machine')} with no location belong to no region and appear under All regions.
        </p>
      )}

      {region && region.count === 0
        ? <p className="dm-empty">Nothing is recorded in {region.name} yet.</p>
        : <PlaceBars groups={groups} max={max} label="Places, largest first" />}

      {!region && (
        <p className="pl-foot">
          <Link to={mapHref({ place: PLACES.GRAVEYARD })}>{plural(summary.retired, 'retired machine')}</Link>, not counted.
          {' '}Each bar is split by department; select a piece to see its machines.
        </p>
      )}
    </section>
  );
}
