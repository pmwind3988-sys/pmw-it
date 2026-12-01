import { useMemo } from 'react';
import { Link, useNavigate } from 'react-router-dom';
import PlaceBars from './PlaceBars';
import { locationTiles } from '../map/zones';
import { regionOf, shareOf, typeLine } from '../map/regions';
import { estimatedAt, namesWithEstimates, estimateTag } from '../map/estimates';
import { mapHref } from '../map/mapLinks';
import { profileKeyFor } from '../standards/defaultStandard.js';
import { plural } from '../../../utils/plural';

/**
 * One site: its departments as ranked bars, each opening its machines.
 * "+ Estimate" on the site's heading adds to the site; on a department's row,
 * to that department (and so to the site and region above it).
 */
export default function LocationView({
  devices, location, standard, estimates = [], onEstimate,
}) {
  const navigate = useNavigate();
  const tiles = useMemo(() => locationTiles(devices, location), [devices, location]);
  const region = regionOf(tiles.centre.name);
  const siteLayer = { region, location: tiles.centre.name };
  const siteEst = estimatedAt(estimates, siteLayer);
  const whole = tiles.centre.count + siteEst.count;

  const real = [...tiles.departments, ...(tiles.unassigned ? [tiles.unassigned] : [])];
  const onlyEstimated = namesWithEstimates(
    real.map((t) => t.name), estimates,
    (l) => l.region.toLowerCase() === region.toLowerCase() && l.location === tiles.centre.name && Boolean(l.department),
    (l) => l.department,
  ).map((name) => ({ name, count: 0, laptops: 0, desktops: 0, other: 0 }));

  const rows = [...real, ...onlyEstimated].map((tile) => {
    const unassigned = tile === tiles.unassigned;
    const profile = unassigned ? 'No department yet' : standard.profiles[profileKeyFor(standard, tile.name)].label;
    const layer = { ...siteLayer, department: tile.name };
    const estimate = estimatedAt(estimates, layer);
    const to = mapHref({ location, department: tile.name });
    return {
      key: tile.name,
      kind: unassigned ? 'none' : undefined,
      name: tile.name,
      sub: tile.count ? `${profile} · ${typeLine(tile)}` : 'estimated only',
      count: tile.count,
      estimate,
      layer,
      share: shareOf(tile.count + estimate.count, whole),
      to,
      segments: tile.count ? [{ key: tile.name, name: tile.name, count: tile.count, to }] : [],
    };
  }).sort((a, b) => (b.count + b.estimate.count) - (a.count + a.estimate.count));
  const max = Math.max(1, ...rows.map((r) => r.count + r.estimate.count));

  return (
    <section className="dm" onKeyDown={(event) => { if (event.key === 'Escape') navigate(mapHref()); }}>
      <nav className="dm-crumbs" aria-label="Breadcrumb">
        <Link to={mapHref()}>Map</Link><span aria-hidden="true">›</span>
        <Link to={mapHref({ region })}>{region}</Link><span aria-hidden="true">›</span>
        <span aria-current="page">{tiles.centre.name}</span>
      </nav>
      <header className="dm-head">
        <span className="dm-eyebrow">{region} · {tiles.centre.name}</span>
        <h2 className="dm-title">Choose a department</h2>
        <p className="dm-sub">
          {plural(tiles.departments.length, 'department')} · {plural(tiles.centre.count, 'machine')}
          {siteEst.count ? ` ${estimateTag(siteEst)}` : ''} · {typeLine(tiles.centre)}
        </p>
      </header>
      {whole === 0
        ? <p className="dm-empty">Nothing is recorded at {tiles.centre.name} yet.</p>
        : (
          <PlaceBars
            groups={[{
              key: 'depts',
              title: tiles.centre.name,
              layer: siteLayer,
              estimate: siteEst,
              figure: `${plural(tiles.centre.count, 'machine')} · ${typeLine(tiles.centre)}`,
              rows,
            }]}
            max={max}
            label={`${tiles.centre.name} departments, largest first`}
            onEstimate={onEstimate}
          />
        )}
    </section>
  );
}
