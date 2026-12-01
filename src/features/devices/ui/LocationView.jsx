import { useMemo } from 'react';
import { Link, useNavigate } from 'react-router-dom';
import PlaceBars from './PlaceBars';
import { locationTiles } from '../map/zones';
import { regionOf, shareOf } from '../map/regions';
import { mapHref } from '../map/mapLinks';
import { profileKeyFor } from '../standards/defaultStandard.js';
import { plural } from '../../../utils/plural';

/** One site: its departments as ranked bars, each opening its machines. */
export default function LocationView({ devices, location, standard }) {
  const navigate = useNavigate();
  const tiles = useMemo(() => locationTiles(devices, location), [devices, location]);
  const region = regionOf(tiles.centre.name);
  const whole = tiles.centre.count;

  const rows = [...tiles.departments, ...(tiles.unassigned ? [tiles.unassigned] : [])].map((tile) => {
    const unassigned = tile === tiles.unassigned;
    const profile = unassigned ? 'No department yet' : standard.profiles[profileKeyFor(standard, tile.name)].label;
    return {
      key: tile.name,
      kind: unassigned ? 'none' : undefined,
      name: tile.name,
      sub: `${profile} · ${plural(tile.laptops, 'laptop')} · ${plural(tile.desktops, 'desktop')}`,
      count: tile.count,
      share: shareOf(tile.count, whole),
      to: mapHref({ location, department: tile.name }),
      segments: [{ key: tile.name, name: tile.name, count: tile.count, to: mapHref({ location, department: tile.name }) }],
    };
  });
  const max = Math.max(1, ...rows.map((r) => r.count));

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
          {plural(tiles.departments.length, 'department')} · {plural(whole, 'machine')} · {plural(tiles.centre.laptops, 'laptop')} · {plural(tiles.centre.desktops, 'desktop')}
        </p>
      </header>
      {whole === 0
        ? <p className="dm-empty">Nothing is recorded at {tiles.centre.name} yet.</p>
        : <PlaceBars groups={[{ key: 'depts', title: tiles.centre.name, figure: plural(whole, 'machine'), rows }]} max={max} label={`${tiles.centre.name} departments, largest first`} />}
    </section>
  );
}
