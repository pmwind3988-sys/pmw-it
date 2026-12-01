import { useMemo, useState } from 'react';
import { Link, useNavigate } from 'react-router-dom';
import MachineCard from './MachineCard';
import { Search } from '../../../components/ui/Icons';
import { machinesIn, searchMachines, summarise, PLACES } from '../map/zones';
import { mapHref, parentHref } from '../map/mapLinks';
import {
  regionOf, pickRegion, regionNamedAfter, ALL_REGIONS,
} from '../map/regions';
import { statusOf, IN_REPAIR } from '../lifecycle/status';

const PLACE_TITLE = {
  [PLACES.STASH]: 'IT Stash', [PLACES.GRAVEYARD]: 'Retired', [PLACES.NO_LOCATION]: 'No location',
};

export default function DepartmentView({ devices, location, department, place, region }) {
  const navigate = useNavigate();
  const [query, setQuery] = useState('');
  // Each region has its own stash: `?place=stash&region=Winabumi` is Winabumi's spares only.
  const stashRegion = place === PLACES.STASH && region ? pickRegion(region) : ALL_REGIONS;
  const rows = useMemo(() => {
    const all = machinesIn(devices, { location, department, place });
    return stashRegion === ALL_REGIONS ? all : all.filter((d) => regionOf(d.location) === stashRegion);
  }, [devices, location, department, place, stashRegion]);
  const shown = useMemo(() => searchMachines(rows, query), [rows, query]);
  const summary = useMemo(() => summarise(department ?? PLACE_TITLE[place], rows), [rows, department, place]);
  const title = place
    ? `${PLACE_TITLE[place]}${stashRegion === ALL_REGIONS ? '' : ` · ${stashRegion}`}`
    : department;
  // A department of a site named like its region (WINABUMI) sits straight under the region.
  const folded = regionNamedAfter(location);
  const upHref = folded ? mapHref({ region: folded }) : parentHref({ location, department, place });

  const groups = place
    ? [{ key: 'all', title: null, rows: shown }]
    : [
      { key: 'use', title: 'In use', rows: shown.filter((d) => statusOf(d) !== IN_REPAIR) },
      { key: 'repair', title: 'In repair', rows: shown.filter((d) => statusOf(d) === IN_REPAIR) },
    ];

  return (
    <section className="dm" onKeyDown={(event) => {
      if (event.key === 'Escape' && event.target.tagName !== 'INPUT') navigate(upHref);
    }}>
      <nav className="dm-crumbs" aria-label="Breadcrumb">
        <Link to={mapHref()}>Map</Link>
        {location && !place && (<><span aria-hidden="true">›</span><Link to={upHref}>{folded ?? location}</Link></>)}
        <span aria-hidden="true">›</span><span aria-current="page">{title}</span>
      </nav>
      <header className="dv-level">
        <span className="dm-eyebrow">{place ? 'Place' : `${folded ?? location} · department`}</span>
        <h2 className="dv-level-title">{title}</h2>
        <div className="dv-level-stats">
          <span><strong>{summary.count}</strong> {summary.count === 1 ? 'machine' : 'machines'}</span>
          <span><strong>{summary.workMachines}</strong> need work</span>
          <span><strong>{summary.laptops}</strong> {summary.laptops === 1 ? 'laptop' : 'laptops'}</span>
          <span><strong>{summary.desktops}</strong> {summary.desktops === 1 ? 'desktop' : 'desktops'}</span>
        </div>
      </header>
      <label className="dv-search">
        <Search size={18} />
        <span className="sr-only">Search {title}</span>
        <input value={query} onChange={(event) => setQuery(event.target.value)} placeholder="Owner, computer name or serial" />
      </label>
      {groups.map((group) => (group.rows.length > 0 || group.key === 'use') && (
        <div key={group.key} className="dv-group">
          {group.title && <h3 className="dv-group-title">{group.title} · {group.rows.length}</h3>}
          {group.rows.length === 0
            ? <p className="dm-empty">{query ? 'Nothing matches that search.' : 'Nothing here.'}</p>
            : <div className="dv-cards">{group.rows.map((device) => <MachineCard key={device.id} device={device} />)}</div>}
        </div>
      ))}
    </section>
  );
}
