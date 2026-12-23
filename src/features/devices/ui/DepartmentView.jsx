import { useMemo, useState } from 'react';
import { Link, useNavigate } from 'react-router-dom';
import MachineCard from './MachineCard';
import { Search, BarChart3 } from '../../../components/ui/Icons';
import Button from '../../../components/ui/Button';
import { readShowGrades, writeShowGrades } from '../gradeToggle';
import { machinesIn, searchMachines, summarise, PLACES } from '../map/zones';
import { mapHref, parentHref } from '../map/mapLinks';
import {
  regionOf, pickRegion, regionNamedAfter, ALL_REGIONS,
} from '../map/regions';
import { statusOf, IN_REPAIR } from '../lifecycle/status';
import {
  estimatedAt, estimateTag, estimateBreakdown, layerLabel,
} from '../map/estimates';

const PLACE_TITLE = {
  [PLACES.STASH]: 'IT Stash', [PLACES.GRAVEYARD]: 'Retired', [PLACES.NO_LOCATION]: 'No location',
};

export default function DepartmentView({
  devices, location, department, place, region, estimates = [], onEstimate,
}) {
  const navigate = useNavigate();
  const [query, setQuery] = useState('');
  // Grades are hidden until switched on; the same choice as the List's grade columns.
  const [showGrades, setShowGrades] = useState(readShowGrades);
  const toggleGrades = () => setShowGrades((on) => { writeShowGrades(!on); return !on; });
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
  // A department carries its own "+ Estimate"; a place (stash, no location, retired) does not.
  let layer = null;
  if (!place && location) layer = { region: regionOf(location), location, department };
  else if (place === PLACES.STASH && stashRegion !== ALL_REGIONS) layer = { region: stashRegion, place: 'stash' };
  const estimate = layer ? estimatedAt(estimates, layer) : null;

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
          {estimate?.count > 0 && <span className="pl-est" title={estimateBreakdown(estimate)}>{estimateTag(estimate)} ({estimateBreakdown(estimate)})</span>}
          {showGrades && <span><strong>{summary.workMachines}</strong> need work</span>}
          <span><strong>{summary.laptops}</strong> {summary.laptops === 1 ? 'laptop' : 'laptops'}</span>
          <span><strong>{summary.desktops}</strong> {summary.desktops === 1 ? 'PC' : 'PCs'}</span>
          {summary.other > 0 && <span><strong>{summary.other}</strong> not known</span>}
        </div>
      </header>
      <div className="dv-tools">
      <label className="dv-search">
        <Search size={18} />
        <span className="sr-only">Search {title}</span>
        <input value={query} onChange={(event) => setQuery(event.target.value)} placeholder="Owner, computer name or serial" />
      </label>
        <Button
          variant="secondary"
          size="sm"
          icon={BarChart3}
          className={showGrades ? 'dl-toggle-on' : undefined}
          aria-pressed={showGrades}
          onClick={toggleGrades}
        >
          Grades: {showGrades ? 'shown' : 'hidden'}
        </Button>
        {layer && onEstimate && (
          <Button variant="secondary" size="sm" onClick={() => onEstimate(layer, layerLabel(layer), summary.count)}>
            + Estimate
          </Button>
        )}
      </div>
      {groups.map((group) => (group.rows.length > 0 || group.key === 'use') && (
        <div key={group.key} className="dv-group">
          {group.title && <h3 className="dv-group-title">{group.title} · {group.rows.length}</h3>}
          {group.rows.length === 0
            ? <p className="dm-empty">{query ? 'Nothing matches that search.' : 'Nothing here.'}</p>
            : <div className="dv-cards">{group.rows.map((device) => <MachineCard key={device.id} device={device} showGrades={showGrades} />)}</div>}
        </div>
      ))}
    </section>
  );
}
