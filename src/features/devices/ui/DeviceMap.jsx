import { useState } from 'react';
import { Link } from 'react-router-dom';
import WorldMap from './WorldMap';
import GroupsView from './GroupsView';
import GroupEditor from './GroupEditor';
import LocationView from './LocationView';
import DepartmentView from './DepartmentView';
import EstimateDialog from './EstimateDialog';
import { EmptyState } from '../../../components/ui/Surfaces';
import { regionNamedAfter, regionOf } from '../map/regions';
import { useEstimates } from '../useEstimates';
import { usePlaceGroups } from '../usePlaceGroups';

const GROUPS_HREF = '/devices?view=map&by=groups';

/**
 * Which level of the map the address asks for. The top level reads by region
 * (the default) or by IT's own groups (`?by=groups`). Every level shares the
 * "+ Estimate" numbers and the one dialog that changes them.
 */
export default function DeviceMap({ devices, loading, params, standard }) {
  const location = params.get('location') ?? '';
  const department = params.get('department') ?? '';
  const place = params.get('place') ?? '';
  const byGroups = params.get('by') === 'groups';
  const { estimates, error: estimateError, save } = useEstimates();
  const { groups, error: groupsError, save: saveGroups } = usePlaceGroups();
  // { layer, title, listed } while the dialog is open.
  const [estimating, setEstimating] = useState(null);
  const [managing, setManaging] = useState(false);

  if (loading && devices.length === 0) return <EmptyState>Loading the register…</EmptyState>;
  if (devices.length === 0) return <EmptyState>Nothing in the register yet. Open the Import tab and drop your scan reports.</EmptyState>;

  const onEstimate = (layer, title, listed) => setEstimating({ layer, title, listed });
  const shared = { devices, estimates, onEstimate };
  const switcher = (
    <nav className="pl-by" aria-label="View Places by">
      <span>View by</span>
      <Link to="/devices?view=map" className={byGroups ? undefined : 'pl-by-on'} aria-current={byGroups ? undefined : 'page'}>Regions</Link>
      <Link to={GROUPS_HREF} className={byGroups ? 'pl-by-on' : undefined} aria-current={byGroups ? 'page' : undefined}>Groups</Link>
    </nav>
  );

  let view;
  if (place) view = <DepartmentView {...shared} place={place} region={params.get('region') ?? ''} />;
  else if (location && department) view = <DepartmentView {...shared} location={location} department={department} />;
  else if (location && regionNamedAfter(location)) {
    // A site named like its region is that region: show the region, not a site level under it.
    view = <WorldMap {...shared} params={params} regionName={regionNamedAfter(location)} switcher={switcher} />;
  } else if (location) view = <LocationView {...shared} location={location} standard={standard} />;
  else if (byGroups) view = <GroupsView {...shared} groups={groups} switcher={switcher} onManage={() => setManaging(true)} />;
  else view = <WorldMap {...shared} params={params} switcher={switcher} />;

  return (
    <>
      {estimateError && <p className="pl-note">{estimateError}</p>}
      {byGroups && groupsError && <p className="pl-note">{groupsError}</p>}
      {view}
      {estimating && (
        <EstimateDialog
          layer={estimating.layer}
          title={estimating.title}
          listed={estimating.listed ?? countListed(devices, estimating.layer)}
          estimates={estimates}
          onSave={save}
          onClose={() => setEstimating(null)}
        />
      )}
      {managing && (
        <GroupEditor devices={devices} groups={groups} estimates={estimates} onSave={saveGroups} onClose={() => setManaging(false)} />
      )}
    </>
  );
}

/** How many real machines a layer holds, for the dialog's first line. */
function countListed(devices, layer) {
  const at = String(layer.location ?? '').toUpperCase();
  const dept = String(layer.department ?? '').toLowerCase();
  if (layer.place === 'stash') return devices.filter((d) => d.status === 'Spare' && regionOf(d.location) === layer.region).length;
  return devices.filter((d) => {
    if (d.status === 'Retired') return false;
    if (at && String(d.location ?? '').trim().toUpperCase() !== at) return false;
    if (dept && String(d.department ?? '').trim().toLowerCase() !== dept) return false;
    if (!at && layer.region) return regionOf(d.location) === layer.region;
    return true;
  }).length;
}
