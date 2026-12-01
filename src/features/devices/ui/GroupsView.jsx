import { useMemo } from 'react';
import { Link } from 'react-router-dom';
import PlaceBars from './PlaceBars';
import Button from '../../../components/ui/Button';
import { PLACES } from '../map/zones';
import { groupView } from '../map/groups';
import { shareOf, typeLine } from '../map/regions';
import {
  estimatedAt, estimateTag, layerLabel,
} from '../map/estimates';
import { mapHref } from '../map/mapLinks';
import { plural } from '../../../utils/plural';

/** Where a piece opens: a department's machines, a site, or a region. */
const hrefOf = (member) => {
  if (member.department) return mapHref({ location: member.location, department: member.department });
  if (member.location) return mapHref({ location: member.location });
  return mapHref({ region: member.region });
};

/**
 * Places read by IT's own groups instead of by region (map/groups.js). Each
 * group is a block of its pieces; whatever no group holds -- every IT Stash
 * and the machines with no location included -- is "Everything else", so the
 * view adds up to the same company total as Regions.
 */
export default function GroupsView({
  devices, groups, estimates = [], onEstimate, onManage, switcher,
}) {
  const view = useMemo(() => groupView(devices, groups, estimates), [devices, groups, estimates]);
  const allEst = estimatedAt(estimates, {});
  const whole = view.total + allEst.count;

  const pieceRow = (row) => {
    const estimate = estimatedAt(row.estimates, {});
    const to = hrefOf(row.member);
    return {
      key: row.key,
      name: row.name,
      sub: row.count ? typeLine(row) : (estimate.count ? 'estimated only' : 'nothing here yet'),
      count: row.count,
      estimate,
      layer: row.member,
      share: shareOf(row.count + estimate.count, whole),
      to,
      segments: row.departments.map((dept) => ({
        key: dept.name,
        name: dept.name,
        count: dept.count,
        to: row.member.location ? mapHref({ location: row.member.location, department: dept.name }) : to,
      })),
    };
  };

  const blocks = [
    ...view.groups.map((g) => {
      const estimate = estimatedAt(g.estimates, {});
      return {
        key: g.id,
        title: g.name,
        estimate,
        figure: `${plural(g.count, 'machine')} · ${shareOf(g.count + estimate.count, whole)}% · ${typeLine(g)}`,
        rows: g.rows.map(pieceRow).sort((a, b) => (b.count + b.estimate.count) - (a.count + a.estimate.count)),
      };
    }),
    {
      key: 'rest',
      title: view.groups.length ? 'Everything else' : 'Everything',
      figure: `${plural(view.rest.count, 'machine')} · ${shareOf(view.rest.count, whole)}%`,
      rows: [
        ...view.rest.rows.map(pieceRow).sort((a, b) => (b.count + b.estimate.count) - (a.count + a.estimate.count)),
        ...view.rest.stash.map((s) => ({
          key: `stash-${s.region}`,
          kind: 'stash',
          name: `IT Stash · ${s.region}`,
          sub: `ready to hand out · ${typeLine(s)}`,
          count: s.count,
          share: shareOf(s.count, whole),
          to: mapHref({ place: PLACES.STASH, region: s.region }),
        })),
        ...(view.rest.noLocation.count ? [{
          key: 'nolocation',
          kind: 'none',
          name: 'No location',
          sub: `give these a place · ${typeLine(view.rest.noLocation)}`,
          count: view.rest.noLocation.count,
          share: shareOf(view.rest.noLocation.count, whole),
          to: mapHref({ place: PLACES.NO_LOCATION }),
        }] : []),
      ],
    },
  ].filter((b) => b.rows.length);
  const max = Math.max(1, ...blocks.flatMap((b) => b.rows.map((r) => r.count + (r.estimate?.count ?? 0))));

  return (
    <section className="dm">
      <header className="pl-head">
        <div className="dm-head">
          <h2 className="dm-title">Where the machines are</h2>
          <p className="dm-sub">
            {plural(view.total, 'machine')}{allEst.count ? ` ${estimateTag(allEst)}` : ''} · {plural(view.groups.length, 'group')} · the same total as by region
          </p>
        </div>
        <div className="pl-head-tools">
          {switcher}
          <Button variant="secondary" size="sm" onClick={onManage}>Manage groups</Button>
        </div>
      </header>

      {view.overlaps.length > 0 && (
        <div className="pl-note" role="status">
          Counted once, in the first group that holds them:{' '}
          {view.overlaps.map((o) => `${layerLabel(o.member)} is in ${o.group} but counts in ${o.countsIn}`).join('; ')}.
        </div>
      )}

      {view.groups.length === 0 && (
        <p className="pl-note">
          No groups yet. A group mixes pieces from any region, for example KL as Perak › KL plus Winabumi › KL.{' '}
          <button type="button" className="pl-link" onClick={onManage}>Make the first group</button>
        </p>
      )}

      <PlaceBars groups={blocks} max={max} label="Places by group, largest first" onEstimate={onEstimate} />

      <p className="pl-foot">
        Each machine counts once, in the first group that holds it; everything no group holds is in {view.groups.length ? 'Everything else' : 'Everything'}.
        {' '}<Link to={mapHref({ place: PLACES.GRAVEYARD })}>Retired machines</Link> are not counted.
      </p>
    </section>
  );
}
