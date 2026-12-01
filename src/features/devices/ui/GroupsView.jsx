import { useMemo } from 'react';
import { Link } from 'react-router-dom';
import PlaceBars from './PlaceBars';
import Button from '../../../components/ui/Button';
import { PLACES } from '../map/zones';
import { groupView, isLabelMember } from '../map/groups';
import { shareOf, typeLine } from '../map/regions';
import { estimatedAt, estimateTag, layerLabel } from '../map/estimates';
import { mapHref } from '../map/mapLinks';
import { plural } from '../../../utils/plural';

/** Where a piece opens: a department's machines, a site, or a region. */
const hrefOf = (member) => {
  if (member.department) return mapHref({ location: member.location, department: member.department });
  if (member.location) return mapHref({ location: member.location });
  return mapHref({ region: member.region });
};

/** The short name a piece gets inside its group's bar: "Perak › KL" reads "Perak KL". */
const pieceName = (member) => layerLabel(member).replace(/ › /g, ' ');

/**
 * Places read by IT's own groups instead of by region (map/groups.js): ONE
 * row per group, its bar split into its pieces (KL = Perak KL 4 + Winabumi KL 2)
 * and its estimates dashed at the end; then one "Everything else" row for what
 * no group holds -- every IT Stash and the machines with no location included
 * -- so the view adds up to the same company total as Regions.
 */
export default function GroupsView({
  devices, groups, estimates = [], onManage, switcher,
}) {
  const view = useMemo(() => groupView(devices, groups, estimates), [devices, groups, estimates]);
  const allEst = estimatedAt(estimates, {});
  const whole = view.total + allEst.count;

  const groupRows = view.groups.map((g) => {
    const estimate = estimatedAt(g.estimates, {});
    const placePieces = g.rows.filter((r) => !isLabelMember(r.member));
    return {
      key: g.id,
      name: g.name,
      sub: g.count ? typeLine(g) : (estimate.count ? 'estimated only' : 'nothing here yet'),
      count: g.count,
      estimate,
      share: shareOf(g.count + estimate.count, whole),
      segments: placePieces.filter((r) => r.count).map((r) => ({
        key: r.key,
        name: pieceName(r.member),
        count: r.count,
        to: hrefOf(r.member),
      })),
    };
  }).sort((a, b) => (b.count + b.estimate.count) - (a.count + a.estimate.count));

  const restEstimates = view.rest.rows.flatMap((r) => r.estimates);
  const restEst = estimatedAt(restEstimates, {});
  const restTypes = {
    laptops: view.rest.rows.reduce((s, r) => s + r.laptops, 0) + view.rest.stash.reduce((s, r) => s + r.laptops, 0) + view.rest.noLocation.laptops,
    desktops: view.rest.rows.reduce((s, r) => s + r.desktops, 0) + view.rest.stash.reduce((s, r) => s + r.desktops, 0) + view.rest.noLocation.desktops,
    other: view.rest.rows.reduce((s, r) => s + r.other, 0) + view.rest.stash.reduce((s, r) => s + r.other, 0) + view.rest.noLocation.other,
  };
  const restRow = {
    key: 'rest',
    kind: 'rest',
    name: view.groups.length ? 'Everything else' : 'Everything',
    sub: `${typeLine(restTypes)} · IT Stashes and no location included`,
    count: view.rest.count,
    estimate: restEst,
    share: shareOf(view.rest.count + restEst.count, whole),
    segments: [
      ...view.rest.rows.filter((r) => r.count).sort((a, b) => b.count - a.count).map((r) => ({
        key: r.key, name: pieceName(r.member), count: r.count, to: hrefOf(r.member),
      })),
      ...view.rest.stash.map((s) => ({
        key: `stash-${s.region}`, name: `IT Stash ${s.region}`, count: s.count, to: mapHref({ place: PLACES.STASH, region: s.region }),
      })),
      ...(view.rest.noLocation.count ? [{
        key: 'nolocation', name: 'No location', count: view.rest.noLocation.count, to: mapHref({ place: PLACES.NO_LOCATION }),
      }] : []),
    ],
  };

  const rows = [...groupRows, ...(restRow.count || restRow.estimate.count ? [restRow] : [])];
  const max = Math.max(1, ...rows.map((r) => r.count + (r.estimate?.count ?? 0)));
  const warnings = view.overlaps.filter((o) => o.kind !== 'part');
  const minus = view.overlaps.filter((o) => o.kind === 'part');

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

      {warnings.length > 0 && (
        <div className="pl-note pl-note-warn" role="status">
          {warnings.map((o) => (o.kind === 'estimate'
            ? `${o.member.label} estimates in ${o.group} are counted in ${o.countsIn}, which comes first.`
            : `${layerLabel(o.member)} in ${o.group} is entirely counted in ${o.countsIn}, which comes first.`)).join(' ')}
        </div>
      )}
      {minus.length > 0 && (
        <p className="pl-note">
          {minus.map((o) => `${o.group} counts ${layerLabel(o.member)} minus ${o.minus.map((x) => `${x.member.department || x.member.location} (in ${x.group})`).join(', ')}.`).join(' ')}
        </p>
      )}

      {view.groups.length === 0 && (
        <p className="pl-note">
          No groups yet. A group mixes pieces from any region, for example KL as Perak › KL plus Winabumi › KL.{' '}
          <button type="button" className="pl-link" onClick={onManage}>Make the first group</button>
        </p>
      )}

      <PlaceBars
        groups={[{ key: 'groups', title: 'Groups', figure: `${plural(view.total, 'machine')}${allEst.count ? ` ${estimateTag(allEst)}` : ''}`, rows }]}
        max={max}
        label="Places by group, largest first"
      />

      <p className="pl-foot">
        Each bar is split into the group&apos;s pieces; select one to see its machines. Each machine counts once, in the first
        group that holds it. <Link to={mapHref({ place: PLACES.GRAVEYARD })}>Retired machines</Link> are not counted.
      </p>
    </section>
  );
}
