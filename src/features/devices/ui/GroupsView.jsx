import { useMemo } from 'react';
import { Link } from 'react-router-dom';
import PlaceBars from './PlaceBars';
import Button from '../../../components/ui/Button';
import GroupExportMenu from './GroupExportMenu';
import { PLACES } from '../map/zones';
import { groupView, isLabelMember } from '../map/groups';
import { shareOf, typeLine } from '../map/regions';
import { estimatedAt, layerLabel } from '../map/estimates';
import { mapHref } from '../map/mapLinks';
import { plural } from '../../../utils/plural';

const GROUPS_HREF = '/devices?view=map&by=groups';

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
  // Everything, estimates included: the one total this view shows.
  const whole = view.total + estimatedAt(estimates, {}).count;

  // In the Groups view an estimate is simply part of the count: no "+N est.", no dashed
  // piece, no label of its own. It joins the piece it was claimed by, and its laptops and
  // PCs join the group's split. (Regions still shows estimates apart, labelled.)
  const withEstimates = (row) => {
    const est = estimatedAt(row.estimates ?? [], {});
    return {
      count: (row.count ?? 0) + est.count,
      laptops: (row.laptops ?? 0) + est.laptops,
      desktops: (row.desktops ?? 0) + est.desktops,
      other: row.other ?? 0,
    };
  };
  const add = (list) => list.reduce((t, r) => ({
    count: t.count + r.count, laptops: t.laptops + r.laptops, desktops: t.desktops + r.desktops, other: t.other + r.other,
  }), { count: 0, laptops: 0, desktops: 0, other: 0 });

  const groupRows = view.groups.map((g) => {
    const pieces = g.rows.map((r) => ({ row: r, ...withEstimates(r) }));
    const totals = add(pieces);
    return {
      key: g.id,
      name: g.name,
      sub: totals.count ? typeLine(totals) : 'nothing here yet',
      count: totals.count,
      share: shareOf(totals.count, whole),
      segments: pieces.filter((p) => p.count).map((p) => ({
        key: p.row.key,
        name: isLabelMember(p.row.member) ? p.row.member.label : pieceName(p.row.member),
        count: p.count,
        to: isLabelMember(p.row.member) ? GROUPS_HREF : hrefOf(p.row.member),
      })),
    };
  }).sort((a, b) => b.count - a.count);

  const restPieces = view.rest.rows.map((r) => ({ row: r, ...withEstimates(r) }));
  const restTotals = add([
    ...restPieces,
    ...view.rest.stash.map((st) => withEstimates(st)),
    withEstimates(view.rest.noLocation),
  ]);
  const restRow = {
    key: 'rest',
    kind: 'rest',
    name: view.groups.length ? 'Everything else' : 'Everything',
    sub: `${typeLine(restTotals)} · IT Stashes and no location included`,
    count: restTotals.count,
    share: shareOf(restTotals.count, whole),
    segments: [
      ...restPieces.filter((p) => p.count).sort((a, b) => b.count - a.count).map((p) => ({
        key: p.row.key, name: pieceName(p.row.member), count: p.count, to: hrefOf(p.row.member),
      })),
      // A stash's estimates are part of its piece, like everywhere else in this view.
      ...view.rest.stash.map((st) => ({ st, count: withEstimates(st).count })).filter((x) => x.count).map(({ st, count }) => ({
        key: `stash-${st.region}`, name: `IT Stash ${st.region}`, count, to: mapHref({ place: PLACES.STASH, region: st.region }),
      })),
      ...(view.rest.noLocation.count ? [{
        key: 'nolocation', name: 'No location', count: view.rest.noLocation.count, to: mapHref({ place: PLACES.NO_LOCATION }),
      }] : []),
    ],
  };

  const rows = [...groupRows, ...(restRow.count ? [restRow] : [])];
  const max = Math.max(1, ...rows.map((r) => r.count));
  const warnings = view.overlaps.filter((o) => o.kind !== 'part');
  const minus = view.overlaps.filter((o) => o.kind === 'part');

  return (
    <section className="dm">
      <header className="pl-head">
        <div className="dm-head">
          <h2 className="dm-title">Where the machines are</h2>
          <p className="dm-sub">
            {plural(whole, 'machine')} · {plural(view.groups.length, 'group')} · the same total as by region
          </p>
        </div>
        <div className="pl-head-tools">
          {switcher}
          <GroupExportMenu devices={devices} groups={groups} estimates={estimates} />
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
        groups={[{ key: 'groups', title: 'Groups', figure: plural(whole, 'machine'), rows }]}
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
