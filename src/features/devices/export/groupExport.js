import { groupView, isLabelMember, memberName } from '../map/groups.js';
import { estimatedAt, estimateBreakdown, layerLabel, layerOf } from '../map/estimates.js';
import { regionOf } from '../map/regions.js';
import { statusOf } from '../lifecycle/status.js';
import { labelOf } from '../deviceFilters.js';

/**
 * What the Groups view's export holds, as plain rows: one array per sheet, in
 * the order the screen shows them -- groups largest first (Everything else
 * last), each group's pieces largest first, machines by group, piece,
 * department and computer name. Pure, so every figure is checked without a
 * spreadsheet. The workbook, CSV and print layouts only draw these rows.
 */

const typeOf = (d) => {
  if (d.deviceType === 'Laptop') return 'Laptop';
  if (d.deviceType === 'Desktop') return 'PC';
  return 'Not known';
};

const kindOf = (member) => {
  if (isLabelMember(member)) return 'Estimate label';
  if (!member.location) return 'Whole region';
  if (member.department) return 'Department';
  if (member.location === member.region.toUpperCase()) return 'Whole region';
  return 'Whole site';
};

const byText = (a, b) => String(a ?? '').localeCompare(String(b ?? ''), undefined, { sensitivity: 'base', numeric: true });

export const EVERYTHING_ELSE = 'Everything else';

export function buildGroupExport(devices, groups, estimates = [], { now = Date.now() } = {}) {
  const view = groupView(devices, groups, estimates);
  const allEst = estimatedAt(estimates, {}).count;
  const whole = view.total + allEst;
  const share = (n) => (whole ? n / whole : 0);

  // Every piece, as one shape: the groups' own, then Everything else's sites, stashes and no location.
  const pieceOf = (group, row, overrides = {}) => {
    const est = estimatedAt(row.estimates ?? [], {});
    const member = row.member ?? {};
    return {
      group,
      piece: overrides.piece ?? memberName(member),
      kind: overrides.kind ?? kindOf(member),
      region: overrides.region ?? (isLabelMember(member) ? '' : member.region),
      site: overrides.site ?? (isLabelMember(member) ? '' : member.location),
      department: overrides.department ?? (isLabelMember(member) ? '' : member.department),
      laptops: row.laptops ?? 0,
      pcs: row.desktops ?? 0,
      notKnown: row.other ?? 0,
      machines: row.count ?? 0,
      estimated: est.count,
      estimateLabels: estimateBreakdown(est),
      total: (row.count ?? 0) + est.count,
      share: share((row.count ?? 0) + est.count),
      list: row.machines ?? [],
      estimates: row.estimates ?? [],
    };
  };

  const blocks = view.groups.map((g) => ({
    name: g.name,
    pieces: g.rows.map((r) => pieceOf(g.name, r)),
  }));
  blocks.push({
    name: EVERYTHING_ELSE,
    pieces: [
      ...view.rest.rows.map((r) => pieceOf(EVERYTHING_ELSE, r, { kind: r.member.location ? 'Site' : 'Whole region' })),
      ...view.rest.stash.map((s) => pieceOf(EVERYTHING_ELSE, s, {
        piece: `IT Stash · ${s.region}`, kind: 'IT Stash', region: s.region, site: '', department: '',
      })),
      ...(view.rest.noLocation.count ? [pieceOf(EVERYTHING_ELSE, view.rest.noLocation, {
        piece: 'No location', kind: 'No location', region: '', site: '', department: '',
      })] : []),
    ],
  });
  for (const b of blocks) b.pieces.sort((x, y) => y.total - x.total || byText(x.piece, y.piece));
  const sum = (list, key) => list.reduce((s, p) => s + p[key], 0);
  for (const b of blocks) {
    b.total = sum(b.pieces, 'total');
  }
  // Groups largest first, as on screen; Everything else always last.
  const rest = blocks.pop();
  blocks.sort((x, y) => y.total - x.total || byText(x.name, y.name));
  if (rest.pieces.length) blocks.push(rest);

  const summary = blocks.map((b, i) => ({
    order: i + 1,
    group: b.name,
    pieces: b.pieces.map((p) => p.piece).join('; '),
    laptops: sum(b.pieces, 'laptops'),
    pcs: sum(b.pieces, 'pcs'),
    notKnown: sum(b.pieces, 'notKnown'),
    machines: sum(b.pieces, 'machines'),
    estimated: sum(b.pieces, 'estimated'),
    total: b.total,
    share: share(b.total),
  }));

  // The table rows without the machine and estimate lists each piece carries for the other sheets.
  const pieces = blocks.flatMap((b) => b.pieces.map((p) => {
    const row = { ...p };
    delete row.list;
    delete row.estimates;
    return row;
  }));

  const machines = blocks.flatMap((b) => b.pieces.flatMap((p) => [...p.list]
    .sort((x, y) => byText(labelOf(x.department), labelOf(y.department)) || byText(x.computerName, y.computerName))
    .map((d) => ({
      group: b.name,
      piece: p.piece,
      computer: d.computerName ?? '',
      owner: d.owner ?? '',
      region: d.location ? regionOf(d.location) : '',
      site: String(d.location ?? '').trim().toUpperCase(),
      department: d.department ?? '',
      type: typeOf(d),
      status: statusOf(d),
      serial: d.serialNumber ?? '',
    }))));

  const estimateRows = blocks.flatMap((b) => b.pieces.flatMap((p) => p.estimates.map((e) => {
    const l = layerOf(e);
    return {
      group: b.name,
      piece: p.piece,
      label: e.label || '',
      addedTo: layerLabel(l),
      laptops: e.laptops ?? 0,
      pcs: e.desktops ?? 0,
      total: (e.laptops ?? 0) + (e.desktops ?? 0),
      note: e.note ?? '',
      setBy: e.setBy ?? '',
      setOn: e.setOn ? new Date(e.setOn) : null,
    };
  })));

  return {
    title: 'Places by group',
    madeOn: new Date(now),
    total: view.total,
    estimated: allEst,
    summary,
    pieces,
    machines,
    estimates: estimateRows,
  };
}

/** The pieces table as CSV text: a header row, then one line per piece, Excel-safe. */
export function piecesCsv(exported) {
  const head = ['Group', 'Piece', 'Kind', 'Region', 'Site', 'Department', 'Laptops', 'PCs', 'Not known', 'Machines', 'Estimated', 'Estimate labels', 'Total', 'Share %'];
  const cell = (v) => {
    const t = String(v ?? '');
    // A leading = + - @ would run as a formula in Excel; quote it as text.
    const safe = /^[=+\-@]/.test(t) ? `'${t}` : t;
    return /[",\n\r]/.test(safe) ? `"${safe.replace(/"/g, '""')}"` : safe;
  };
  const lines = exported.pieces.map((p) => [
    p.group, p.piece, p.kind, p.region, p.site, p.department, p.laptops, p.pcs, p.notKnown,
    p.machines, p.estimated, p.estimateLabels, p.total, Math.round(p.share * 1000) / 10,
  ].map(cell).join(','));
  // A byte-order mark so Excel opens it as UTF-8 (the › in piece names).
  return `\uFEFF${[head.join(','), ...lines].join('\r\n')}\r\n`;
}
