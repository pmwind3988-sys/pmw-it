import { createPortal } from 'react-dom';
import { formatMYT } from '../../../utils/malaysiaTime';

const pct = (share) => `${(share * 100).toFixed(1)}%`;

/**
 * The Groups view as a printable report, for "Save as PDF": the summary, then
 * each group's pieces under its own heading. Hidden on screen; when printing,
 * the page shows this and nothing else, so it sits directly under <body> (`body.pl-printing` in devices-places.css).
 */
export default function GroupsPrint({ exported }) {
  const blocks = exported.summary.map((s) => ({
    ...s,
    pieces: exported.pieces.filter((p) => p.group === s.group),
  }));
  const totals = exported.summary.reduce((t, s) => ({
    laptops: t.laptops + s.laptops, pcs: t.pcs + s.pcs, machines: t.machines + s.machines,
    estimated: t.estimated + s.estimated, total: t.total + s.total,
  }), { laptops: 0, pcs: 0, machines: 0, estimated: 0, total: 0 });

  return createPortal(
    <div className="pl-print" aria-hidden="true">
      <h1>{exported.title}</h1>
      <p className="pl-print-sub">
        {exported.total} machines{exported.estimated ? ` + ${exported.estimated} estimated` : ''} · made {formatMYT(exported.madeOn.getTime(), 'datetime12')}
      </p>

      <h2>Summary</h2>
      <table>
        <thead>
          <tr><th>Group</th><th>Pieces</th><th>Laptops</th><th>PCs</th><th>Machines</th><th>Estimated</th><th>Total</th><th>Share</th></tr>
        </thead>
        <tbody>
          {exported.summary.map((s) => (
            <tr key={s.group}>
              <th scope="row">{s.group}</th><td>{s.pieces}</td><td>{s.laptops}</td><td>{s.pcs}</td>
              <td>{s.machines}</td><td>{s.estimated || ''}</td><td>{s.total}</td><td>{pct(s.share)}</td>
            </tr>
          ))}
        </tbody>
        <tfoot>
          <tr>
            <th scope="row">Total</th><td /><td>{totals.laptops}</td><td>{totals.pcs}</td>
            <td>{totals.machines}</td><td>{totals.estimated || ''}</td><td>{totals.total}</td><td>100%</td>
          </tr>
        </tfoot>
      </table>

      {blocks.map((b) => (
        <section key={b.group} className="pl-print-group">
          <h2>{b.group} <span>{b.total} · {pct(b.share)}</span></h2>
          <table>
            <thead>
              <tr><th>Piece</th><th>Kind</th><th>Laptops</th><th>PCs</th><th>Machines</th><th>Estimated</th><th>Total</th><th>Share</th></tr>
            </thead>
            <tbody>
              {b.pieces.map((p) => (
                <tr key={`${p.group}|${p.piece}`}>
                  <th scope="row">{p.piece}{p.estimateLabels ? <small> ({p.estimateLabels})</small> : null}</th>
                  <td>{p.kind}</td><td>{p.laptops}</td><td>{p.pcs}</td><td>{p.machines}</td>
                  <td>{p.estimated || ''}</td><td>{p.total}</td><td>{pct(p.share)}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </section>
      ))}
    </div>,
    document.body,
  );
}
