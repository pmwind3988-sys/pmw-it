import { Link } from 'react-router-dom';
import { plural } from '../../../utils/plural';
import { estimateBreakdown, layerLabel } from '../map/estimates';

/**
 * Ranked bars for the Places tab. One block per group (a region, or "Whole
 * company" for no location), one row per place, largest first, each bar split
 * into the parts it holds. Every row and every real piece is a link to the
 * next level down. Colour only tells neighbouring pieces apart; it never means
 * a grade.
 *
 * "+ Estimate" numbers (map/estimates.js) are drawn as DASHED pieces at the
 * end of a bar, one per label, the label written on it when there is one and
 * hidden when there is not. They add to the count beside the bar as "+N est."
 * and are never a row of their own.
 *
 * `groups` are `{ key, title, figure?, layer?, estimate?, rows }`; a row is
 * `{ key, name, sub, count, share, to, kind?, segments?, estimate?, layer? }`,
 * where a segment is `{ key, name, count, to }` and an estimate is
 * `{ count, labels: [{ label, count }] }`. `max` is the count (estimates
 * included) the widest bar stands for. `onEstimate(layer, title)` opens the
 * "+ Estimate" dialog for a row or group that carries a `layer`.
 */
export default function PlaceBars({ groups, max, label, onEstimate }) {
  // The widest bar leaves room for its count after it, so no count ever spills past the edge.
  const barWidth = (n) => `calc((100% - 96px) * ${max ? n / max : 0})`;
  const addButton = (layer, name, text) => onEstimate && layer && (
    <button type="button" className="pl-add" onClick={() => onEstimate(layer, layerLabel(layer))}
      aria-label={`+ Estimate for ${name}`} title={`+ Estimate for ${layerLabel(layer)}`}>
      {text}
    </button>
  );
  return (
    <div className="pl" role="list" aria-label={label}>
      {groups.map((group) => (
        <section key={group.key} className="pl-group" role="listitem" aria-label={group.title}>
          <header className="pl-group-head">
            <h3>{group.title}</h3>
            <span className="pl-group-figure">
              {group.figure}
              {group.estimate?.count > 0 && (
                <span className="pl-est" title={estimateBreakdown(group.estimate)}> +{group.estimate.count} est.</span>
              )}
            </span>
            {addButton(group.layer, group.title, '+ Estimate')}
          </header>
          <ul className="pl-rows">
            {group.rows.map((row) => {
              const est = row.estimate?.count ?? 0;
              const total = row.count + est;
              const piece = (n) => `${total ? (n / total) * 100 : 0}%`;
              return (
                <li key={row.key} className={`pl-row${row.kind ? ` pl-row-${row.kind}` : ''}`}>
                  {/* A group in the Groups view has no page of its own: its name is text, its pieces are the links. */}
                  {row.to ? (
                    <Link className="pl-name" to={row.to}
                      aria-label={`${row.name}, ${plural(row.count, 'machine')}${est ? `, plus ${est} estimated` : ''}, ${row.share}%`}>
                      <strong>{row.name}</strong>
                      <span>{row.sub}</span>
                    </Link>
                  ) : (
                    <span className="pl-name pl-name-text">
                      <strong>{row.name}</strong>
                      <span>{row.sub}</span>
                    </span>
                  )}
                  <div className="pl-track">
                    {row.segments?.length || est
                      ? (
                        <span className="pl-bar" style={{ width: barWidth(total) }}>
                          {!row.segments?.length && row.count > 0 && (
                            <span className={`pl-seg pl-seg-${row.kind ?? 'plain'}`} style={{ width: piece(row.count) }} aria-hidden="true" />
                          )}
                          {(row.segments ?? []).map((seg, i) => (
                            <Link
                              key={seg.key}
                              to={seg.to}
                              className={`pl-seg${i % 2 ? ' pl-seg-alt' : ''}`}
                              style={{ width: piece(seg.count) }}
                              title={`${row.name} › ${seg.name}: ${plural(seg.count, 'machine')}`}
                              aria-label={`${row.name}, ${seg.name}, ${plural(seg.count, 'machine')}`}
                            >
                              {max && seg.count / max >= 0.12 && <span>{seg.name} {seg.count}</span>}
                            </Link>
                          ))}
                          {(row.estimate?.labels ?? []).map((part) => (
                            <span
                              key={`est-${part.label}`}
                              className="pl-seg pl-seg-est"
                              style={{ width: piece(part.count) }}
                              title={`Estimated${part.label ? `, ${part.label}` : ''}: ${part.count}`}
                            >
                              {max && part.count / max >= 0.1 && <span>{part.label ? `${part.label} ${part.count}` : part.count}</span>}
                            </span>
                          ))}
                        </span>
                      )
                      : <span className={`pl-seg pl-seg-${row.kind ?? 'plain'}`} style={{ width: row.count ? barWidth(row.count) : '3px' }} aria-hidden="true" />}
                    <span className="pl-count">
                      {row.count}
                      {est > 0 && <span className="pl-est" title={estimateBreakdown(row.estimate)}> +{est} est.</span>}
                    </span>
                  </div>
                  <span className="pl-share">{row.share}%</span>
                  <span className="pl-add-cell">{addButton(row.layer, row.name, '+')}</span>
                </li>
              );
            })}
          </ul>
        </section>
      ))}
    </div>
  );
}
