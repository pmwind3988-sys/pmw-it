import { Link } from 'react-router-dom';
import { plural } from '../../../utils/plural';

/**
 * Ranked bars for the Places tab. One block per group (a region, or "Whole
 * company" for the stash and no location), one row per place, largest first,
 * each bar split into the parts it holds. Every row and every piece is a link
 * to the next level down. Colour only tells neighbouring pieces apart; it
 * never means a grade.
 *
 * `groups` are `{ key, title, figure?, rows }`; a row is
 * `{ key, name, sub, count, share, to, kind?, segments? }`, where a segment is
 * `{ key, name, count, to }`. `max` is the count the widest bar stands for.
 */
export default function PlaceBars({ groups, max, label }) {
  // The widest bar leaves room for its count after it, so no count ever spills past the edge.
  const barWidth = (n) => `calc((100% - 48px) * ${max ? n / max : 0})`;
  return (
    <div className="pl" role="list" aria-label={label}>
      {groups.map((group) => (
        <section key={group.key} className="pl-group" role="listitem" aria-label={group.title}>
          <header className="pl-group-head">
            <h3>{group.title}</h3>
            {group.figure && <span className="pl-group-figure">{group.figure}</span>}
          </header>
          <ul className="pl-rows">
            {group.rows.map((row) => (
              <li key={row.key} className={`pl-row${row.kind ? ` pl-row-${row.kind}` : ''}`}>
                <Link className="pl-name" to={row.to} aria-label={`${row.name}, ${plural(row.count, 'machine')}, ${row.share}%`}>
                  <strong>{row.name}</strong>
                  <span>{row.sub}</span>
                </Link>
                <div className="pl-track">
                  {row.segments?.length
                    ? <span className="pl-bar" style={{ width: barWidth(row.count) }}>{row.segments.map((seg, i) => (
                      <Link
                        key={seg.key}
                        to={seg.to}
                        className={`pl-seg${i % 2 ? ' pl-seg-alt' : ''}`}
                        style={{ width: `${(seg.count / row.count) * 100}%` }}
                        title={`${row.name} › ${seg.name}: ${plural(seg.count, 'machine')}`}
                        aria-label={`${row.name}, ${seg.name}, ${plural(seg.count, 'machine')}`}
                      >
                        {max && seg.count / max >= 0.12 && <span>{seg.name} {seg.count}</span>}
                      </Link>
                    ))}</span>
                    : <span className={`pl-seg pl-seg-${row.kind ?? 'plain'}`} style={{ width: row.count ? barWidth(row.count) : '3px' }} aria-hidden="true" />}
                  <span className="pl-count">{row.count}</span>
                </div>
                <span className="pl-share">{row.share}%</span>
              </li>
            ))}
          </ul>
        </section>
      ))}
    </div>
  );
}
