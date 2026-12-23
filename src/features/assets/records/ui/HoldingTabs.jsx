import { Link } from 'react-router-dom';

/** "Who has what" read two ways: what people hold today, and the IN / OUT paperwork. */
export default function HoldingTabs({ view }) {
  const tab = (id, to, label) => (
    <Link to={to} aria-current={view === id ? 'page' : undefined}>{label}</Link>
  );
  return (
    <nav className="ior-tabs" aria-label="Who has what">
      {tab('holding', '/assets/people', 'Holding now')}
      {tab('records', '/assets/people?view=records', 'In / Out records')}
    </nav>
  );
}
