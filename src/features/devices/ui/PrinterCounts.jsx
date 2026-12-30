import { Card } from '../../../components/ui/Surfaces';
import { countPrinters, MONO } from '../printers/printerSheet';

const GROUPS = [
  { field: 'location', title: 'By location' },
  { field: 'department', title: 'By department' },
  { field: 'colour', title: 'Colour or B&W' },
];

/**
 * How many printers are at each location, in each department, and in colour.
 * Every line is a button that narrows the table below to the printers it
 * counted; pressing it again lifts that.
 */
export default function PrinterCounts({ printers, picked, onPick }) {
  const toggle = (field, value) => {
    const next = { ...picked };
    if (next[field] === value) delete next[field];
    else next[field] = value;
    onPick(next);
  };

  return (
    <Card className="pr-counts">
      {GROUPS.map(({ field, title }) => (
        <section key={field} aria-label={title}>
          <h2>{title}</h2>
          <ul>
            {countPrinters(printers, field).map(({ value, count, colour, mono }) => (
              <li key={value}>
                <button type="button" aria-pressed={picked[field] === value} onClick={() => toggle(field, value)}>
                  <span>
                    {(value === MONO ? 'B&W only' : value) || 'Not recorded'}
                    {field !== 'colour' && (
                      <small>{[colour && `${colour} colour`, mono && `${mono} B&W`].filter(Boolean).join(', ')}</small>
                    )}
                  </span>
                  <strong>{count}</strong>
                </button>
              </li>
            ))}
          </ul>
        </section>
      ))}
    </Card>
  );
}
