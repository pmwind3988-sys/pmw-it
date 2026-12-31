import { filterOptions, MONO } from '../printers/printerSheet';

const FIELDS = [
  { field: 'region', label: 'Region' },
  { field: 'location', label: 'Location' },
  { field: 'department', label: 'Department' },
  { field: 'colour', label: 'Prints' },
];

const nameOf = (value) => (value === MONO ? 'B&W only' : value) || 'Not recorded';
const same = (a, b) => String(a).trim().toLowerCase() === String(b).trim().toLowerCase();

/**
 * One dropdown per field. Each choice says how many printers it holds, so the
 * dropdowns are also where the counts per location and department are read.
 */
export default function PrinterFilters({ printers, picked, onPick }) {
  return (
    <div className="pr-filters">
      {FIELDS.map(({ field, label }) => {
        const options = filterOptions(printers, picked, field);
        const at = field in picked ? options.findIndex(({ value }) => same(value, picked[field])) : -1;
        return (
          <label key={field} className="es-field">
            {label}
            <select className="es-input" value={at} onChange={(event) => {
              const next = { ...picked };
              const option = options[Number(event.target.value)];
              if (option) next[field] = option.value;
              else delete next[field];
              onPick(next);
            }}>
              <option value={-1}>All</option>
              {options.map(({ value, count }, index) => (
                <option key={value} value={index}>{nameOf(value)} ({count})</option>
              ))}
            </select>
          </label>
        );
      })}
    </div>
  );
}
