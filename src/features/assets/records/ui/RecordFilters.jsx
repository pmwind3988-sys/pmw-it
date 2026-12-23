import { Search } from '../../../../components/ui/Icons';
import { TYPES } from '../recordModel';
import { TypeIcon } from './TypeBadge';

const YES_NO = {
  signed: [['yes', 'Signed'], ['no', 'Not signed']],
  serial: [['yes', 'Has serial'], ['no', 'No serial']],
  source: [['app', 'Power App'], ['portal', 'Portal'], ['it', 'Added by IT']],
};

function Pick({ label, value, choices, onChange }) {
  return (
    <select
      className={`ior-pick${value ? ' ior-pick-on' : ''}`}
      aria-label={label}
      value={value}
      onChange={(event) => onChange(event.target.value)}
    >
      <option value="">{label}</option>
      {/* A link can name a value no record has any more. It is still what is being filtered on. */}
      {value && !choices.some(([id]) => id === value) && <option value={value}>{value}</option>}
      {choices.map(([id, text]) => <option key={id} value={id}>{text}</option>)}
    </select>
  );
}

export default function RecordFilters({ filters, options, counts, shown, onSet, onClear }) {
  const same = (values) => values.map((value) => [value, value]);
  const pick = (key, label, choices) => (
    <Pick label={label} value={filters[key]} choices={choices} onChange={(value) => onSet({ [key]: value })} />
  );
  const filtered = Object.values(filters).some(Boolean);

  return (
    <>
      <div className="ior-searchrow">
        <label className="ior-search">
          <Search size={16} />
          <input
            type="search"
            value={filters.q}
            placeholder="Name, employee no., item, serial"
            aria-label="Search records"
            onChange={(event) => onSet({ q: event.target.value })}
          />
        </label>
        <div className="ior-types" role="group" aria-label="Type">
          {['', ...TYPES].map((type) => (
            <button key={type || 'all'} type="button" aria-pressed={filters.type === type} onClick={() => onSet({ type })}>
              {type && <TypeIcon type={type} size={17} />}
              {type || 'All'} {counts[type]}
            </button>
          ))}
        </div>
      </div>
      <div className="ior-picks">
        <span className={`ior-pick ior-dates${filters.from || filters.to ? ' ior-pick-on' : ''}`}>
          <label>From <input type="date" value={filters.from} max={filters.to || undefined} onChange={(e) => onSet({ from: e.target.value })} /></label>
          <label>to <input type="date" value={filters.to} min={filters.from || undefined} onChange={(e) => onSet({ to: e.target.value })} /></label>
        </span>
        {pick('entity', 'Entity', same(options.entity))}
        {pick('item', 'Item', same(options.item))}
        {pick('position', 'Position', same(options.position))}
        {pick('signed', 'Signed', YES_NO.signed)}
        {pick('serial', 'Has serial', YES_NO.serial)}
        {pick('source', 'Source', YES_NO.source)}
        {filtered && <button type="button" className="ior-clear" onClick={onClear}>Clear all</button>}
        <span className="ior-count" role="status">{shown} record{shown === 1 ? '' : 's'}</span>
      </div>
    </>
  );
}
