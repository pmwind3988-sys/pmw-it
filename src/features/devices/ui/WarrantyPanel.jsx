import { useId, useState } from 'react';
import { Card } from '../../../components/ui/Surfaces';
import Button from '../../../components/ui/Button';
import { Copy, Check, Trash2 } from '../../../components/ui/Icons';
import { parseDay } from '../../forms/requestForm';
import {
  WARRANTY_STATUS, checkUrlOf, cleanEntries, daysLeft, mainOf, serialOf, statusOf, vendorLabel, vendorOf,
} from '../warranty/warranty';

const TONE = {
  [WARRANTY_STATUS.expired]: 'bad',
  [WARRANTY_STATUS.soon]: 'warn',
  [WARRANTY_STATUS.ok]: 'good',
  [WARRANTY_STATUS.unchecked]: 'unknown',
};

const pad = (n) => String(n).padStart(2, '0');
const toInput = (ms) => {
  if (typeof ms !== 'number') return '';
  const d = new Date(ms);
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
};
const dayText = (ms) => new Date(ms).toLocaleDateString('en-GB', { day: 'numeric', month: 'short', year: 'numeric' });
const blankRow = () => ({ name: '', day: '', main: false });

/**
 * The machine's warranties. "Check at Dell / HP" opens the maker's page with
 * the serial filled in; IT copies what it says into the rows here. The main
 * warranty is the one the List sorts and flags on.
 *
 * Mounted with a key of the saved record, so a save or another machine starts
 * it fresh rather than resetting state from an effect.
 */
export default function WarrantyPanel({ device, onSave }) {
  const headingId = useId();
  const record = device.warranty;
  const [rows, setRows] = useState(() => {
    const saved = (record?.entries ?? []).map((e) => ({ name: e.name, day: toInput(e.endsOn), main: e.main }));
    return saved.length ? saved : [blankRow()];
  });
  const [note, setNote] = useState(record?.note ?? '');
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState('');
  const [copied, setCopied] = useState(false);

  const vendor = vendorOf(device);
  const serial = serialOf(device);
  const url = checkUrlOf(device);

  const entries = rows.map((r) => ({ name: r.name, endsOn: parseDay(r.day), main: r.main }));
  const status = statusOf(entries);
  const main = mainOf(entries);
  const days = daysLeft(entries);
  const half = rows.some((r) => (r.name.trim() || r.day) && parseDay(r.day) === null);

  const setRow = (index, patch) => setRows((list) => list.map((r, i) => {
    if (i === index) return { ...r, ...patch };
    // Only one main warranty.
    return patch.main ? { ...r, main: false } : r;
  }));

  const copySerial = async () => {
    try {
      await navigator.clipboard.writeText(serial);
      setCopied(true);
      setTimeout(() => setCopied(false), 1500);
    } catch {
      // Clipboard refused; the serial is on screen to copy by hand.
    }
  };

  const save = async () => {
    setSaving(true);
    setError('');
    try {
      await onSave(device, { entries: cleanEntries(entries), note });
    } catch (failure) {
      setError(failure.message || 'Could not save the warranty');
      setSaving(false);
    }
  };

  return (
    <Card className="mh-section wp" aria-labelledby={headingId} role="region">
      <div className="mh-section-head">
        <h2 id={headingId} className="mh-section-title">Warranty</h2>
        {record?.checkedOn && (
          <span className="mh-section-note">
            Recorded {dayText(record.checkedOn)}{record.checkedBy ? ` by ${record.checkedBy}` : ''}
          </span>
        )}
      </div>

      <div className="wp-summary">
        <span className={`wc-pill wc-${TONE[status]}`}>{status}</span>
        {main && (
          <span>
            <strong>{main.name || 'Warranty'}</strong> ends {dayText(main.endsOn)}
            {' '}({days < 0 ? `${-days} days ago` : `${days} days left`})
          </span>
        )}
      </div>

      <div className="wp-check">
        {url ? (
          <a className="ui-btn ui-btn-md ui-btn-primary wp-check-btn" href={url} target="_blank" rel="noopener noreferrer">
            Check at {vendorLabel(vendor)} ↗
          </a>
        ) : (
          <p className="wp-hint">
            {!serial
              ? 'The scan found no usable serial number, so the maker\'s page cannot be opened for it.'
              : 'Automatic check pages are set up for Dell, HP and Lenovo. For this maker, look the serial up on their site.'}
          </p>
        )}
        {serial && (
          <button type="button" className="wp-serial" onClick={copySerial} title="Copy the serial number">
            <span className="wp-serial-text">{serial}</span>
            {copied ? <Check size={14} /> : <Copy size={14} />}
          </button>
        )}
      </div>
      <p className="wp-hint">
        Type in what the maker&apos;s page says. Pick the main warranty; the device list sorts and flags on that one.
      </p>

      <table className="wp-rows">
        <thead>
          <tr><th>Main</th><th>Warranty (as the maker names it)</th><th>Ends</th><th aria-label="Remove" /></tr>
        </thead>
        <tbody>
          {rows.map((row, index) => (
            // Rows have no id of their own until saved; position is the key.
            <tr key={index}>
              <td>
                <input
                  type="radio"
                  name={`${headingId}-main`}
                  checked={row.main}
                  aria-label="Main warranty"
                  onChange={() => setRow(index, { main: true })}
                />
              </td>
              <td>
                <input
                  type="text"
                  value={row.name}
                  placeholder="e.g. ProSupport, Base warranty"
                  aria-label="Warranty name"
                  onChange={(e) => setRow(index, { name: e.target.value })}
                />
              </td>
              <td>
                <input
                  type="date"
                  value={row.day}
                  aria-label="Warranty end date"
                  onChange={(e) => setRow(index, { day: e.target.value })}
                />
              </td>
              <td>
                <button
                  type="button"
                  className="wp-remove"
                  aria-label="Remove this warranty"
                  onClick={() => setRows((list) => (list.length > 1 ? list.filter((_, i) => i !== index) : [blankRow()]))}
                >
                  <Trash2 size={14} />
                </button>
              </td>
            </tr>
          ))}
        </tbody>
      </table>

      <button type="button" className="wp-add" onClick={() => setRows((list) => [...list, blankRow()])}>
        + Add another warranty
      </button>

      <label className="wp-note">
        Note
        <textarea value={note} rows={2} onChange={(e) => setNote(e.target.value)} placeholder="Optional" />
      </label>

      {half && <p className="wp-error">Every warranty needs an end date before it can be saved.</p>}
      {error && <p className="wp-error">{error}</p>}

      <div className="wp-actions">
        <Button loading={saving} disabled={half || device.id == null} onClick={save}>Save warranty</Button>
      </div>
    </Card>
  );
}
