import { useId, useState } from 'react';
import { Card } from '../../../components/ui/Surfaces';
import Button from '../../../components/ui/Button';
import { ClipboardList, Copy, Check, Trash2 } from '../../../components/ui/Icons';
import { parseDay } from '../../forms/requestForm';
import {
  WARRANTY_STATUS, checkUrlOf, cleanEntries, daysLeft, mainOf, serialOf, statusOf, vendorLabel, vendorOf,
} from '../warranty/warranty';
import { readPastedPage } from '../warranty/readPastedPage';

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
const blankRow = () => ({ name: '', start: '', day: '', main: false });
const rowOf = (e) => ({ name: e.name, start: toInput(e.startsOn), day: toInput(e.endsOn), main: e.main });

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
    const saved = (record?.entries ?? []).map(rowOf);
    return saved.length ? saved : [blankRow()];
  });
  const [note, setNote] = useState(record?.note ?? '');
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState('');
  const [copied, setCopied] = useState(false);

  const vendor = vendorOf(device);
  const serial = serialOf(device);
  const url = checkUrlOf(device);

  const entries = rows.map((r) => ({
    name: r.name, startsOn: parseDay(r.start), endsOn: parseDay(r.day), main: r.main,
  }));
  const status = statusOf(entries);
  const main = mainOf(entries);
  const days = daysLeft(entries);
  const half = rows.some((r) => (r.name.trim() || r.day || r.start) && parseDay(r.day) === null);
  // A start is optional, but one after its own end is a typo.
  const backwards = entries.some((e) => e.startsOn !== null && e.endsOn !== null && e.startsOn > e.endsOn);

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

  const [pasteOpen, setPasteOpen] = useState(false);
  const [pasted, setPasted] = useState('');
  const [pasteNote, setPasteNote] = useState(null);

  const applyPaste = (text) => {
    const found = readPastedPage(text);
    if (found.length === 0) {
      setPasteNote({ ok: false, text: 'No end dates found in that. On the maker\'s page press Ctrl+A then Ctrl+C to copy all of it, and try again.' });
      setPasteOpen(true);
      return;
    }
    setRows(found.map(rowOf));
    setPasteNote({
      ok: true,
      text: `Filled in ${found.length} warrant${found.length === 1 ? 'y' : 'ies'} from the page. Check them, then press Save.`,
    });
    setPasteOpen(false);
    setPasted('');
  };

  // Reads the clipboard straight away where the browser allows it; otherwise a box to paste into.
  const pasteFromPage = async () => {
    setPasteNote(null);
    try {
      const text = await navigator.clipboard.readText();
      if (text.trim()) { applyPaste(text); return; }
    } catch {
      // Clipboard reading refused or unsupported: fall through to the box.
    }
    setPasteOpen(true);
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
        <Button variant="subtle" icon={ClipboardList} onClick={pasteFromPage}>Paste from page</Button>
      </div>
      <p className="wp-hint">
        On the maker&apos;s page press Ctrl+A, then Ctrl+C, and come back to press Paste from page: the names and
        end dates are read for you, here in your browser. Or type them in. The device list sorts and flags on the
        main warranty.
      </p>

      {pasteOpen && (
        <div className="wp-paste">
          <label>
            Paste the maker&apos;s page here (Ctrl+V)
            <textarea
              rows={4}
              value={pasted}
              autoFocus
              onChange={(e) => setPasted(e.target.value)}
              onPaste={(e) => {
                const text = e.clipboardData.getData('text');
                if (text.trim()) { e.preventDefault(); applyPaste(text); }
              }}
            />
          </label>
          <div className="wp-paste-actions">
            <Button variant="ghost" onClick={() => { setPasteOpen(false); setPasted(''); }}>Cancel</Button>
            <Button disabled={!pasted.trim()} onClick={() => applyPaste(pasted)}>Read it</Button>
          </div>
        </div>
      )}
      {pasteNote && (
        <p className={pasteNote.ok ? 'wp-paste-ok' : 'wp-error'} role="status">{pasteNote.text}</p>
      )}

      <table className="wp-rows">
        <thead>
          <tr><th>Main</th><th>Warranty (as the maker names it)</th><th>Starts (optional)</th><th>Ends</th><th aria-label="Remove" /></tr>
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
                  value={row.start}
                  aria-label="Warranty start date (optional)"
                  onChange={(e) => setRow(index, { start: e.target.value })}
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
      {backwards && <p className="wp-error">A warranty starts after it ends. Check the dates.</p>}
      {error && <p className="wp-error">{error}</p>}

      <div className="wp-actions">
        <Button loading={saving} disabled={half || backwards || device.id == null} onClick={save}>Save warranty</Button>
      </div>
    </Card>
  );
}
