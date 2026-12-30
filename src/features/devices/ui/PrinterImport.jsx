import { useState } from 'react';
import Button from '../../../components/ui/Button';
import { Card } from '../../../components/ui/Surfaces';
import { plural } from '../../../utils/plural';
import {
  COLOUR, MONO, planPrinterImport, sharedSerials, sharesSerial,
} from '../printers/printerSheet';

const FIELDS = [
  { key: 'name', label: 'Name' },
  { key: 'serial', label: 'Serial no.' },
  { key: 'location', label: 'Location' },
  { key: 'department', label: 'Department' },
];

/**
 * The printers read off a spreadsheet, before any is saved. Each row can be
 * corrected or left out, and says what the reading assumed beside the sheet's
 * own words. Printers already listed are counted, never changed.
 */
export default function PrinterImport({ fileName, incoming, saved, onSave, onClose }) {
  const [edits, setEdits] = useState({});
  const [left, setLeft] = useState(() => new Set());
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');

  const { toAdd, listed } = planPrinterImport(incoming, saved);
  const rows = toAdd.map((printer) => {
    const index = incoming.indexOf(printer);
    return { index, printer: { ...printer, ...edits[index] } };
  });
  const chosen = rows.filter(({ index }) => !left.has(index));
  const shared = sharedSerials([...saved, ...rows.map(({ printer }) => printer)]);
  const unnamed = chosen.some(({ printer }) => !printer.name.trim());

  const edit = (index, key, value) => setEdits((now) => ({ ...now, [index]: { ...now[index], [key]: value } }));
  const toggle = (index) => setLeft((now) => {
    const next = new Set(now);
    if (!next.delete(index)) next.add(index);
    return next;
  });

  const save = async () => {
    setBusy(true);
    setError('');
    try {
      const failures = await onSave(chosen.map(({ printer }) => printer));
      if (!failures.length) { onClose(); return; }
      setError(`Could not add ${failures.map((f) => f.printer.name).join(', ')}: ${failures[0].error}`);
    } catch (failure) {
      setError(failure.message);
    }
    setBusy(false);
  };

  return (
    <Card className="rg-card dl-card">
      <div className="dl-filterbar">
        <strong className="dl-count">
          {plural(toAdd.length, 'new printer')} <span>in {fileName}{listed.length > 0 && ` · ${listed.length} already listed, left as they are`}</span>
        </strong>
        <span className="dl-spacer" />
        <Button variant="secondary" size="sm" onClick={onClose} disabled={busy}>{toAdd.length ? 'Cancel' : 'Back to printers'}</Button>
        {toAdd.length > 0 && (
          <Button size="sm" onClick={save} loading={busy} disabled={!chosen.length || unnamed}>Add {plural(chosen.length, 'printer')}</Button>
        )}
      </div>
      {error && <p className="pr-error" role="alert">{error}</p>}
      {toAdd.length > 0 && (
        <ul className="pr-review">
          {rows.map(({ index, printer }) => {
            const out = left.has(index);
            const notes = [
              ...printer.notes,
              ...(sharesSerial(printer, shared) ? ['Another printer has this same serial number. Check the label on both.'] : []),
            ];
            return (
              <li key={index} className={`pr-review-row${out ? ' pr-out' : ''}`}>
                <input type="checkbox" className="dt-tick" checked={!out} disabled={busy}
                  aria-label={`Add ${printer.name} ${printer.serial}`} onChange={() => toggle(index)} />
                <div className="pr-fields">
                  {FIELDS.map(({ key, label }) => (
                    <label key={key} className="es-field">
                      {label}
                      <input className="es-input" value={printer[key]} disabled={out || busy}
                        onChange={(event) => edit(index, key, event.target.value)} />
                    </label>
                  ))}
                  <label className="es-field">
                    Prints
                    <select className="es-input" value={printer.colour} disabled={out || busy}
                      onChange={(event) => edit(index, 'colour', event.target.value)}>
                      <option value="">Not recorded</option>
                      <option value={COLOUR}>Colour</option>
                      <option value={MONO}>B&amp;W only</option>
                    </select>
                  </label>
                  <p className="pr-sheet">On the sheet: {printer.sheetText}</p>
                  {notes.map((note) => <p className="pr-note" key={note}>{note}</p>)}
                </div>
              </li>
            );
          })}
        </ul>
      )}
    </Card>
  );
}
