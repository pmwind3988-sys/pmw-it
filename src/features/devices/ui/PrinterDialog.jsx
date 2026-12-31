import { useId, useState } from 'react';
import Button from '../../../components/ui/Button';
import Dialog from '../../../components/ui/Dialog';
import { Printer } from '../../../components/ui/Icons';
import {
  chosenRegion, COLOUR, guessRegion, MONO, PRINTER_REGIONS, sharedSerials, sharesSerial,
} from '../printers/printerSheet';

const FIELDS = [
  { key: 'name', label: 'Name', hint: 'for example Ricoh MPC3504' },
  { key: 'serial', label: 'Serial no.' },
  { key: 'location', label: 'Location', list: 'locations' },
  { key: 'department', label: 'Department', list: 'departments' },
];

/** Add one printer, or correct one. `printer` is null when adding. */
export default function PrinterDialog({ printer, printers, choices, onSave, onClose }) {
  const id = useId();
  const [form, setForm] = useState({
    id: printer?.id ?? null, name: '', serial: '', colour: '', region: '', location: '', department: '', ...printer, ...(printer && { region: chosenRegion(printer) }),
  });
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');
  const others = printers.filter((p) => p.id !== form.id);
  const clash = sharesSerial(form, sharedSerials([...others, form]));

  const submit = async (event) => {
    event.preventDefault();
    if (busy || !form.name.trim()) return;
    setBusy(true);
    setError('');
    try {
      const [failure] = await onSave([form]);
      if (failure) throw new Error(failure.error);
      onClose();
    } catch (failure) {
      setError(failure.message);
      setBusy(false);
    }
  };

  return (
    <Dialog title={printer ? 'Edit printer' : 'Add printer'} icon={Printer} onClose={onClose} locked={busy}>
      <form className="es-form" onSubmit={submit}>
        {FIELDS.map(({ key, label, hint, list }) => (
          <label className="es-field" key={key} htmlFor={`${id}-${key}`}>
            {label} {hint && <span>{hint}</span>}
            <input id={`${id}-${key}`} className="es-input" value={form[key]} autoComplete="off"
              autoFocus={key === 'name'} required={key === 'name'} list={list && `${id}-${list}`}
              onChange={(event) => setForm((f) => ({ ...f, [key]: event.target.value }))} />
          </label>
        ))}
        <label className="es-field" htmlFor={`${id}-region`}>
          Region
          <select id={`${id}-region`} className="es-input" value={form.region}
            onChange={(event) => setForm((f) => ({ ...f, region: event.target.value }))}>
            <option value="">From the location ({guessRegion(form)})</option>
            {PRINTER_REGIONS.map((region) => <option key={region} value={region}>{region}</option>)}
          </select>
        </label>
        <label className="es-field" htmlFor={`${id}-colour`}>
          Prints
          <select id={`${id}-colour`} className="es-input" value={form.colour}
            onChange={(event) => setForm((f) => ({ ...f, colour: event.target.value }))}>
            <option value="">Not recorded</option>
            <option value={COLOUR}>Colour</option>
            <option value={MONO}>B&amp;W only</option>
          </select>
        </label>
        {Object.entries(choices).map(([name, values]) => (
          <datalist key={name} id={`${id}-${name}`}>{values.map((value) => <option key={value} value={value} />)}</datalist>
        ))}
        <p className="es-what" role="status">
          {error || (clash ? 'Another printer already has this serial number. Check the label on both.' : '')}
        </p>
        <div className="ui-confirm-actions">
          <Button variant="secondary" type="button" onClick={onClose} disabled={busy}>Cancel</Button>
          <Button type="submit" loading={busy} disabled={!form.name.trim()}>{printer ? 'Save' : 'Add printer'}</Button>
        </div>
      </form>
    </Dialog>
  );
}
