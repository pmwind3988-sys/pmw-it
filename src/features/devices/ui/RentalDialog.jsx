import { useEffect, useId, useState } from 'react';
import Button from '../../../components/ui/Button';
import {
  RENTAL_FIELDS, dayFromInput, inputFromDay, rentalProblem, sharedValue,
} from '../rental.js';

/**
 * Order number, contract start / end and Period for the ticked machines, set
 * in one go. A field every ticked machine already shares opens filled in; one
 * they disagree on opens blank and is left alone unless it is typed into, so
 * setting the order number on ten machines never wipes their ten Periods.
 */
export default function RentalDialog({
  devices, orders, companies = [], busy, error, onSave, onClose,
}) {
  const id = useId();
  const [values, setValues] = useState(() => Object.fromEntries(RENTAL_FIELDS.map((field) => {
    const shared = sharedValue(devices, field.key);
    let text = '';
    if (shared !== undefined) text = field.kind === 'date' ? inputFromDay(shared) : String(shared ?? '');
    return [field.key, text];
  })));
  const [touched, setTouched] = useState(() => new Set());
  const mixed = (key) => sharedValue(devices, key) === undefined;

  useEffect(() => {
    const onKey = (event) => {
      if (event.key === 'Escape' && !busy) onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [busy, onClose]);

  const changes = { rental: true };
  for (const field of RENTAL_FIELDS) {
    if (!touched.has(field.key)) continue;
    const text = values[field.key];
    changes[field.key] = field.kind === 'date' ? dayFromInput(text) : text.trim();
  }
  const problem = devices.map((device) => rentalProblem(changes, device)).find(Boolean) ?? null;

  const set = (key, text) => {
    setValues((current) => ({ ...current, [key]: text }));
    setTouched((current) => new Set(current).add(key));
  };

  const submit = (event) => {
    event.preventDefault();
    if (!problem && !busy) onSave(changes);
  };

  return (
    <div className="ui-confirm" role="dialog" aria-modal="true" aria-labelledby={`${id}-title`}>
      <button type="button" className="ui-confirm-back" aria-label="Cancel" onClick={() => !busy && onClose()} />
      <form className="ui-confirm-box rn-box" onSubmit={submit}>
        <h2 className="ui-confirm-title" id={`${id}-title`}>
          Rental details · {devices.length} machine{devices.length === 1 ? '' : 's'}
        </h2>
        <p className="ui-confirm-body">
          Machines on the same order share its number. Saving also marks them as rental.
          {devices.length > 1 && ' A field left as "Different on each" keeps every machine\'s own value.'}
        </p>
        <datalist id={`${id}-orders`}>
          {orders.map((order) => <option key={order} value={order} />)}
        </datalist>
        <datalist id={`${id}-companies`}>
          {companies.map((company) => <option key={company} value={company} />)}
        </datalist>
        {RENTAL_FIELDS.map((field) => (
          <label key={field.key} className="rn-field" htmlFor={`${id}-${field.key}`}>
            {field.label}
            <input
              id={`${id}-${field.key}`}
              className="rn-input"
              type={field.kind === 'date' ? 'date' : 'text'}
              value={values[field.key]}
              list={{ rentalOrder: `${id}-orders`, rentalCompany: `${id}-companies` }[field.key]}
              placeholder={mixed(field.key) && !touched.has(field.key) ? 'Different on each' : undefined}
              autoComplete="off"
              spellCheck={false}
              onChange={(event) => set(field.key, event.target.value)}
            />
          </label>
        ))}
        <p className="rn-why" role="status">{error || problem || ''}</p>
        <div className="ui-confirm-actions">
          <Button variant="secondary" type="button" onClick={onClose} disabled={busy}>Cancel</Button>
          <Button type="submit" loading={busy} disabled={Boolean(problem)}>Save</Button>
        </div>
      </form>
    </div>
  );
}
