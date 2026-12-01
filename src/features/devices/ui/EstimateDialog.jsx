import { useEffect, useId, useState } from 'react';
import Button from '../../../components/ui/Button';
import { estimatesOn, cleanCount } from '../map/estimates';
import { plural } from '../../../utils/plural';

const BLANK = { id: null, label: '', laptops: '', desktops: '', note: '' };

/**
 * "+ Estimate" for one layer of Places: machines known about but not listed,
 * as laptops and PCs, with an optional label ("Company Z"). A layer can carry
 * several, one per label; each adds to this layer's count and every count
 * above it, and none ever becomes a machine or a row. Saving 0 and 0 removes
 * one. `listed` is how many real machines the layer holds, for context.
 */
export default function EstimateDialog({
  layer, title, listed, estimates, onSave, onClose,
}) {
  const id = useId();
  const here = estimatesOn(estimates, layer);
  const [form, setForm] = useState(BLANK);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');

  useEffect(() => {
    const onKey = (event) => {
      if (event.key === 'Escape' && !busy) onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [busy, onClose]);

  const total = cleanCount(form.laptops) + cleanCount(form.desktops);
  const set = (key) => (event) => setForm((f) => ({ ...f, [key]: event.target.value }));

  const run = async (estimate) => {
    setBusy(true);
    setError('');
    try {
      await onSave({ ...layer, ...estimate });
      setForm(BLANK);
    } catch (failure) {
      setError(failure.message);
    } finally {
      setBusy(false);
    }
  };

  const submit = (event) => {
    event.preventDefault();
    if (!busy && (total > 0 || form.id != null)) run(form);
  };

  return (
    <div className="ui-confirm" role="dialog" aria-modal="true" aria-labelledby={`${id}-title`}>
      <button type="button" className="ui-confirm-back" aria-label="Close" onClick={() => !busy && onClose()} />
      <div className="ui-confirm-box es-box">
        <h2 className="ui-confirm-title" id={`${id}-title`}>+ Estimate · {title}</h2>
        <p className="es-intro">
          {plural(listed, 'machine')} listed here. An estimate adds machines you know about but have not listed:
          it raises this count and every count above it, and never becomes a machine or a row.
        </p>

        {here.length > 0 && (
          <ul className="es-list" aria-label="Estimates here">
            {here.map((e) => (
              <li key={e.id ?? e.label} className="es-item">
                <span className="es-item-name">{e.label || 'No label'}</span>
                <span className="es-item-count">
                  {plural(e.laptops, 'laptop')} · {plural(e.desktops, 'PC')}
                  {e.note && <small>{e.note}</small>}
                </span>
                <Button variant="secondary" size="sm" disabled={busy}
                  onClick={() => setForm({ id: e.id, label: e.label, laptops: String(e.laptops), desktops: String(e.desktops), note: e.note })}>
                  Change
                </Button>
                <Button variant="secondary" size="sm" disabled={busy}
                  onClick={() => run({ ...e, laptops: 0, desktops: 0 })}>
                  Remove
                </Button>
              </li>
            ))}
          </ul>
        )}

        <form className="es-form" onSubmit={submit}>
          <h3 className="es-form-title">{form.id != null ? `Change "${form.label || 'No label'}"` : 'Add an estimate'}</h3>
          <label className="es-field" htmlFor={`${id}-label`}>
            Label <span>optional, for example Company Z</span>
            <input id={`${id}-label`} className="es-input" value={form.label} onChange={set('label')} autoComplete="off" />
          </label>
          <div className="es-pair">
            <label className="es-field" htmlFor={`${id}-lap`}>
              Laptops
              <input id={`${id}-lap`} className="es-input" type="number" min="0" step="1" inputMode="numeric"
                value={form.laptops} onChange={set('laptops')} />
            </label>
            <label className="es-field" htmlFor={`${id}-pc`}>
              PCs
              <input id={`${id}-pc`} className="es-input" type="number" min="0" step="1" inputMode="numeric"
                value={form.desktops} onChange={set('desktops')} />
            </label>
          </div>
          <label className="es-field" htmlFor={`${id}-note`}>
            Note <span>optional, for example where the number came from</span>
            <input id={`${id}-note`} className="es-input" value={form.note} onChange={set('note')} autoComplete="off" />
          </label>
          <p className="es-what" role="status">
            {error || (total > 0
              ? `Adds ${total} to ${title}${form.label.trim() ? `, shown as "${form.label.trim()}"` : ', with no label shown'}.`
              : '')}
          </p>
          <div className="ui-confirm-actions">
            <Button variant="secondary" type="button" onClick={onClose} disabled={busy}>Done</Button>
            {form.id != null && (
              <Button variant="secondary" type="button" onClick={() => setForm(BLANK)} disabled={busy}>New one instead</Button>
            )}
            <Button type="submit" loading={busy} disabled={total === 0 && form.id == null}>
              {form.id != null ? 'Save change' : 'Add estimate'}
            </Button>
          </div>
        </form>
      </div>
    </div>
  );
}
