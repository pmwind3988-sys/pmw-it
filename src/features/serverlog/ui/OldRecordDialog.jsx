import { useRef, useState } from 'react';
import Button from '../../../components/ui/Button';
import Field from '../../../components/form/Field';
import { TextInput, TextArea } from '../../../components/form/Inputs';
import { Check, Pencil, Plus } from '../../../components/ui/Icons';
import { checkOldRecord, toForm, toTimeInput, shownTime, MAX_NAME, MAX_PURPOSE } from '../logRules';
import { newLinkCode } from '../../forms/links/linkCode';
import Dialog from '../../../components/ui/Dialog';

/**
 * Old records typed in one after another. It stays open after each one and
 * keeps the date, because a page of an old logbook is mostly one day.
 *
 * Given a `record` it corrects that one instead, and closes when it is saved.
 */
export default function OldRecordDialog({ record: editing, onSave, onClose }) {
  const [values, setValues] = useState(() => (editing
    ? { ...toForm(editing), ref: editing.ref }
    : { timeIn: '', name: '', purpose: '', ref: newLinkCode() }));
  const [errors, setErrors] = useState({});
  const [busy, setBusy] = useState(false);
  const [failure, setFailure] = useState('');
  const [added, setAdded] = useState([]);
  const firstRef = useRef(null);
  const [latest] = useState(() => toTimeInput(Date.now()));

  const update = (field) => (value) => {
    const next = { ...values, [field]: value };
    setValues(next);
    if (Object.keys(errors).length) setErrors(checkOldRecord(next).errors);
  };

  const submit = async (event) => {
    event.preventDefault();
    if (busy) return;
    const found = checkOldRecord(values).errors;
    setErrors(found);
    if (Object.keys(found).length) return;
    setBusy(true);
    setFailure('');
    try {
      const record = await onSave(values);
      if (editing) {
        onClose();
        return;
      }
      setAdded((list) => [record, ...list]);
      setValues({ timeIn: values.timeIn, name: '', purpose: '', ref: newLinkCode() });
      firstRef.current?.querySelector('input')?.focus();
    } catch (error) {
      if (error.fields) setErrors(error.fields);
      else setFailure(error.message);
    } finally {
      setBusy(false);
    }
  };

  return (
    <Dialog title={editing ? 'Edit record' : 'Add old record'} icon={editing ? Pencil : Plus} onClose={onClose} locked={busy}>
      <form onSubmit={submit} noValidate ref={firstRef}>
        <Field label="Date and time in" htmlFor="old-time" required error={errors.timeIn}>
          <TextInput id="old-time" type="datetime-local" max={latest} value={values.timeIn}
            onChange={update('timeIn')} error={errors.timeIn} autoFocus />
        </Field>
        <Field label="Name" htmlFor="old-name" required error={errors.name}>
          <TextInput id="old-name" value={values.name} onChange={update('name')} error={errors.name}
            maxLength={MAX_NAME} autoComplete="off" />
        </Field>
        <Field label="Purpose of visit" htmlFor="old-purpose" required error={errors.purpose}>
          <TextArea id="old-purpose" value={values.purpose} onChange={update('purpose')} error={errors.purpose}
            maxLength={MAX_PURPOSE} rows={2} />
        </Field>
        {failure && <p className="ff-error" role="alert">{failure}</p>}
        {added.length > 0 && (
          <p className="sl-added" role="status">
            {added.length} added. Last: {added[0].name}, {shownTime(added[0])}.
          </p>
        )}
        <div className="ui-confirm-actions">
          <Button variant="secondary" type="button" onClick={onClose} disabled={busy}>
            {added.length ? 'Done' : 'Cancel'}
          </Button>
          <Button type="submit" icon={editing ? Check : Plus} loading={busy}>{editing ? 'Save changes' : 'Add record'}</Button>
        </div>
      </form>
    </Dialog>
  );
}
