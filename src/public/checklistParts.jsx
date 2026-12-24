import { useEffect, useState } from 'react';
import Logo from '../components/Logo';
import Button from '../components/ui/Button';
import { Card, ErrorBanner } from '../components/ui/Surfaces';
import { AlertTriangle, Check, Printer, Lock } from '../components/ui/Icons';
import Field from '../components/form/Field';
import { RadioCards } from '../components/form/Choices';
import { MODE_ICONS } from '../components/checklist/modeIcons';
import ChecklistFields from '../components/checklist/ChecklistFields';
import ChecklistSignature from '../components/checklist/ChecklistSignature';
import ChecklistRecord from '../components/checklist/ChecklistRecord';
import ChecklistAcknowledgement from '../components/checklist/ChecklistAcknowledgement';
import { FORM_MODES, newItemRow, needsAcknowledgement } from '../features/forms/checklistForm';
import { validateChecklist, hasErrors } from '../features/forms/validate';
import { LOCKABLE_FIELDS } from '../features/forms/links/linkRules';
import { switchFormMode } from '../features/forms/links/linkChanges';
import { withEntity } from '../features/forms/formOptions';

/**
 * What the two public checklist pages share: the frame, the form, and the
 * signed copy. `PublicChecklist` opens one person's link; `OpenChecklist` is
 * the form anybody can fill in.
 */

export function Frame({ foot, children }) {
  return (
    <div className="pc-page">
      <header className="pc-bar">
        <Logo size={32} />
        <div className="pc-bar-text">
          <span className="pc-bar-org">PMW Group · IT</span>
          <span className="pc-bar-title">Asset checklist</span>
        </div>
      </header>
      <main className="pc-main">{children}</main>
      <footer className="pc-foot">{foot}</footer>
    </div>
  );
}

export function Message({ icon: Icon = AlertTriangle, title, children, action }) {
  return (
    <Card className="ff-done pc-message">
      <Icon size={28} />
      <h1>{title}</h1>
      <p>{children}</p>
      {action}
    </Card>
  );
}

export function SignedCopy({ copy, justSigned, onAnother }) {
  // The email's "Print / Save as PDF" button opens the copy at `?print=1`:
  // open the print dialog once, then drop the flag so a reload does not.
  useEffect(() => {
    const url = new URL(window.location.href);
    if (justSigned || url.searchParams.get('print') !== '1') return undefined;
    // A moment for the signature image to paint before the page is printed.
    // The flag is dropped inside the timer, not before it: StrictMode runs
    // this twice, and the first cleanup would otherwise cancel the print.
    const timer = window.setTimeout(() => {
      url.searchParams.delete('print');
      window.history.replaceState(null, '', url);
      window.print();
    }, 400);
    return () => window.clearTimeout(timer);
  }, [justSigned]);

  return (
    <>
      <div className="pc-signed-bar">
        <p className="pc-signed-note">
          {justSigned ? <Check size={16} /> : <Lock size={16} />}
          <span>
            {justSigned ? 'Thank you — signed and sent to IT. ' : 'This checklist has been signed and is locked. '}
            Keep a copy: <strong>Print</strong>, then choose <strong>Save as PDF</strong>.
          </span>
        </p>
        <Button icon={Printer} onClick={() => window.print()}>Print / Save as PDF</Button>
        {onAnother && <Button variant="secondary" onClick={onAnother}>Fill in another</Button>}
      </div>
      <ChecklistRecord
        formMode={copy.formMode}
        values={copy.values}
        signature={copy.signature}
        signedOn={copy.signedOn}
        options={copy.options}
        edited={copy.edited}
      />
    </>
  );
}

/**
 * The form itself. `send` takes what is posted and answers `{ status, body }`.
 * With `chooseMode` the form type is a question on the page (the open form);
 * without it the link has already settled it.
 */
export function ChecklistForm({
  data, intro, chooseMode = false, send, onSigned, onGone, onAlreadySigned,
}) {
  const [values, setValues] = useState(() => ({
    ...data.values,
    items: data.values.items?.length ? data.values.items : [newItemRow()],
    // A reopened link brings the signature given before; it can be kept.
    signature: data.existingSignature ?? null,
  }));
  const keeping = Boolean(data.existingSignature) && values.signature === data.existingSignature;
  const [errors, setErrors] = useState({});
  const [sending, setSending] = useState(false);
  const [failure, setFailure] = useState('');

  const locked = LOCKABLE_FIELDS.filter((field) => !data.editable.includes(field));
  const { formMode } = values;
  const mode = FORM_MODES.find((entry) => entry.value === formMode);

  const update = (field) => (value) => {
    if (locked.includes(field)) return;
    const next = field === 'entity'
      ? withEntity(values, value, data.options)
      : { ...values, [field]: value };
    setValues(next);
    if (hasErrors(errors)) setErrors(validateChecklist(next));
  };

  const changeMode = (toMode) => {
    const { values: carried } = switchFormMode(values, [], toMode);
    setValues({
      ...carried,
      items: carried.items?.length ? carried.items : [newItemRow()],
      // The terms differ between form types: agreeing to one is not agreeing to the next.
      acknowledged: false,
    });
    setErrors({});
  };

  const submit = async () => {
    const found = validateChecklist(values);
    setErrors(found);
    if (hasErrors(found)) return;

    setSending(true);
    setFailure('');
    try {
      const { status, body } = await send(
        // A kept signature is not sent back: the server already has it.
        keeping ? { values: { ...values, signature: null }, keepSignature: true } : { values },
      );
      if (status === 200 && body.state === 'signed') {
        onSigned(body);
      } else if (status === 422 && body.errors) {
        setErrors(body.errors);
      } else if (status === 404) {
        onGone();
      } else if (status === 409 && body.state === 'signed') {
        onAlreadySigned();
      } else {
        setFailure(body.error || 'Your form could not be sent just now. Your answers are still here — please try again.');
      }
    } catch {
      // Never cleared: retyping a checklist because the signal dropped is the
      // worst thing a form can do to somebody.
      setFailure('You seem to be offline. Your answers are still here — try again once you have a connection.');
    } finally {
      setSending(false);
    }
  };

  return (
    <>
      <div className="pc-intro">
        <h1>IT Asset Tracking Form</h1>
        <p>{intro}</p>
      </div>

      {failure && <ErrorBanner message={failure} onRetry={submit} />}

      <Card className="ff-panel">
        {chooseMode ? (
          <Field label="Form Type" required error={errors.formMode} help="Pick the one this checklist is for.">
            <RadioCards
              name="formMode"
              value={formMode}
              onChange={changeMode}
              options={FORM_MODES}
              icons={MODE_ICONS}
              error={errors.formMode}
            />
          </Field>
        ) : (
          <div className="pc-mode">
            <span className="pc-mode-label">{mode?.label ?? formMode}</span>
            {mode?.description && <span className="pc-mode-desc">{mode.description}</span>}
          </div>
        )}

        {formMode && (<>
        <ChecklistFields
          values={values}
          errors={errors}
          update={update}
          locked={locked}
          options={data.options}
        />

        {needsAcknowledgement(formMode) && (
          <ChecklistAcknowledgement
            formMode={formMode}
            value={values.acknowledged}
            onChange={update('acknowledged')}
            error={errors.acknowledged}
          />
        )}

        <ChecklistSignature
          value={values.signature}
          onChange={update('signature')}
          error={errors.signature}
          help={keeping
            ? 'This is the signature you gave before. Keep it, or sign again.'
            : undefined}
        />

        {hasErrors(errors) && (
          <p className="ff-summary" role="alert">
            <AlertTriangle size={14} />
            Some answers are still needed — they are marked above.
          </p>
        )}

        <div className="ff-wizard-foot">
          <p className="pc-commit">
            Once you submit, this checklist is locked and cannot be changed.
          </p>
          <Button icon={Check} onClick={submit} disabled={sending}>
            {sending ? 'Sending…' : 'Sign and submit'}
          </Button>
        </div>
        </>)}
      </Card>
    </>
  );
}
