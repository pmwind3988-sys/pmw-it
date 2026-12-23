import { useId, useState } from 'react';
import Button from '../../../components/ui/Button';
import { Pencil } from '../../../components/ui/Icons';
import { emailOf } from '../employee/detectedEmail';
import { EMPLOYEE_STATUS } from '../employee/employeeDirectory';

const textOf = (value) => String(value ?? '').trim();

/** What the page says instead of a number. */
const NO_NUMBER = {
  [EMPLOYEE_STATUS.blank]: 'No number in HR',
  [EMPLOYEE_STATUS.missing]: 'Not in HR’s directory',
  [EMPLOYEE_STATUS.several]: 'HR has more than one number for this email. HR has to fix it.',
  [EMPLOYEE_STATUS.noEmail]: 'Add an email to look it up',
};

/** The warning before HR's own record changes: who, from what to what, and what it affects. */
function warningFor({ device, name, next }) {
  const who = <strong>{name} ({device.detectedEmail})</strong>;
  const effect = 'HR’s forms use this number to match submissions to people, so a wrong one can show someone '
    + 'another person’s forms.';
  if (device.employeeStatus === EMPLOYEE_STATUS.missing) {
    return {
      title: 'Add this person to HR’s directory?',
      body: (
        <>
          {who}<br />Employee no. <strong>{next}</strong><br /><br />
          This adds a new person to HR’s own list, waiting for HR’s review. HR still has to check them and set
          their approver. {effect}
        </>
      ),
      confirmLabel: 'Add to HR’s directory',
    };
  }
  if (!next) {
    return {
      title: 'Remove this number from HR’s directory?',
      body: (
        <>
          {who}<br />Employee no. <strong>{device.employeeNo}</strong> will be blank<br /><br />
          This changes HR’s own record, not just the device list. The person stays in the directory, but HR’s forms
          can no longer match them by number.
        </>
      ),
      confirmLabel: 'Remove from HR’s directory',
    };
  }
  return {
    title: 'Change this in HR’s directory?',
    body: (
      <>
        {who}<br />Employee no. <strong>{device.employeeNo || 'blank'} → {next}</strong><br /><br />
        This changes HR’s own record, not just the device list. {effect}
      </>
    ),
    confirmLabel: 'Change in HR’s directory',
  };
}

/**
 * The email a machine is known by, and the employee no. HR has for it. The
 * email is the device list's own; the number is HR's, so saving one goes
 * through `ask` first. HR's name is printed beside the number: when it is not
 * the owner's, the email is the wrong person's.
 *
 * Mounted with a key of the machine and its email. Not of the number: a save HR
 * refuses re-reads the directory, and the reason and the typing must survive it.
 */
export default function EmployeeFill({
  device, directoryError, onSaveEmail, onSaveNumber, ask, busy,
}) {
  const id = useId();
  const [opened, setOpened] = useState(null);
  const [value, setValue] = useState('');
  const [name, setName] = useState('');
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState('');

  const email = device.detectedEmail;
  const status = device.employeeStatus;
  const isNew = status === EMPLOYEE_STATUS.missing;
  const canEdit = isNew || (device.hrRows === 1
    && (status === EMPLOYEE_STATUS.found || status === EMPLOYEE_STATUS.blank));
  const officeEmail = emailOf(device.officeLicensedTo);
  const working = busy || saving;

  const open = (key) => {
    setError('');
    setValue(textOf(key === 'email' ? email : device.employeeNo));
    setName(textOf(device.owner));
    setOpened(key);
  };
  const close = () => { setOpened(null); setError(''); };

  const saveEmail = async (next) => {
    if (next && !emailOf(next)) { setError('That is not an email address.'); return; }
    if (await onSaveEmail(next)) close();
  };

  const saveNumber = async (next) => {
    const person = isNew ? textOf(name) : (device.hrName || device.owner || 'This person');
    if (isNew && !person) { setError('Type the person’s name, so HR knows who this is.'); return; }
    if (!await ask({ ...warningFor({ device, name: person, next }), cancelLabel: 'Cancel' })) return;
    setSaving(true);
    setError('');
    try {
      await onSaveNumber({ email, name: person, employeeNo: next, expected: device.employeeNo ?? '' });
      close();
    } catch (failure) {
      setError(failure.message);
    } finally {
      setSaving(false);
    }
  };

  const submit = (event) => {
    event.preventDefault();
    if (opened === 'email') saveEmail(textOf(value));
    else saveNumber(textOf(value));
  };
  const unchanged = textOf(value) === textOf(opened === 'email' ? email : device.employeeNo);

  return (
    <>
      <div className="mh-def">
        <span className="mh-def-k">Email</span>
        {email ? (
          <>
            <span className="mh-def-v">{email}</span>
            <button type="button" className="mh-pencil" aria-label="Edit the email" title="Edit the email"
              disabled={working} onClick={() => open('email')}>
              <Pencil size={14} />
            </button>
            <button type="button" className="mh-add" disabled={working} aria-label="Remove the email"
              onClick={() => saveEmail('')}>Remove</button>
          </>
        ) : (
          <>
            <button type="button" className="mh-add" disabled={working} onClick={() => open('email')}>Add email</button>
            {officeEmail && (
              <button type="button" className="mh-add" disabled={working} onClick={() => saveEmail(officeEmail)}>
                Use Office’s email ({officeEmail})
              </button>
            )}
          </>
        )}
      </div>

      <div className="mh-def">
        <span className="mh-def-k">Employee no.</span>
        {device.employeeNo && (
          <span className="mh-def-v">
            <strong className="mh-mono">{device.employeeNo}</strong>
            {device.hrName && <span className="mh-muted"> · {device.hrName} in HR</span>}
          </span>
        )}
        {!device.employeeNo && (
          <span className="mh-def-v mh-muted">
            {status === EMPLOYEE_STATUS.unread ? (directoryError || 'Looking in HR’s directory…') : NO_NUMBER[status]}
          </span>
        )}
        {device.hrInactive && <span className="mh-muted">(inactive in HR)</span>}
        {canEdit && (device.employeeNo ? (
          <>
            <button type="button" className="mh-pencil" aria-label="Edit the employee no. in HR’s directory"
              title="Edit the employee no. in HR’s directory" disabled={working} onClick={() => open('number')}>
              <Pencil size={14} />
            </button>
            <button type="button" className="mh-add" disabled={working} aria-label="Remove the employee no. from HR’s directory"
              onClick={() => saveNumber('')}>Remove</button>
          </>
        ) : (
          <button type="button" className="mh-add" disabled={working} onClick={() => open('number')}>Add number</button>
        ))}
      </div>

      {opened && (
        <form className="mh-form" onSubmit={submit} noValidate>
          {opened === 'number' && isNew && (
            <label className="ad-field">
              <span>Full name, for HR</span>
              <input value={name} onChange={(event) => setName(event.target.value)} />
            </label>
          )}
          <label className="ad-field" htmlFor={`${id}-value`}>
            <span>{opened === 'email' ? 'Email' : 'Employee no. (saved in HR’s directory)'}</span>
            <input id={`${id}-value`} type={opened === 'email' ? 'email' : 'text'} value={value}
              autoComplete="off" spellCheck={false} onChange={(event) => setValue(event.target.value)} />
          </label>
          <span className="mh-form-actions">
            <Button type="submit" size="sm" loading={working} disabled={!textOf(value) || unchanged}>Save</Button>
            <Button type="button" variant="secondary" size="sm" disabled={working} onClick={close}>Cancel</Button>
          </span>
        </form>
      )}
      {error && <p className="mh-say mh-say-bad" role="alert">{error}</p>}
    </>
  );
}
