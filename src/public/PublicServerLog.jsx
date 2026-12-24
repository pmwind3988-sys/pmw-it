import { useEffect, useState } from 'react';
import Logo from '../components/Logo';
import Button from '../components/ui/Button';
import { Card, ErrorBanner } from '../components/ui/Surfaces';
import { AlertTriangle, Check } from '../components/ui/Icons';
import Field from '../components/form/Field';
import { TextInput, TextArea } from '../components/form/Inputs';
import { checkVisit, MAX_NAME, MAX_PURPOSE } from '../features/serverlog/logRules';
import { isLinkCode, newLinkCode } from '../features/forms/links/linkCode';
import { formatMYT } from '../utils/malaysiaTime';

/**
 * What somebody sees after scanning the QR on the server room door: a name, a
 * purpose, one button. The time in is the server's. Nothing already recorded
 * is ever shown here.
 */

const codeFromPath = () => {
  const match = /^\/log\/([^/?#]+)/.exec(window.location.pathname);
  return match && isLinkCode(match[1]) ? match[1] : null;
};

async function request(code, body) {
  const response = await fetch(`/api/log/${code}`, {
    method: body ? 'POST' : 'GET',
    headers: { Accept: 'application/json', ...(body ? { 'Content-Type': 'application/json' } : null) },
    body: body ? JSON.stringify(body) : undefined,
    cache: 'no-store',
    referrerPolicy: 'no-referrer',
  });
  // An answer that is not JSON is the host failing, not the form.
  return { status: response.status, body: await response.json().catch(() => ({})) };
}

// `ref` stays the same across retries, so a visit whose answer was lost on the
// way back is not recorded twice.
const blank = () => ({ name: '', purpose: '', ref: newLinkCode() });

function VisitForm({ code, onRecorded, onGone }) {
  const [values, setValues] = useState(blank);
  const [errors, setErrors] = useState({});
  const [sending, setSending] = useState(false);
  const [failure, setFailure] = useState('');

  const update = (field) => (value) => {
    const next = { ...values, [field]: value };
    setValues(next);
    if (Object.keys(errors).length) setErrors(checkVisit(next).errors);
  };

  const submit = async (event) => {
    event?.preventDefault();
    if (sending) return;
    const found = checkVisit(values).errors;
    setErrors(found);
    if (Object.keys(found).length) return;
    setSending(true);
    setFailure('');
    try {
      const { status, body } = await request(code, values);
      if (status === 200) onRecorded(body);
      else if (status === 404) onGone();
      else if (status === 422 && body.errors) setErrors(body.errors);
      else setFailure(body.error || 'Your entry could not be sent just now. It is still here — please try again.');
    } catch {
      setFailure('You seem to be offline. Your entry is still here — try again once you have a connection.');
    } finally {
      setSending(false);
    }
  };

  return (
    <>
      <div className="pc-intro">
        <h1>Server room access</h1>
        <p>Fill this in before you go in. The date and time are recorded for you.</p>
      </div>
      {failure && <ErrorBanner message={failure} onRetry={submit} busy={sending} />}
      <Card className="ff-panel">
        <form onSubmit={submit} noValidate>
          <Field label="Name" htmlFor="visit-name" required error={errors.name}>
            <TextInput id="visit-name" value={values.name} onChange={update('name')} error={errors.name}
              maxLength={MAX_NAME} autoComplete="name" />
          </Field>
          <Field label="Purpose of visit" htmlFor="visit-purpose" required error={errors.purpose}>
            <TextArea id="visit-purpose" value={values.purpose} onChange={update('purpose')} error={errors.purpose}
              maxLength={MAX_PURPOSE} rows={4} />
          </Field>
          <div className="ff-wizard-foot">
            <Button type="submit" icon={Check} loading={sending}>Submit</Button>
          </div>
        </form>
      </Card>
    </>
  );
}

const Message = ({ icon: Icon = AlertTriangle, title, children, action }) => (
  <Card className="ff-done pc-message">
    <Icon size={28} />
    <h1>{title}</h1>
    <p>{children}</p>
    {action}
  </Card>
);

export default function PublicServerLog() {
  const [code] = useState(codeFromPath);
  const [state, setState] = useState(code ? 'loading' : 'gone');
  const [recorded, setRecorded] = useState(null);
  const [attempt, setAttempt] = useState(0);

  useEffect(() => {
    if (!code) return undefined;
    let live = true;
    request(code).then(
      ({ status }) => { if (live) setState({ 200: 'open', 404: 'gone' }[status] ?? 'error'); },
      () => { if (live) setState('error'); },
    );
    return () => { live = false; };
  }, [code, attempt]);

  let body;
  if (recorded) {
    body = (
      <Message
        icon={Check}
        title="Your visit is recorded"
        action={<Button variant="secondary" onClick={() => setRecorded(null)}>Add another person</Button>}
      >
        {recorded.name}, time in {formatMYT(Date.parse(recorded.timeIn), 'datetime12')}.
      </Message>
    );
  } else if (state === 'loading') {
    body = <Card className="ff-progress"><span className="spinner" /> Opening the form…</Card>;
  } else if (state === 'gone') {
    body = <Message title="This link is no longer in use">Please ask IT for the current server room QR code.</Message>;
  } else if (state === 'error') {
    body = (
      <Message
        title="This form cannot be opened right now"
        action={<Button onClick={() => { setState('loading'); setAttempt((n) => n + 1); }}>Try again</Button>}
      >
        Please check your connection and try again in a moment.
      </Message>
    );
  } else {
    body = <VisitForm code={code} onRecorded={setRecorded} onGone={() => setState('gone')} />;
  }

  return (
    <div className="pc-page">
      <header className="pc-bar">
        <Logo size={32} />
        <div className="pc-bar-text">
          <span className="pc-bar-org">PMW Group · IT</span>
          <span className="pc-bar-title">Server room log</span>
        </div>
      </header>
      <main className="pc-main">{body}</main>
      <footer className="pc-foot">Your name, purpose and time in are kept by PMW IT.</footer>
    </div>
  );
}
