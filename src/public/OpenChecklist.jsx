import { useEffect, useRef, useState } from 'react';
import Button from '../components/ui/Button';
import { Card } from '../components/ui/Surfaces';
import { emptyChecklist } from '../features/forms/checklistForm';
import { LOCKABLE_FIELDS } from '../features/forms/links/linkRules';
import { newLinkCode } from '../features/forms/links/linkCode';
import { OPEN_FORM_PATH } from '../features/forms/links/openForm';
import {
  ChecklistForm, Frame, Message, SignedCopy,
} from './checklistParts';
import { request } from './request';

/**
 * The asset checklist for anybody, with no link and no sign-in. Once signed,
 * the address becomes that person's own copy (`/c/<code>`).
 */

const API = '/api/checklist';

export default function OpenChecklist() {
  const [data, setData] = useState(null);
  const [attempt, setAttempt] = useState(0);
  // One code per form type, kept between tries: the server makes a checklist
  // under it once, so sending again after a dropped signal is not a second one.
  const codes = useRef({});

  useEffect(() => {
    let live = true;
    request(API).then(
      ({ status, body }) => {
        if (!live) return;
        setData(status === 200 || body.state === 'paused' ? body : { state: 'error', error: body.error });
      },
      () => { if (live) setData({ state: 'error' }); },
    );
    return () => { live = false; };
  }, [attempt]);

  const send = (answers) => {
    const { formMode } = answers.values;
    codes.current[formMode] ??= newLinkCode();
    return request(API, {
      method: 'POST',
      body: JSON.stringify({ ...answers, code: codes.current[formMode] }),
    });
  };

  let body;
  if (!data) {
    body = <Card className="ff-progress"><span className="spinner" /> Opening the form…</Card>;
  } else if (data.state === 'signed') {
    body = <SignedCopy copy={data} justSigned onAnother={() => window.location.assign(OPEN_FORM_PATH + window.location.search)} />;
  } else if (data.state === 'open') {
    body = (
      <ChecklistForm
        data={{ values: emptyChecklist(), editable: LOCKABLE_FIELDS, options: data.options }}
        intro="Choose the form type, fill in your details, then sign."
        chooseMode
        send={send}
        onSigned={(copy) => {
          window.history.replaceState(null, '', `/c/${copy.code}${window.location.search}`);
          setData(copy);
          window.scrollTo({ top: 0 });
        }}
        onGone={() => setData({ state: 'error' })}
        onAlreadySigned={() => {
          const [code] = Object.values(codes.current).slice(-1);
          window.location.replace(`/c/${code}`);
        }}
      />
    );
  } else {
    body = (
      <Message
        title={data.state === 'paused' ? 'This form is closed for now' : 'This form cannot be opened right now'}
        action={<Button onClick={() => { setData(null); setAttempt((count) => count + 1); }}>Try again</Button>}
      >
        {data.error || 'Please check your connection and try again in a moment.'}
      </Message>
    );
  }

  return <Frame foot="PMW Group IT">{body}</Frame>;
}
