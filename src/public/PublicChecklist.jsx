import { useEffect, useState } from 'react';
import Button from '../components/ui/Button';
import { Card } from '../components/ui/Surfaces';
import { Lock } from '../components/ui/Icons';
import { isLinkCode } from '../features/forms/links/linkCode';
import {
  ChecklistForm, Frame, Message, SignedCopy,
} from './checklistParts';
import { request } from './request';

/**
 * A shared checklist, opened from its link by somebody with no sign-in.
 *
 * What may be changed, and what is believed when it comes back, is the
 * server's decision (`server/checklistLinkApi.js`). This page only draws what
 * the server said: IT's fixed values as text, the rest as inputs. Once signed,
 * the same link shows the signed copy, ready to print or save as PDF.
 */

const codeFromPath = () => {
  const match = /^\/c\/([^/?#]+)/.exec(window.location.pathname);
  return match && isLinkCode(match[1]) ? match[1] : null;
};

const GONE = { state: 'gone' };
const FOOT = 'This form was shared with you by PMW IT. If it was not meant for you, please close it.';

export default function PublicChecklist() {
  const [code] = useState(codeFromPath);
  const [data, setData] = useState(() => (code ? null : GONE));
  const [justSigned, setJustSigned] = useState(false);
  const [attempt, setAttempt] = useState(0);

  useEffect(() => {
    document.title = 'PMW IT — Asset checklist';
  }, []);

  useEffect(() => {
    if (!code) return undefined;
    let live = true;
    request(`/api/c/${code}`).then(
      ({ status, body }) => {
        if (!live) return;
        if (status === 200) setData(body);
        else if (status === 404) setData(GONE);
        else setData({ state: 'error', error: body.error });
      },
      () => {
        if (live) setData({ state: 'error' });
      },
    );
    return () => { live = false; };
  }, [code, attempt]);

  const retry = () => {
    setData(null);
    setAttempt((count) => count + 1);
  };

  let body;
  if (!data) {
    body = (
      <Card className="ff-progress"><span className="spinner" /> Opening your checklist…</Card>
    );
  } else if (data.state === 'gone') {
    body = (
      <Message title="This link is no longer available">
        It may have expired or been cancelled. Please ask IT to send you a new one.
      </Message>
    );
  } else if (data.state === 'error') {
    body = (
      <Message
        title="This form cannot be opened right now"
        action={<Button onClick={retry}>Try again</Button>}
      >
        {data.error || 'Please check your connection and try again in a moment.'}
      </Message>
    );
  } else if (data.state === 'signed') {
    body = <SignedCopy copy={data} justSigned={justSigned} />;
  } else {
    body = (
      <ChecklistForm
        data={data}
        intro={(
          <>
            Check the details below, fill in anything still empty, then sign.
            Fields with a <Lock size={12} aria-label="lock" /> were filled in by IT.
          </>
        )}
        send={(answers) => request(`/api/c/${code}`, { method: 'POST', body: JSON.stringify(answers) })}
        onAlreadySigned={() => window.location.reload()}
        onSigned={(copy) => {
          setJustSigned(true);
          setData(copy);
          window.scrollTo({ top: 0 });
        }}
        onGone={() => setData(GONE)}
      />
    );
  }

  return <Frame foot={FOOT}>{body}</Frame>;
}
