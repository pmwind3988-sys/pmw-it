import { useEffect, useState } from 'react';
import Button from '../../../components/ui/Button';
import Dialog from '../../../components/ui/Dialog';
import QrShare from '../../../components/QrShare';
import { ErrorBanner } from '../../../components/ui/Surfaces';
import { QrCode, RefreshCw } from '../../../components/ui/Icons';
import { useConfirm } from '../../../components/ui/useConfirm';
import { logUrl } from '../logLink';

const POSTER = { title: 'Server room access', lead: 'Scan this code and fill in the form before you go in.' };

/** The public form's QR and link: copy, open, print, or replace. */
export default function FormLinkDialog({ load, replace, canReplace, onClose }) {
  const [code, setCode] = useState(null);
  const [error, setError] = useState('');
  const [attempt, setAttempt] = useState(0);
  const [replacing, setReplacing] = useState(false);
  const { ask, dialog } = useConfirm();

  useEffect(() => {
    let live = true;
    load().then(
      (found) => { if (live) setCode(found); },
      (failure) => { if (live) setError(failure.message); },
    );
    return () => { live = false; };
  }, [load, attempt]);

  const swap = async () => {
    const sure = await ask({
      title: 'Replace this link?',
      body: 'The current link and every printed QR code stop working at once. You will need to print the new one.',
      confirmLabel: 'Replace link',
    });
    if (!sure) return;
    setReplacing(true);
    setError('');
    try {
      setCode(await replace());
    } catch (failure) {
      setError(failure.message);
    } finally {
      setReplacing(false);
    }
  };

  return (
    <>
      <Dialog title="Server room form" icon={QrCode} onClose={onClose} locked={replacing || Boolean(dialog)}>
        <p className="ui-confirm-body">Anyone with this link can fill in the form. No sign-in, and they cannot see the records.</p>
        {error && <ErrorBanner message={error} onRetry={code ? undefined : () => { setError(''); setAttempt((n) => n + 1); }} />}
        {!code && !error && <p className="sl-loading"><span className="spinner" /> Getting the link…</p>}
        {code && (
          <QrShare key={code} url={logUrl(code)} alt="QR code for the server room form" poster={POSTER}>
            {canReplace && (
              <Button variant="ghost" icon={RefreshCw} loading={replacing} onClick={swap}>Replace link</Button>
            )}
          </QrShare>
        )}
        <div className="ui-confirm-actions"><Button variant="secondary" onClick={onClose} disabled={replacing}>Close</Button></div>
      </Dialog>
      {dialog}
    </>
  );
}
