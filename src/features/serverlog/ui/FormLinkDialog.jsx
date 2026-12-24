import { useEffect, useState } from 'react';
import { createPortal } from 'react-dom';
import QRCode from 'qrcode';
import Button from '../../../components/ui/Button';
import Logo from '../../../components/Logo';
import { ErrorBanner } from '../../../components/ui/Surfaces';
import { Check, Copy, ExternalLink, Printer, QrCode, RefreshCw } from '../../../components/ui/Icons';
import { useConfirm } from '../../../components/ui/useConfirm';
import { logUrl } from '../logLink';
import Dialog from './Dialog';

/** The page to stick on the server room door. On paper only: hidden until it is printed. */
function Poster({ url, qr }) {
  return createPortal(
    <div className="sl-poster" aria-hidden="true">
      <Logo size={64} />
      <h1>Server room access</h1>
      <p>Scan this code and fill in the form before you go in.</p>
      <img src={qr} alt="" />
      <p className="sl-poster-url">{url}</p>
      <p className="sl-poster-foot">No sign-in needed. PMW Group IT</p>
    </div>,
    document.body,
  );
}

/** The public form's QR and link: copy, open, print, or replace. */
export default function FormLinkDialog({ load, replace, canReplace, onClose }) {
  const [code, setCode] = useState(null);
  const [qr, setQr] = useState('');
  const [error, setError] = useState('');
  const [attempt, setAttempt] = useState(0);
  const [copied, setCopied] = useState(false);
  const [replacing, setReplacing] = useState(false);
  const { ask, dialog } = useConfirm();
  const url = code ? logUrl(code) : '';

  useEffect(() => {
    let live = true;
    load().then(
      (found) => { if (live) setCode(found); },
      (failure) => { if (live) setError(failure.message); },
    );
    return () => { live = false; };
  }, [load, attempt]);

  useEffect(() => {
    if (!url) return undefined;
    let live = true;
    // Large enough to stay sharp on a printed A4 page.
    QRCode.toDataURL(url, { margin: 1, width: 900 }).then(
      (data) => { if (live) setQr(data); },
      () => { if (live) setError('The QR code could not be drawn. The link still works.'); },
    );
    return () => { live = false; };
  }, [url]);

  const copy = async () => {
    try {
      await navigator.clipboard.writeText(url);
      setCopied(true);
      setTimeout(() => setCopied(false), 1800);
    } catch {
      // No clipboard here: the link is on screen to be selected by hand.
    }
  };

  const print = () => {
    document.body.classList.add('sl-printing');
    window.addEventListener('afterprint', () => document.body.classList.remove('sl-printing'), { once: true });
    window.print();
  };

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
      const next = await replace();
      setQr('');
      setCode(next);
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
          <>
            <div className="sl-qr">{qr && <img src={qr} alt="QR code for the server room form" />}</div>
            <input className="ff-input sl-url" readOnly value={url} aria-label="Form link"
              onFocus={(event) => event.target.select()} />
            <div className="sl-link-actions">
              <Button icon={Printer} onClick={print} disabled={!qr}>Print QR page</Button>
              <Button variant="secondary" icon={copied ? Check : Copy} onClick={copy}>{copied ? 'Copied' : 'Copy link'}</Button>
              <Button variant="secondary" icon={ExternalLink} onClick={() => window.open(url, '_blank', 'noopener')}>Open form</Button>
              {canReplace && (
                <Button variant="ghost" icon={RefreshCw} loading={replacing} onClick={swap}>Replace link</Button>
              )}
            </div>
          </>
        )}
        <div className="ui-confirm-actions"><Button variant="secondary" onClick={onClose} disabled={replacing}>Close</Button></div>
      </Dialog>
      {dialog}
      {qr && <Poster url={url} qr={qr} />}
    </>
  );
}
