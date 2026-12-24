import { useEffect, useState } from 'react';
import { createPortal } from 'react-dom';
import QRCode from 'qrcode';
import Button from './ui/Button';
import Logo from './Logo';
import { ErrorBanner } from './ui/Surfaces';
import { Check, Copy, ExternalLink, Printer } from './ui/Icons';

/** The page to stick on a wall. On paper only: hidden until it is printed. */
function Poster({ url, qr, title, lead }) {
  return createPortal(
    <div className="sl-poster" aria-hidden="true">
      <Logo size={64} />
      <h1>{title}</h1>
      <p>{lead}</p>
      <img src={qr} alt="" />
      <p className="sl-poster-url">{url}</p>
      <p className="sl-poster-foot">No sign-in needed. PMW Group IT</p>
    </div>,
    document.body,
  );
}

/**
 * A public form's QR and address: print, copy or open. `poster` is
 * `{ title, lead }`, `openUrl` where "Open form" goes when not the address
 * itself, and `children` any further buttons. Give it a `key` of the url.
 */
export default function QrShare({
  url, openUrl = url, alt, poster, children,
}) {
  const [qr, setQr] = useState('');
  const [failed, setFailed] = useState(false);
  const [copied, setCopied] = useState(false);

  useEffect(() => {
    let live = true;
    // Large enough to stay sharp on a printed A4 page.
    QRCode.toDataURL(url, { margin: 1, width: 900 }).then(
      (data) => { if (live) setQr(data); },
      () => { if (live) setFailed(true); },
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

  return (
    <>
      {failed && <ErrorBanner message="The QR code could not be drawn. The link still works." />}
      <div className="sl-qr">{qr && <img src={qr} alt={alt} />}</div>
      <input className="ff-input sl-url" readOnly value={url} aria-label="Form link"
        onFocus={(event) => event.target.select()} />
      <div className="sl-link-actions">
        <Button icon={Printer} onClick={print} disabled={!qr}>Print QR page</Button>
        <Button variant="secondary" icon={copied ? Check : Copy} onClick={copy}>{copied ? 'Copied' : 'Copy link'}</Button>
        <Button variant="secondary" icon={ExternalLink} onClick={() => window.open(openUrl, '_blank', 'noopener')}>Open form</Button>
        {children}
      </div>
      {qr && <Poster url={url} qr={qr} {...poster} />}
    </>
  );
}
