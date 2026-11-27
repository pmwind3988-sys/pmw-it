import { useEffect, useRef } from 'react';
import { X } from '../../../components/ui/Icons';
import { initialsOf } from '../../../utils/initials';
import { formatMYT } from '../../../utils/malaysiaTime';

const date = (ms) => (typeof ms === 'number' ? formatMYT(ms, 'date') : '?');

/** "Who uses this machine": the current user (or None) and the one before. */
export default function UsersDialog({ users, onClose }) {
  const closeRef = useRef(null);

  useEffect(() => {
    closeRef.current?.focus();
    const onKey = (event) => {
      if (event.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [onClose]);

  const { current, previous, noneReason } = users;
  return (
    <div className="mu-scrim" onClick={(event) => { if (event.target === event.currentTarget) onClose(); }}>
      <div className="mu-dialog" role="dialog" aria-modal="true" aria-labelledby="mu-title">
        <div className="mu-head">
          <h2 id="mu-title">Who uses this machine</h2>
          <button type="button" ref={closeRef} className="mu-close" onClick={onClose} aria-label="Close">
            <X size={18} />
          </button>
        </div>
        <div className="mu-row mu-row-now">
          <span className={`mu-avatar${current ? '' : ' mu-avatar-none'}`} aria-hidden="true">
            {current ? initialsOf(current.name) : '–'}
          </span>
          <span>
            <span className="mu-k">Current user</span>
            <span className="mu-name">{current ? current.name : 'None'}</span>
            <span className="mu-when">
              {current
                ? `${current.sinceApprox ? 'since at least ' : 'since '}${date(current.since)}`
                : noneReason}
            </span>
          </span>
        </div>
        {previous && (
          <div className="mu-row">
            <span className="mu-avatar mu-avatar-old" aria-hidden="true">{initialsOf(previous.name)}</span>
            <span>
              <span className="mu-k">Previous user</span>
              <span className="mu-name">{previous.name}</span>
              <span className="mu-when">{date(previous.from)} – {date(previous.to)}</span>
            </span>
          </div>
        )}
      </div>
    </div>
  );
}
