import { useEffect, useId } from 'react';

/** The app's dialog frame: a title, a body, Escape and the backdrop close it. */
export default function Dialog({ title, icon: Icon, onClose, locked = false, children }) {
  const id = useId();
  useEffect(() => {
    const onKey = (event) => { if (event.key === 'Escape' && !locked) onClose(); };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [locked, onClose]);

  return (
    <div className="ui-confirm" role="dialog" aria-modal="true" aria-labelledby={id}>
      <button type="button" className="ui-confirm-back" aria-label="Close" onClick={() => !locked && onClose()} />
      <div className="ui-confirm-box sl-box">
        <h2 className="ui-confirm-title" id={id}><Icon size={16} /> {title}</h2>
        {children}
      </div>
    </div>
  );
}
