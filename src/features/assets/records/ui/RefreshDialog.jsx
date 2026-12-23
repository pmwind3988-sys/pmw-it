import { useEffect, useRef } from 'react';
import Button from '../../../../components/ui/Button';
import { AlertTriangle, Check } from '../../../../components/ui/Icons';

const NAMED = 6;
const plural = (n, word) => `${n} ${word}${n === 1 ? '' : 's'}`;

function Running({ state, onStop }) {
  const { text, done = 0, total = 0 } = state.step;
  const percent = total ? Math.round((done / total) * 100) : 0;
  return (
    <>
      <div className="ior-dialog-head">
        <span className="ior-spin" aria-hidden="true" />
        <div>
          <h2 id="ior-dialog-title">Refreshing from Power App</h2>
          <p role="status">{state.stopping ? 'Stopping after the records in hand' : text}</p>
        </div>
      </div>
      <div
        className="ior-bar" role="progressbar" aria-label="Refresh progress"
        aria-valuemin="0" aria-valuemax="100" aria-valuenow={total ? percent : undefined}
      >
        <span style={{ width: `${percent}%` }} />
      </div>
      <p className="ior-dialog-note">
        Keep this page open until it finishes. If you stop, records already copied stay, and the next
        refresh picks up the rest.
      </p>
      <div className="ior-dialog-actions">
        <Button variant="secondary" loading={state.stopping} onClick={onStop}>Stop</Button>
      </div>
    </>
  );
}

function Finished({ summary, onStart, onClose }) {
  const { added, updated, unchanged, marked, held, failures, stopped } = summary;
  const troubled = failures.length > 0;
  let title = 'Records are up to date';
  if (troubled) title = `${plural(failures.length, 'thing')} could not be copied`;
  if (stopped) title = 'Refresh stopped';
  return (
    <>
      <div className="ior-dialog-head">
        <span className={`ior-mark${troubled || stopped ? ' ior-mark-warn' : ''}`} aria-hidden="true">
          {troubled || stopped ? <AlertTriangle size={20} /> : <Check size={22} />}
        </span>
        <div>
          <h2 id="ior-dialog-title">{title}</h2>
          <p role="status">{added} added, {updated} updated{stopped ? '' : `, ${unchanged} unchanged`}</p>
        </div>
      </div>
      {stopped && <p className="ior-dialog-note">What was copied stays. The next refresh does the rest.</p>}
      {marked > 0 && (
        <p className="ior-dialog-note">
          {plural(marked, 'record')} no longer in the Power App. {marked === 1 ? 'Its copy is' : 'Their copies are'} kept and marked.
        </p>
      )}
      {held > 0 && (
        <p className="ior-dialog-note">
          The Power App left out {plural(held, 'record')} copied before. That is most of the list, so your account may
          only be able to see some of them. Nothing was marked as removed.
        </p>
      )}
      {troubled && (
        <>
          <ul className="ior-failures">
            {failures.slice(0, NAMED).map((failure, i) => (
              <li key={`${i}:${failure.name}`}>{failure.name}: {failure.what} not copied</li>
            ))}
            {failures.length > NAMED && <li>and {failures.length - NAMED} more</li>}
          </ul>
          <p className="ior-dialog-note">The next refresh tries these again.</p>
        </>
      )}
      <div className="ior-dialog-actions">
        {(troubled || stopped) && <Button variant="secondary" onClick={onStart}>Try again</Button>}
        <Button onClick={onClose}>Done</Button>
      </div>
    </>
  );
}

function Failed({ message, onStart, onClose }) {
  return (
    <>
      <div className="ior-dialog-head">
        <span className="ior-mark ior-mark-warn" aria-hidden="true"><AlertTriangle size={20} /></span>
        <div>
          <h2 id="ior-dialog-title">The refresh did not run</h2>
          <p role="alert">{message}</p>
        </div>
      </div>
      <p className="ior-dialog-note">Nothing already in the list was lost.</p>
      <div className="ior-dialog-actions">
        <Button variant="secondary" onClick={onClose}>Close</Button>
        <Button onClick={onStart}>Try again</Button>
      </div>
    </>
  );
}

/**
 * What a refresh looks like from start to end. A native modal, so the page
 * behind cannot be reached. While it runs only Stop ends it: a stray click or
 * Escape would otherwise hide work that is still going on.
 */
export default function RefreshDialog({ state, onStart, onStop, onClose }) {
  const box = useRef(null);
  const running = state.phase === 'running';

  useEffect(() => {
    const dialog = box.current;
    dialog.showModal();
    return () => dialog.close();
  }, []);

  const onEscape = (event) => {
    event.preventDefault();
    if (!running) onClose();
  };

  return (
    <dialog
      ref={box}
      className="ior-dialog"
      aria-labelledby="ior-dialog-title"
      onCancel={onEscape}
      onKeyDown={(event) => { if (event.key === 'Escape') onEscape(event); }}
    >
      {running && <Running state={state} onStop={onStop} />}
      {state.phase === 'done' && <Finished summary={state.summary} onStart={onStart} onClose={onClose} />}
      {state.phase === 'failed' && <Failed message={state.message} onStart={onStart} onClose={onClose} />}
    </dialog>
  );
}
