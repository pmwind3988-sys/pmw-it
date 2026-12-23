import { useEffect, useRef, useState } from 'react';
import Button from '../../../../components/ui/Button';
import { missingOut, outDayIssue, outRecord, today } from '../missingOut';
import { dayText, itemTexts, serialLines } from '../recordModel';

function OutForm({ person, onSave, onBack, onBusy }) {
  const [day, setDay] = useState('');
  const [kept, setKept] = useState(() => person.items.map(() => true));
  const [serials, setSerials] = useState(person.serials.join('\n'));
  const [remarks, setRemarks] = useState('');
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState('');

  const save = async (event) => {
    event.preventDefault();
    const issue = outDayIssue(day, person);
    if (issue) { setError(issue); return; }
    setError('');
    setSaving(true);
    onBusy(true);
    try {
      await onSave(outRecord(person, {
        day, items: person.items.filter((_, i) => kept[i]), serials: serialLines(serials), remarks,
      }));
    } catch (failure) {
      setError(failure.message || 'The OUT record could not be saved.');
      setSaving(false);
    } finally {
      onBusy(false);
    }
  };

  return (
    <form onSubmit={save} noValidate>
      <h2 id="ior-out-title">OUT for {person.name}</h2>
      <p>{[person.employeeNo, person.position, person.entity].filter(Boolean).join(', ')}. IN on {dayText(person.day)}.</p>
      <div className="ior-form">
        <label>
          Day they left
          <input type="date" value={day} min={person.day || undefined} max={today()} disabled={saving} autoFocus onChange={(e) => { setDay(e.target.value); setError(''); }} />
        </label>
        <fieldset disabled={saving}>
          <legend>Handed back</legend>
          {person.items.length === 0 && <span className="ior-sub">Their IN record lists no item.</span>}
          {person.items.map((item, i) => (
            <label className="ior-tick" key={`${i}:${item.name}`}>
              <input type="checkbox" checked={kept[i]} onChange={() => setKept(kept.map((on, at) => (at === i ? !on : on)))} />
              {item.name}
            </label>
          ))}
        </fieldset>
        <label>
          Serial numbers, one per line
          <textarea rows={2} value={serials} disabled={saving} onChange={(e) => setSerials(e.target.value)} />
        </label>
        <label>
          Remarks
          <textarea rows={2} value={remarks} disabled={saving} onChange={(e) => setRemarks(e.target.value)} />
        </label>
      </div>
      {error && <p className="ior-form-error" role="alert">{error}</p>}
      <div className="ior-dialog-actions">
        <Button type="button" variant="secondary" disabled={saving} onClick={onBack}>Back</Button>
        <Button type="submit" loading={saving}>Add OUT record</Button>
      </div>
    </form>
  );
}

/** For admins only: somebody has an IN and left without an OUT. Pick them, say when, save. */
export default function MissingOutDialog({ records, onAdd, onClose }) {
  const box = useRef(null);
  const busy = useRef(false);
  const [query, setQuery] = useState('');
  const [person, setPerson] = useState(null);
  const [saved, setSaved] = useState('');

  useEffect(() => {
    const dialog = box.current;
    dialog.showModal();
    return () => dialog.close();
  }, []);

  const term = query.trim().toLowerCase();
  const people = missingOut(records);
  const found = people.filter((row) => `${row.name} ${row.employeeNo} ${row.position}`.toLowerCase().includes(term));

  const onEscape = (event) => {
    event.preventDefault();
    if (!busy.current) onClose();
  };

  return (
    <dialog
      ref={box} className="ior-dialog ior-dialog-wide" aria-labelledby="ior-out-title"
      onCancel={onEscape} onKeyDown={(event) => { if (event.key === 'Escape') onEscape(event); }}
    >
      {person ? (
        <OutForm
          person={person}
          onBusy={(on) => { busy.current = on; }}
          onBack={() => setPerson(null)}
          onSave={async (record) => {
            await onAdd(record);
            setSaved(`OUT added for ${record.name}, ${dayText(record.day)}.`);
            setQuery('');
            setPerson(null);
          }}
        />
      ) : (
        <>
          <h2 id="ior-out-title">IN, but no OUT</h2>
          <p>{people.length} {people.length === 1 ? 'person' : 'people'}. Most still work here: choose only someone who has left.</p>
          {saved && <p className="ior-note" role="status">{saved}</p>}
          <input
            type="search" className="ior-out-search" value={query} placeholder="Name, employee no. or position"
            aria-label="Find a person" autoFocus onChange={(event) => setQuery(event.target.value)}
          />
          <ul className="ior-people">
            {found.map((row) => (
              <li key={row.key}>
                <button type="button" onClick={() => { setSaved(''); setPerson(row); }}>
                  <strong>{row.name}</strong>
                  <span className="ior-sub">
                    {[row.employeeNo, row.position, `IN ${dayText(row.day)}`, itemTexts(row).join(', ')].filter(Boolean).join(' · ')}
                  </span>
                </button>
              </li>
            ))}
            {!found.length && <li className="ior-sub">{people.length ? 'Nobody matches that.' : 'Everybody with an IN has an OUT.'}</li>}
          </ul>
          <div className="ior-dialog-actions"><Button variant="secondary" onClick={onClose}>Close</Button></div>
        </>
      )}
    </dialog>
  );
}
