import { useEffect, useId, useMemo, useState } from 'react';
import Button from '../../../components/ui/Button';
import { transferChoices } from '../map/regions';
import {
  normaliseGroups, overlapsOf, cleanMember, memberKey, memberName, isLabelMember,
} from '../map/groups';

const WHOLE = '';
let nextId = 1;
const newId = () => `g${Date.now().toString(36)}${(nextId++).toString(36)}`;

/**
 * Make, rename, reorder and delete the Groups view's groups, and choose each
 * group's pieces: a whole region, a site, or a department at a site, from any
 * region -- or an estimate label, which gathers every "+ Estimate" with that
 * label. Order matters -- a machine counts in the first group that holds it
 * -- so overlaps are named as they are made. Nothing is saved until Save.
 */
export default function GroupEditor({
  devices, groups, estimates = [], onSave, onClose,
}) {
  const id = useId();
  const choices = useMemo(() => transferChoices(devices), [devices]);
  // Every label an estimate carries, for an "estimate label" piece.
  const labels = useMemo(() => {
    const seen = new Map();
    for (const e of estimates) {
      const label = String(e.label ?? '').trim();
      if (label && !seen.has(label.toLowerCase())) seen.set(label.toLowerCase(), label);
    }
    return [...seen.values()].sort((a, b) => a.localeCompare(b));
  }, [estimates]);
  const [draft, setDraft] = useState(() => normaliseGroups(groups));
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');
  // The piece being picked: which group, and the region / site / department chosen so far.
  const [picking, setPicking] = useState(null);

  useEffect(() => {
    const onKey = (event) => {
      if (event.key === 'Escape' && !busy) onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [busy, onClose]);

  // An unnamed group is checked under a stand-in name, so its overlaps still show.
  const nameOf = (g, i) => g.name.trim() || `Group ${i + 1}`;
  const overlaps = overlapsOf(draft.map((g, i) => ({ ...g, name: nameOf(g, i) })));
  const wholeClashes = overlaps.filter((o) => o.kind === 'all').length;
  const update = (gid, change) => setDraft((all) => all.map((g) => (g.id === gid ? { ...g, ...change } : g)));
  const move = (index, by) => setDraft((all) => {
    const next = [...all];
    const [g] = next.splice(index, 1);
    next.splice(index + by, 0, g);
    return next;
  });

  const region = picking ? choices.find((r) => r.name === picking.region) ?? choices[0] : null;
  const site = region ? (region.fixedSite ?? picking.location) : WHOLE;
  const departments = region?.sites.find((s) => s.code === site)?.departments ?? [];
  const addPiece = () => {
    const member = picking.kind === 'label'
      ? cleanMember({ label: picking.label })
      : cleanMember({ region: region.name, location: site, department: site ? picking.department : WHOLE });
    const group = draft.find((g) => g.id === picking.group);
    if (!group.members.some((m) => memberKey(m) === memberKey(member))) update(group.id, { members: [...group.members, member] });
    setPicking(null);
  };

  const save = async () => {
    setBusy(true);
    setError('');
    try {
      await onSave(draft.filter((g) => g.name.trim()));
      onClose();
    } catch (failure) {
      setError(failure.message);
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="ui-confirm" role="dialog" aria-modal="true" aria-labelledby={`${id}-title`}>
      <button type="button" className="ui-confirm-back" aria-label="Close" onClick={() => !busy && onClose()} />
      <div className="ui-confirm-box ge-box">
        <h2 className="ui-confirm-title" id={`${id}-title`}>Manage groups</h2>
        <p className="ge-intro">
          A group mixes pieces from any region: a whole region, a site, or one department. A machine counts in the
          first group that holds it, so put the most specific groups first. Anything in no group shows under
          Everything else.
        </p>

        <ol className="ge-list">
          {draft.map((g, index) => (
            <li key={g.id} className="ge-group">
              <div className="ge-group-head">
                <input className="ge-name" value={g.name} placeholder="Group name, for example KL"
                  aria-label={`Name of group ${index + 1}`} onChange={(event) => update(g.id, { name: event.target.value })} />
                <Button variant="secondary" size="sm" disabled={index === 0} onClick={() => move(index, -1)}
                  aria-label={`Move ${g.name || 'this group'} up`}>↑</Button>
                <Button variant="secondary" size="sm" disabled={index === draft.length - 1} onClick={() => move(index, 1)}
                  aria-label={`Move ${g.name || 'this group'} down`}>↓</Button>
                <Button variant="secondary" size="sm" onClick={() => setDraft((all) => all.filter((x) => x.id !== g.id))}>Delete</Button>
              </div>
              <ul className="ge-pieces">
                {g.members.map((m) => {
                  const overlap = overlaps.find((o) => o.group === nameOf(g, index) && memberKey(o.member) === memberKey(m));
                  // All of it already in an earlier group: a warning. Only part of it: just say what is taken out.
                  const all = overlap?.kind === 'all';
                  const minusText = overlap?.kind === 'part'
                    ? overlap.minus.map((x) => `${x.member.department || x.member.location} (in ${x.group})`).join(', ')
                    : '';
                  let suffix = '';
                  if (!isLabelMember(m) && !m.location) suffix = ' (whole region)';
                  else if (!isLabelMember(m) && !m.department && m.location !== m.region.toUpperCase()) suffix = ' (whole site)';
                  let tip;
                  if (all) tip = `All of it is already counted in ${overlap.countsIn}`;
                  else if (minusText) tip = `Counts here minus ${minusText}`;
                  return (
                    <li key={memberKey(m)} title={tip}
                      className={`ge-piece${all ? ' ge-piece-clash' : ''}${isLabelMember(m) ? ' ge-piece-label' : ''}`}>
                      {memberName(m) || m.region}{suffix}
                      {all && <small> all counted in {overlap.countsIn}</small>}
                      {minusText && <small> minus {minusText}</small>}
                      <button type="button" className="ge-remove" aria-label={`Remove ${memberName(m)}`}
                        onClick={() => update(g.id, { members: g.members.filter((x) => memberKey(x) !== memberKey(m)) })}>×</button>
                    </li>
                  );
                })}
                <li>
                  <button type="button" className="pl-link" onClick={() => setPicking({
                    group: g.id, kind: 'place', region: choices[0]?.name, location: WHOLE, department: WHOLE, label: labels[0] ?? '',
                  })}>
                    + Add a piece
                  </button>
                </li>
              </ul>

              {picking?.group === g.id && region && (
                <div className="ge-picker">
                  <label className="es-field">
                    Piece
                    <select className="es-input" value={picking.kind}
                      onChange={(event) => setPicking((p) => ({ ...p, kind: event.target.value }))}>
                      <option value="place">A place</option>
                      <option value="label" disabled={!labels.length}>An estimate label{labels.length ? '' : ' (none yet)'}</option>
                    </select>
                  </label>
                  {picking.kind === 'label' ? (
                    <label className="es-field">
                      Estimate label
                      <select className="es-input" value={picking.label}
                        onChange={(event) => setPicking((p) => ({ ...p, label: event.target.value }))}>
                        {labels.map((l) => <option key={l} value={l}>{l}</option>)}
                      </select>
                    </label>
                  ) : (
                  <>
                  <label className="es-field">
                    Region
                    <select className="es-input" value={region.name}
                      onChange={(event) => setPicking((p) => ({ ...p, region: event.target.value, location: WHOLE, department: WHOLE }))}>
                      {choices.map((r) => <option key={r.name} value={r.name}>{r.name}</option>)}
                    </select>
                  </label>
                  {!region.fixedSite && (
                    <label className="es-field">
                      Site
                      <select className="es-input" value={picking.location}
                        onChange={(event) => setPicking((p) => ({ ...p, location: event.target.value, department: WHOLE }))}>
                        <option value={WHOLE}>The whole region</option>
                        {region.sites.map((s) => <option key={s.code} value={s.code}>{s.code}</option>)}
                      </select>
                    </label>
                  )}
                  {site && (
                    <label className="es-field">
                      Department
                      <select className="es-input" value={picking.department}
                        onChange={(event) => setPicking((p) => ({ ...p, department: event.target.value }))}>
                        <option value={WHOLE}>{region.fixedSite ? `The whole of ${region.name}` : 'The whole site'}</option>
                        {departments.map((d) => <option key={d} value={d}>{d}</option>)}
                      </select>
                    </label>
                  )}
                  </>
                  )}
                  <div className="ge-picker-actions">
                    <Button variant="secondary" size="sm" onClick={() => setPicking(null)}>Cancel</Button>
                    <Button size="sm" onClick={addPiece}>Add to {g.name || 'this group'}</Button>
                  </div>
                </div>
              )}
            </li>
          ))}
        </ol>

        <button type="button" className="pl-link ge-new"
          onClick={() => setDraft((all) => [...all, { id: newId(), name: '', members: [] }])}>
          + New group
        </button>

        <p className="es-what" role="status">
          {error || (wholeClashes
            ? `${wholeClashes} ${wholeClashes === 1 ? 'piece is' : 'pieces are'} entirely inside an earlier group, so ${wholeClashes === 1 ? 'it counts' : 'they count'} nothing here. Move it up, or remove it.`
            : '')}
        </p>
        <div className="ui-confirm-actions">
          <Button variant="secondary" onClick={onClose} disabled={busy}>Cancel</Button>
          <Button loading={busy} onClick={save}>Save groups</Button>
        </div>
      </div>
    </div>
  );
}
