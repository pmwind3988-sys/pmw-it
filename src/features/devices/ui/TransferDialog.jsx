import { useEffect, useId, useMemo, useState } from 'react';
import Button from '../../../components/ui/Button';
import { regionOf, transferChoices } from '../map/regions';
import { cleanLocation } from '../map/locations';
import { statusOf, SPARE } from '../lifecycle/status';

const OTHER = '__other__';

/**
 * Move one machine to another site, and so perhaps another region: pick the
 * region, then the site (Winabumi has only its own), then the department. The
 * owner goes with it, and its History shows the move as Transferred; a spare
 * moves from one region's IT Stash to the other's.
 */
export default function TransferDialog({ device, devices, busy, onCancel, onSubmit }) {
  const id = useId();
  const choices = useMemo(() => transferChoices(devices), [devices]);
  const here = cleanLocation(device.location ?? '');
  const hereRegion = regionOf(here);
  const spare = statusOf(device) === SPARE;

  const [regionName, setRegionName] = useState(hereRegion);
  const region = choices.find((r) => r.name === regionName) ?? choices[0];
  const firstSite = (r) => r.fixedSite ?? (r.sites.find((s) => s.code === here)?.code ?? r.sites[0]?.code ?? OTHER);
  const [site, setSite] = useState(() => firstSite(region));
  const [typedSite, setTypedSite] = useState('');
  const [department, setDepartment] = useState(device.department ?? '');

  useEffect(() => {
    const onKey = (event) => {
      if (event.key === 'Escape' && !busy) onCancel();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [busy, onCancel]);

  const pickRegion = (name) => {
    const next = choices.find((r) => r.name === name);
    setRegionName(name);
    setSite(firstSite(next));
    setTypedSite('');
  };

  const location = region.fixedSite ?? (site === OTHER ? cleanLocation(typedSite) : site);
  const suggestions = region.sites.find((s) => s.code === location)?.departments ?? [];
  const sameAsNow = location === here
    && String(department).trim().toUpperCase() === String(device.department ?? '').trim().toUpperCase();
  const ready = Boolean(location) && !sameAsNow;
  const placeText = [region.name, region.fixedSite ? null : location, String(department).trim() || null].filter(Boolean).join(' · ');
  const nowText = [hereRegion, here, device.department].filter(Boolean).join(' · ') || 'No location yet';

  const submit = (event) => {
    event.preventDefault();
    if (ready && !busy) onSubmit({ location, department: String(department).trim() });
  };

  return (
    <div className="ui-confirm" role="dialog" aria-modal="true" aria-labelledby={`${id}-title`}>
      <button type="button" className="ui-confirm-back" aria-label="Cancel" onClick={() => !busy && onCancel()} />
      <form className="ui-confirm-box tr-box" onSubmit={submit}>
        <h2 className="ui-confirm-title" id={`${id}-title`}>Transfer {device.computerName}</h2>
        <p className="tr-now"><span>Now</span> {nowText}</p>

        <fieldset className="tr-field">
          <legend>Region</legend>
          <div className="tr-regions">
            {choices.map((r) => (
              <button key={r.name} type="button" className={`tr-region${r.name === region.name ? ' tr-region-on' : ''}`}
                aria-pressed={r.name === region.name} onClick={() => pickRegion(r.name)}>
                {r.name}
              </button>
            ))}
          </div>
        </fieldset>

        {region.fixedSite ? (
          <p className="tr-fixed">{region.name} has one site, so the machine goes to {region.fixedSite}.</p>
        ) : (
          <label className="tr-field" htmlFor={`${id}-site`}>
            Site
            <select id={`${id}-site`} value={site} onChange={(event) => setSite(event.target.value)}>
              {region.sites.map((s) => <option key={s.code} value={s.code}>{s.code}</option>)}
              <option value={OTHER}>Another site…</option>
            </select>
            {site === OTHER && (
              <input className="tr-input" value={typedSite} onChange={(event) => setTypedSite(event.target.value)}
                placeholder="Site code, for example F6" aria-label="New site code" autoComplete="off" />
            )}
          </label>
        )}

        <label className="tr-field" htmlFor={`${id}-dept`}>
          Department
          <input id={`${id}-dept`} className="tr-input" list={`${id}-depts`} value={department}
            onChange={(event) => setDepartment(event.target.value)} autoComplete="off"
            placeholder={suggestions.length ? `For example ${suggestions[0]}` : 'Leave blank if none yet'} />
          <datalist id={`${id}-depts`}>
            {suggestions.map((name) => <option key={name} value={name} />)}
          </datalist>
        </label>

        <p className="tr-what" role="status">
          {!location && 'Choose the site it is going to.'}
          {location && sameAsNow && 'That is where it is now.'}
          {ready && (spare
            ? `It moves to ${region.name}'s IT Stash${region.fixedSite ? '' : ` at ${location}`}.`
            : `It moves to ${placeText}. ${device.owner ? `${device.owner} keeps it, and its` : 'Its'} History shows the move as Transferred.`)}
        </p>

        <div className="ui-confirm-actions">
          <Button variant="secondary" type="button" onClick={onCancel} disabled={busy}>Cancel</Button>
          <Button type="submit" loading={busy} disabled={!ready}>Transfer</Button>
        </div>
      </form>
    </div>
  );
}
