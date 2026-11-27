import { PARTS } from '../standards/defaultStandard';
import { GRADE_SLUG } from '../standards/gradeColors';
import { securityRiskOf, worstGradeOf } from '../health';
import { formatScalar } from '../formatValue';
import { partBrandOf } from '../brandLogo';
import BrandLogo from './BrandLogo';
import { BlankValue } from './EmptyArt';

const GLYPH = { Critical: '!', 'Needs attention': '!', Moderate: '–', Optimal: '✓', Unknown: '?' };
const gradeOf = (part) => (GLYPH[part?.grade] ? part.grade : 'Unknown');
const slugOf = (grade) => GRADE_SLUG[grade] ?? 'unknown';

/** A value as the page shows it, or null when the scan left it blank. */
const shown = (value, kind) => {
  const text = formatScalar(value, kind);
  return text && text !== '—' ? text : null;
};
const joined = (...parts) => parts.filter(Boolean).join(' · ') || null;

/** A titled group of label / value rows. Blank rows are dropped, and a
 *  section the scan said nothing about is left out rather than drawn empty. */
function Section({ title, rows }) {
  const filled = rows.filter((row) => row.value);
  if (!filled.length) return null;
  return (
    <section className="sl-section">
      <h2 className="sl-title">{title}</h2>
      <dl className="sl-rows">
        {filled.map((row) => (
          <div className="sl-row" key={row.label}>
            <dt className="sl-label">{row.label}</dt>
            <dd className={`sl-value${row.mono ? ' sl-mono' : ''}`}>{row.value}</dd>
            <dd className="sl-grade" />
          </div>
        ))}
      </dl>
    </section>
  );
}

/**
 * The machine as a spec sheet: a label, the value in full, and a grade chip
 * for the five graded parts. The rest of what the scan read is one tab over.
 */
export default function SpecList({ device, showTones, onShowAll }) {
  const worst = worstGradeOf(device);
  const calloutTone = worst === 'Critical' ? 'critical' : worst === 'Needs attention' ? 'attention' : 'neutral';
  const standardName = device.personaLabel ? `Graded against the ${device.personaLabel} standard` : '';
  const risk = device.riskLevel
    ? `${securityRiskOf(device.riskLevel)}${typeof device.riskScore === 'number' ? ` · ${device.riskScore} / 100` : ''}`
    : null;

  return (
    <div className="sl">
      {device.actionRequired && device.actionRequired !== 'Nothing to do' && (
        <p className={`mh-callout mh-callout-${calloutTone}`}>
          <strong>What to do:</strong> {device.actionRequired}
        </p>
      )}

      <section className="sl-section">
        <h2 className="sl-title">
          Performance
          {standardName && <span className="sl-sub">{standardName}</span>}
        </h2>
        <dl className="sl-rows">
          {PARTS.map(({ key, label }) => {
            const part = device.parts?.[key] ?? {};
            const grade = gradeOf(part);
            const slug = slugOf(grade);
            return (
              <div className="sl-row" key={key}>
                <dt className="sl-label">
                  <span className="sl-logo">
                    <BrandLogo brand={partBrandOf(key, device, part.value)} fallback={label} size={22} />
                  </span>
                  {label}
                </dt>
                <dd className="sl-value">
                  {part.value || <BlankValue />}
                  {part.reason && <span className="sl-reason">{part.reason}</span>}
                </dd>
                <dd className="sl-grade">
                  <span className={`pc-chip ${showTones ? `g-${slug}` : 'g-plain'}`}>
                    <span aria-hidden="true">{GLYPH[grade]}</span> {grade}
                  </span>
                </dd>
              </div>
            );
          })}
        </dl>
      </section>

      <Section title="Identity" rows={[
        { label: 'Computer name', value: shown(device.computerName), mono: true },
        { label: 'Serial number', value: shown(device.serialNumber), mono: true },
        { label: 'Model', value: joined(shown(device.manufacturer), shown(device.computerModel)) },
        { label: 'Device type', value: shown(device.deviceType) },
        { label: 'Owner', value: shown(device.owner) },
        { label: 'Location', value: joined(shown(device.location), shown(device.department)) },
      ]} />

      <Section title="Licences & security" rows={[
        { label: 'Office licence', value: joined(shown(device.licenseStatus), shown(device.officeLicensedTo)) },
        { label: 'Antivirus', value: shown(device.antivirusStatus) },
        { label: 'Security risk', value: risk },
        { label: 'Server link', value: device.serverDependent ? shown(device.networkRisk) : null },
      ]} />

      <Section title="Network & remote" rows={[
        { label: 'AnyDesk ID', value: shown(device.anydeskId), mono: true },
        { label: 'IP address', value: joined(shown(device.ipAddress), shown(device.ipAssignment)), mono: true },
        { label: 'Connection', value: joined(shown(device.networkType), shown(device.ssid)) },
      ]} />

      <button type="button" className="sl-all" onClick={onShowAll}>Show every field the scan read</button>
    </div>
  );
}
