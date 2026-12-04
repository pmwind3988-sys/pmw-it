import { Check } from '../ui/Icons';
import { ACKNOWLEDGEMENT, acknowledgementIntro } from '../../features/forms/checklistForm';

/**
 * What the employee agrees to when they receive equipment (IN and INDIVIDUAL
 * REQUEST), sitting just above the signature. The tick is required by
 * `validateChecklist`, and the same words print on the signed copy, so the
 * record shows what was agreed to and not only that somebody signed.
 */
export default function ChecklistAcknowledgement({ formMode, value, onChange, error }) {
  const on = value === true;

  return (
    <section
      className={`ff-ack${error ? ' ff-ack-bad' : ''}`}
      aria-labelledby="ff-ack-title"
    >
      <h2 id="ff-ack-title" className="ff-ack-title">{ACKNOWLEDGEMENT.title}</h2>
      <p className="ff-ack-intro">{acknowledgementIntro(formMode)}</p>
      <ol className="ff-ack-points">
        {ACKNOWLEDGEMENT.points.map((point) => <li key={point}>{point}</li>)}
      </ol>

      <label className={`ff-check ff-ack-agree${on ? ' ff-check-on' : ''}`}>
        <input
          type="checkbox"
          className="ff-sr-input"
          checked={on}
          onChange={(event) => onChange(event.target.checked)}
          aria-invalid={error ? true : undefined}
        />
        <span className="ff-check-box" aria-hidden="true">
          {on && <Check size={12} />}
        </span>
        <span>{ACKNOWLEDGEMENT.agree}</span>
      </label>

      {error && <p className="ff-error" role="alert">{error}</p>}
    </section>
  );
}
