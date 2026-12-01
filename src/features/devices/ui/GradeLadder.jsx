import { GRADES, UNKNOWN } from '../standards/defaultStandard';
import { GRADE_SLUG } from '../standards/gradeColors';

/**
 * A grade as a four-step bar in the grade's own colour, then its word:
 * Critical fills one step, Optimal all four, Unknown none. `label` (a part
 * name) goes in front when given. Styled by `.gl` in devices-list.css.
 */
export default function GradeLadder({ grade, label }) {
  const known = GRADES.includes(grade);
  const rung = known ? GRADES.indexOf(grade) + 1 : 0;
  const slug = known ? GRADE_SLUG[grade] : 'unknown';
  return (
    <span className={`gl gl-${slug}`}>
      {label && <span className="gl-label">{label}</span>}
      <span className="gl-rungs" aria-hidden="true">
        {GRADES.map((g, i) => <i key={g} className={i < rung ? 'on' : undefined} />)}
      </span>
      {known ? grade : UNKNOWN}
    </span>
  );
}
