import { Link } from 'react-router-dom';
import { Laptop, Monitor } from '../../../components/ui/Icons';
import { statusOf, SPARE, RETIRED, IN_REPAIR } from '../lifecycle/status';
import { PARTS } from '../standards/defaultStandard.js';
import GradeLadder from './GradeLadder';

const STATUS_PILL = {
  [SPARE]: { text: 'In IT Stash', tone: 'stash' },
  [RETIRED]: { text: 'Retired', tone: 'retired' },
  [IN_REPAIR]: { text: 'In repair', tone: 'repair' },
};

/** Only the parts that are not fine: Critical and Needs attention. Everything else is left out. */
const notFine = (device) => PARTS
  .map(({ key, label }) => ({ label, grade: device.parts?.[key]?.grade }))
  .filter(({ grade }) => grade === 'Critical' || grade === 'Needs attention');

/**
 * One machine in a department's list. Its grades are shown only when the
 * "Grades" switch is on (`showGrades`, the same choice as the List's grade
 * columns): then the parts that are not fine, each as a grade bar.
 */
export default function MachineCard({ device, showGrades = false }) {
  const status = statusOf(device);
  const owner = device.owner || 'No owner recorded';
  const pill = STATUS_PILL[status];
  const parts = notFine(device);
  const Glyph = device.deviceType === 'Desktop' ? Monitor : Laptop;
  const partsText = parts.length
    ? parts.map(({ label, grade }) => `${label} ${grade}`).join(', ')
    : 'all parts fine';
  const deviceType = device.deviceType === 'Desktop' ? 'PC' : (device.deviceType ?? 'Unknown');

  return (
    <Link
      to={`/devices/${device.id}`}
      className="mc"
      aria-label={`${owner}, ${device.computerName ?? 'no computer name'}${pill ? `, ${pill.text}` : ''}${showGrades ? `, ${partsText}` : ''}`}
    >
      <span className="mc-head">
        <span className="mc-who">
          <strong>{owner}</strong>
          <span className="mc-name">{device.computerName}</span>
        </span>
        {pill && <span className={`mc-status mc-status-${pill.tone}`}>{pill.text}</span>}
      </span>
      <span className="mc-type"><Glyph size={18} /> {deviceType}</span>
      {showGrades && (parts.length > 0
        ? (
          <span className="mc-grades">
            {parts.map(({ label, grade }) => <GradeLadder key={label} grade={grade} label={label} />)}
          </span>
        )
        : <span className="mc-fine">All parts fine</span>)}
    </Link>
  );
}
