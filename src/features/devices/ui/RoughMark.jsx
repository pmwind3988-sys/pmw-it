import { Info } from '../../../components/ui/Icons';
import { isRoughEntry } from '../masterlist/readMasterlist';

const ROUGH_TEXT = 'Rough entry from the masterlist: the person, department, brand, Windows and processor only. '
  + 'Scan this PC and the scan fills it in.';

/** The (i) beside a machine's name when it came from a masterlist, not a scan. */
export default function RoughMark({ device, inline = false }) {
  if (!isRoughEntry(device)) return null;
  if (inline) {
    return (
      <p className="rough-note">
        <Info size={16} aria-hidden="true" />
        <span>{ROUGH_TEXT}</span>
      </p>
    );
  }
  return (
    <span className="rough-mark" role="img" aria-label={ROUGH_TEXT} title={ROUGH_TEXT}>
      <Info size={14} aria-hidden="true" />
    </span>
  );
}
