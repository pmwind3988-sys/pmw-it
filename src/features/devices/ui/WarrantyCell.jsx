import ValueCell from './ValueCell';
import {
  WARRANTY_STATUS, checkUrlOf, daysLeft, vendorLabel, vendorOf,
} from '../warranty/warranty';

const TONE = {
  [WARRANTY_STATUS.expired]: 'bad',
  [WARRANTY_STATUS.soon]: 'warn',
  [WARRANTY_STATUS.ok]: 'good',
  [WARRANTY_STATUS.unchecked]: 'unknown',
};

const dayText = (ms) => new Date(ms).toLocaleDateString('en-GB', { day: 'numeric', month: 'short', year: 'numeric' });

function daysNote(device) {
  const days = daysLeft(device.warranty?.entries);
  if (days === null) return null;
  if (days < 0) return `${-days} days ago`;
  if (days === 0) return 'ends today';
  return `${days} days left`;
}

/** One warranty cell in the List. A machine nobody has checked links straight to its maker's page. */
export default function WarrantyCell({ device, field }) {
  if (field === 'warrantyStatus') {
    const status = device.warrantyStatus;
    const url = status === WARRANTY_STATUS.unchecked ? checkUrlOf(device) : null;
    return (
      <span className="wc">
        <span className={`wc-pill wc-${TONE[status] ?? 'unknown'}`}>{status}</span>
        {url && (
          <a className="wc-check" href={url} target="_blank" rel="noopener noreferrer">
            Check at {vendorLabel(vendorOf(device))} ↗
          </a>
        )}
      </span>
    );
  }
  if (field === 'warrantyEnds') {
    if (device.warrantyEnds === null) return '—';
    return (
      <span className="wc">
        {dayText(device.warrantyEnds)}
        <span className="wc-days">{daysNote(device)}</span>
      </span>
    );
  }
  if (field === 'warrantyMain') return device.warrantyMain ?? '—';
  return <ValueCell value={device.warrantyOthers} fieldKey="warrantyOthers" limit={2} />;
}
