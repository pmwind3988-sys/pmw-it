import { ArrowIn, ArrowOut, Hand } from '../../../../components/ui/Icons';
import { TYPE_MEANS } from '../recordModel';

const ICONS = { IN: ArrowIn, OUT: ArrowOut, Request: Hand };

export function TypeIcon({ type, size = 15 }) {
  const Icon = ICONS[type];
  return <Icon size={size} strokeWidth={2.2} />;
}

/** Which way it went, at a glance: colour, arrow and word all say the same thing. */
export default function TypeBadge({ type }) {
  return (
    <span className="ior-type">
      <span className={`ior-badge ior-badge-${type.toLowerCase()}`}><TypeIcon type={type} />{type}</span>
      <span className="ior-means">{TYPE_MEANS[type]}</span>
    </span>
  );
}
