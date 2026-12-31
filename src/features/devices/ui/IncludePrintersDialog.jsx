import { useState } from 'react';
import Button from '../../../components/ui/Button';
import Dialog from '../../../components/ui/Dialog';
import { Printer } from '../../../components/ui/Icons';
import { plural } from '../../../utils/plural';
import { printersByRegion } from '../printers/printerSheet';

export const NO_PRINTERS = 'none';
export const ALL_PRINTERS = 'all';

/**
 * Asked before the device list is exported to Excel: whether its Printers
 * sheet is wanted, and for which region. `onAnswer` gets a choice, or null
 * when the export is cancelled.
 */
export default function IncludePrintersDialog({ printers, error, onAnswer }) {
  const [choice, setChoice] = useState(error ? NO_PRINTERS : ALL_PRINTERS);
  const choices = [
    ...(error ? [] : [
      { value: ALL_PRINTERS, label: 'All printers', count: printers.length },
      ...printersByRegion(printers).map(({ region, count }) => ({ value: region, label: `${region} only`, count })),
    ]),
    { value: NO_PRINTERS, label: 'No printers' },
  ];

  return (
    <Dialog title="Include printers?" icon={Printer} onClose={() => onAnswer(null)}>
      <form className="es-form" onSubmit={(event) => { event.preventDefault(); onAnswer(choice); }}>
        <p className="es-intro">
          {error ? `The printers could not be read, so only the machines can be exported. ${error}` : 'They go on their own sheet in the same Excel file.'}
        </p>
        <fieldset className="pr-choices">
          <legend className="pr-hidden">Printers to include</legend>
          {choices.map(({ value, label, count }) => (
            <label key={value}>
              <input type="radio" name="printers" value={value} checked={choice === value} onChange={() => setChoice(value)} />
              <span>{label}</span>
              {count !== undefined && <small>{plural(count, 'printer')}</small>}
            </label>
          ))}
        </fieldset>
        <div className="ui-confirm-actions">
          <Button variant="secondary" type="button" onClick={() => onAnswer(null)}>Cancel</Button>
          <Button type="submit">Export</Button>
        </div>
      </form>
    </Dialog>
  );
}
