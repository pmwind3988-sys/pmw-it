import { useMemo, useRef, useState } from 'react';
import Button from '../../../components/ui/Button';
import { Card, EmptyState, ErrorBanner } from '../../../components/ui/Surfaces';
import { Pencil, Plus, Search, Trash2 } from '../../../components/ui/Icons';
import { useConfirm } from '../../../components/ui/useConfirm';
import { plural } from '../../../utils/plural';
import { locationsIn } from '../map/locations';
import {
  MONO, pickPrinters, readPrinterSheets, regionOfPrinter, searchPrinters, sharedSerials, sharesSerial,
} from '../printers/printerSheet';
import { usePrinters } from '../usePrinters';
import PrinterFilters from './PrinterFilters';
import PrinterExportMenu from './PrinterExportMenu';
import PrinterDialog from './PrinterDialog';
import PrinterImport from './PrinterImport';

/** The spreadsheet reader is loaded only when a file is chosen. */
async function readFile(file) {
  const { read, utils } = await import('xlsx');
  const workbook = read(await file.arrayBuffer(), { type: 'array' });
  return readPrinterSheets(workbook.SheetNames.map((name) => ({
    name, rows: utils.sheet_to_json(workbook.Sheets[name], { header: 1, defval: '', raw: false }),
  })));
}

const distinct = (values) => [...new Set(values.map((v) => String(v ?? '').trim()).filter(Boolean))].sort();

/**
 * Printers: name, serial no., colour or B&W, region, location and department. They are
 * not machines, so they appear in no device count, grade or Places bar.
 * `devices` only offers its locations and departments while typing.
 */
export function PrinterList({ store, devices, canRemove }) {
  const { printers, loading, error, reload, save, remove } = store;
  const [query, setQuery] = useState('');
  const [picked, setPicked] = useState({}); // { region, location, department, colour } narrowed to
  const [editing, setEditing] = useState(null); // { printer } while the dialog is open
  const [sheet, setSheet] = useState(null);
  const [reading, setReading] = useState(false);
  const [removing, setRemoving] = useState(null);
  const [problem, setProblem] = useState('');
  const fileRef = useRef(null);
  const { ask, dialog } = useConfirm();

  const shown = useMemo(() => searchPrinters(pickPrinters(printers, picked), query), [printers, picked, query]);
  const shared = useMemo(() => sharedSerials(printers), [printers]);
  const choices = useMemo(() => ({
    locations: distinct([...locationsIn(devices), ...printers.map((p) => p.location)]),
    departments: distinct([...devices, ...printers].map((d) => d.department)),
  }), [devices, printers]);

  const onFile = async (file) => {
    setReading(true);
    setProblem('');
    try {
      const { printers: incoming, problem: why } = await readFile(file);
      if (why) setProblem(`${file.name}: ${why}`);
      else setSheet({ fileName: file.name, incoming });
    } catch (failure) {
      setProblem(`Could not read ${file.name}: ${failure.message}`);
    } finally {
      setReading(false);
    }
  };

  const onRemove = async (printer) => {
    const sure = await ask({
      title: `Remove ${printer.name}?`,
      body: `${[printer.serial, printer.location, printer.department].filter(Boolean).join(', ')}. It goes to the recycle bin of the IT helpdesk site.`,
    });
    if (!sure) return;
    setRemoving(printer.id);
    setProblem('');
    try {
      await remove(printer);
    } catch (failure) {
      setProblem(failure.message);
    } finally {
      setRemoving(null);
    }
  };

  if (sheet) {
    return <PrinterImport {...sheet} saved={printers} onSave={save} onClose={() => setSheet(null)} />;
  }

  // Until the list has been read, a spreadsheet cannot be compared with it.
  const notReady = loading || Boolean(error);

  return (
    <>
      {error && <ErrorBanner message={error} onRetry={reload} />}
      {problem && <ErrorBanner message={problem} onRetry={() => setProblem('')} />}
      <Card className="rg-card dl-card">
        <div className="dl-search">
          <Search size={16} />
          <input type="search" value={query} placeholder="Search name, serial, location or department"
            aria-label="Search printers" onChange={(event) => setQuery(event.target.value)} />
        </div>
        {printers.length > 0 && <PrinterFilters printers={printers} picked={picked} onPick={setPicked} />}
        <div className="dl-filterbar">
          <strong className="dl-count">
            {plural(shown.length, 'printer')}{shown.length !== printers.length && <span> of {printers.length}</span>}
          </strong>
          {Object.keys(picked).length > 0 && (
            <button type="button" className="dl-clear" onClick={() => setPicked({})}>Show all</button>
          )}
          <span className="dl-spacer" />
          <PrinterExportMenu shown={shown} printers={printers} picked={picked} query={query} />
          <Button variant="secondary" size="sm" loading={reading} disabled={notReady} onClick={() => fileRef.current?.click()}>
            Add from spreadsheet
          </Button>
          <Button size="sm" icon={Plus} disabled={notReady} onClick={() => setEditing({ printer: null })}>Add printer</Button>
          <input ref={fileRef} type="file" accept=".xlsx,.xls" hidden aria-label="Printer spreadsheet"
            onChange={(event) => {
              const [file] = event.target.files ?? [];
              if (file) onFile(file);
              event.target.value = '';
            }} />
        </div>

        {shown.length === 0 ? (
          !error && (
            <EmptyState>
              {loading && 'Loading printers…'}
              {!loading && (printers.length ? 'No printer matches.' : 'No printers yet. Add one, or add them all from the rental spreadsheet.')}
            </EmptyState>
          )
        ) : (
          <table className="pr-table">
            <thead>
              <tr><th>Name</th><th>Serial no.</th><th>Prints</th><th>Region</th><th>Location</th><th>Department</th><th><span className="pr-hidden">Actions</span></th></tr>
            </thead>
            <tbody>
              {shown.map((printer) => (
                <tr key={printer.id}>
                  <td className="pr-name">{printer.name}</td>
                  <td data-label="Serial no.">
                    {printer.serial ? <span className="pr-serial">{printer.serial}</span> : <span className="pr-none">Not recorded</span>}
                    {sharesSerial(printer, shared) && <span className="pr-note">Same serial on another printer</span>}
                  </td>
                  <td data-label="Prints">
                    {printer.colour === MONO ? 'B&W only' : printer.colour || <span className="pr-none">Not recorded</span>}
                  </td>
                  <td data-label="Region">{regionOfPrinter(printer)}</td>
                  <td data-label="Location">{printer.location || <span className="pr-none">Not recorded</span>}</td>
                  <td data-label="Department">{printer.department || <span className="pr-none">Not recorded</span>}</td>
                  <td className="pr-actions">
                    <Button variant="secondary" size="sm" icon={Pencil} aria-label={`Edit ${printer.name} ${printer.serial}`}
                      onClick={() => setEditing({ printer })}>Edit</Button>
                    {canRemove && (
                      <Button variant="secondary" size="sm" icon={Trash2} loading={removing === printer.id}
                        aria-label={`Remove ${printer.name} ${printer.serial}`} onClick={() => onRemove(printer)}>Remove</Button>
                    )}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </Card>
      {editing && (
        <PrinterDialog printer={editing.printer} printers={printers} choices={choices} onSave={save} onClose={() => setEditing(null)} />
      )}
      {dialog}
    </>
  );
}

export default function PrintersView({ devices, canRemove }) {
  return <PrinterList store={usePrinters()} devices={devices} canRemove={canRemove} />;
}
