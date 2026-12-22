import { useEffect, useRef, useState } from 'react';
import Button from '../../../components/ui/Button';
import { ChevronDown, Download } from '../../../components/ui/Icons';
import { formatMYT } from '../../../utils/malaysiaTime';
import { ALL_COLUMNS } from '../columnSets';
import { buildDeviceExport, deviceCsv } from '../export/deviceExport';

function download(blob, name) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = name;
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

const machines = (n) => `${n} machine${n === 1 ? '' : 's'}`;

/**
 * Export the List, as Excel or CSV, in one of two scopes: what is in view (the
 * rows the filters keep, on every page, in the order and columns on screen) or
 * everything (every machine, spares and retired included, and every column).
 */
export default function DeviceExportMenu({ rows, columns, devices, filterNote }) {
  const [open, setOpen] = useState(false);
  const [working, setWorking] = useState(false);
  const [error, setError] = useState('');
  const wrapRef = useRef(null);

  useEffect(() => {
    if (!open) return undefined;
    const onPointer = (event) => { if (wrapRef.current && !wrapRef.current.contains(event.target)) setOpen(false); };
    const onKey = (event) => {
      if (event.key !== 'Escape') return;
      setOpen(false);
      wrapRef.current?.querySelector('button')?.focus();
    };
    document.addEventListener('pointerdown', onPointer);
    document.addEventListener('keydown', onKey);
    return () => {
      document.removeEventListener('pointerdown', onPointer);
      document.removeEventListener('keydown', onKey);
    };
  }, [open]);

  const scopes = [
    {
      id: 'view',
      label: 'What the list shows now',
      detail: `${machines(rows.length)} on all pages, ${columns.length} columns`,
      rows,
      columns,
      note: filterNote,
      title: 'Device list, as viewed',
    },
    {
      id: 'all',
      label: 'Everything',
      detail: `${machines(devices.length)} including spare and retired, all ${ALL_COLUMNS.length} columns`,
      rows: devices,
      columns: ALL_COLUMNS,
      note: 'every machine, every column',
      title: 'Device list, everything',
    },
  ];

  const run = async (scope, format) => {
    setOpen(false);
    setError('');
    setWorking(true);
    try {
      const exported = buildDeviceExport(scope.rows, scope.columns, { title: scope.title, note: scope.note });
      const day = formatMYT(exported.madeOn.getTime(), 'date').split('/').reverse().join('-');
      const name = `${scope.title} ${day}`;
      if (format === 'xlsx') {
        const { deviceWorkbook } = await import('../export/deviceWorkbook');
        download(await deviceWorkbook(exported), `${name}.xlsx`);
      } else {
        download(new Blob([deviceCsv(exported)], { type: 'text/csv;charset=utf-8' }), `${name}.csv`);
      }
    } catch (failure) {
      setError(`The file could not be made: ${failure.message}`);
    } finally {
      setWorking(false);
    }
  };

  return (
    <div className="pl-export" ref={wrapRef}>
      <Button variant="secondary" size="sm" icon={working ? undefined : Download} loading={working}
        disabled={devices.length === 0} aria-expanded={open} onClick={() => setOpen((o) => !o)}>
        Export <ChevronDown size={14} />
      </Button>
      {open && (
        <div className="pl-export-menu dx-menu" role="group" aria-label="Export">
          {scopes.map((scope) => (
            <div className="dx-scope" key={scope.id} role="group" aria-label={scope.label}>
              <strong>{scope.label}</strong>
              <span>{scope.detail}</span>
              <div className="dx-formats">
                <Button variant="secondary" size="sm" disabled={scope.rows.length === 0} onClick={() => run(scope, 'xlsx')}>
                  Excel (.xlsx)
                </Button>
                <Button variant="secondary" size="sm" disabled={scope.rows.length === 0} onClick={() => run(scope, 'csv')}>
                  CSV
                </Button>
              </div>
            </div>
          ))}
        </div>
      )}
      {error && <p className="pl-note pl-note-warn" role="alert">{error}</p>}
    </div>
  );
}
