import { useEffect, useRef, useState } from 'react';
import Button from '../../../components/ui/Button';
import { ChevronDown, Download } from '../../../components/ui/Icons';
import { formatMYT } from '../../../utils/malaysiaTime';
import { deviceCsv } from '../export/deviceExport';

function download(blob, name) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = name;
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/**
 * The Export button and its menu: each scope offered as Excel or CSV.
 *
 * A scope is `{ id, label, detail, empty, title, build }`, where `build(format)`
 * returns (or promises) the rows, or null when the person cancelled, in the shape `deviceWorkbook` and `deviceCsv` read. It is
 * called only when somebody picks a format. Shared with the In / Out records.
 */
export default function ExportMenu({ scopes, disabled = false, footnote = '' }) {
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

  const run = async (scope, format) => {
    setOpen(false);
    setError('');
    setWorking(true);
    try {
      const exported = await scope.build(format);
      if (!exported) return;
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
        disabled={disabled} aria-expanded={open} onClick={() => setOpen((o) => !o)}>
        Export <ChevronDown size={14} />
      </Button>
      {open && (
        <div className="pl-export-menu dx-menu" role="group" aria-label="Export">
          {scopes.map((scope) => (
            <div className="dx-scope" key={scope.id} role="group" aria-label={scope.label}>
              <strong>{scope.label}</strong>
              <span>{scope.detail}</span>
              <div className="dx-formats">
                <Button variant="secondary" size="sm" disabled={scope.empty} onClick={() => run(scope, 'xlsx')}>
                  Excel (.xlsx)
                </Button>
                <Button variant="secondary" size="sm" disabled={scope.empty} onClick={() => run(scope, 'csv')}>
                  CSV
                </Button>
              </div>
            </div>
          ))}
          {footnote && <span className="dx-foot">{footnote}</span>}
        </div>
      )}
      {error && <p className="pl-note pl-note-warn" role="alert">{error}</p>}
    </div>
  );
}
