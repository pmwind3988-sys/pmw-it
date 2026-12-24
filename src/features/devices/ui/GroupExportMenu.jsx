import { useEffect, useRef, useState } from 'react';
import { flushSync } from 'react-dom';
import Button from '../../../components/ui/Button';
import { ChevronDown, Download } from '../../../components/ui/Icons';
import GroupsPrint from './GroupsPrint';
import { buildGroupExport, piecesCsv } from '../export/groupExport';

const stamp = () => new Date().toISOString().slice(0, 10);

function download(blob, name) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = name;
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/**
 * Export the Groups view: an Excel workbook (real tables, sized columns,
 * wrapped text, frozen header, totals), the pieces as CSV, or a printable
 * report for "Save as PDF". Every one is built from the same rows
 * (export/groupExport.js), so the three cannot disagree with each other.
 */
export default function GroupExportMenu({ devices, groups, estimates }) {
  const [open, setOpen] = useState(false);
  const [working, setWorking] = useState(false);
  const [error, setError] = useState('');
  const [printing, setPrinting] = useState(null);
  const wrapRef = useRef(null);

  useEffect(() => {
    if (!open) return undefined;
    const onPointer = (event) => { if (wrapRef.current && !wrapRef.current.contains(event.target)) setOpen(false); };
    const onKey = (event) => { if (event.key === 'Escape') setOpen(false); };
    document.addEventListener('pointerdown', onPointer);
    document.addEventListener('keydown', onKey);
    return () => {
      document.removeEventListener('pointerdown', onPointer);
      document.removeEventListener('keydown', onKey);
    };
  }, [open]);

  const build = () => buildGroupExport(devices, groups, estimates);

  const excel = async () => {
    setOpen(false);
    setWorking(true);
    setError('');
    try {
      const { groupWorkbook } = await import('../export/groupWorkbook');
      download(await groupWorkbook(build()), `Places by group ${stamp()}.xlsx`);
    } catch (failure) {
      setError(`The Excel file could not be made: ${failure.message}`);
    } finally {
      setWorking(false);
    }
  };

  const csv = () => {
    setOpen(false);
    download(new Blob([piecesCsv(build())], { type: 'text/csv;charset=utf-8' }), `Places by group ${stamp()}.csv`);
  };

  const pdf = () => {
    setOpen(false);
    // The report is drawn first, then the print dialog opens on it; "Save as PDF" is in that dialog.
    flushSync(() => setPrinting(build()));
    document.body.classList.add('pl-printing');
    // Taken down when printing ends: on a phone `print()` returns before it has started.
    window.addEventListener('afterprint', () => {
      document.body.classList.remove('pl-printing');
      setPrinting(null);
    }, { once: true });
    window.print();
  };

  return (
    <div className="pl-export" ref={wrapRef}>
      <Button variant="secondary" size="sm" icon={working ? undefined : Download} loading={working}
        aria-haspopup="menu" aria-expanded={open} onClick={() => setOpen((o) => !o)}>
        Export <ChevronDown size={14} />
      </Button>
      {open && (
        <div className="pl-export-menu" role="menu" aria-label="Export">
          <button type="button" role="menuitem" className="la-item" onClick={excel}>
            <strong>Excel (.xlsx)</strong>
            <span>Summary, pieces, machines and estimates as Excel tables</span>
          </button>
          <button type="button" role="menuitem" className="la-item" onClick={csv}>
            <strong>CSV</strong>
            <span>Each group&apos;s pieces, one line each</span>
          </button>
          <button type="button" role="menuitem" className="la-item" onClick={pdf}>
            <strong>PDF (print)</strong>
            <span>A report to print or Save as PDF</span>
          </button>
        </div>
      )}
      {error && <p className="pl-note pl-note-warn" role="alert">{error}</p>}
      {printing && <GroupsPrint exported={printing} />}
    </div>
  );
}
