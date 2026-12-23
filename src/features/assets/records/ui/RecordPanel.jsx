import { useEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import Button from '../../../../components/ui/Button';
import { useConfirm } from '../../../../components/ui/useConfirm';
import { useSharePointImage } from '../../ui/useSharePointImage';
import { SHAREPOINT_SITE_URL } from '../../useAssets';
import { dayText, itemTexts } from '../recordModel';
import TypeBadge from './TypeBadge';

function Signature({ stored, label, empty }) {
  const { url, href, failed } = useSharePointImage(SHAREPOINT_SITE_URL, stored);
  return (
    <div>
      <div className="ior-label">{label}</div>
      <div className="ior-signature">
        {url && <img src={url} alt={label} />}
        {!url && failed && <a href={href} target="_blank" rel="noreferrer">Could not show it here. Open it in SharePoint</a>}
        {!url && !failed && (stored ? 'Loading the signature' : empty)}
      </div>
    </div>
  );
}

const Field = ({ label, children }) => (
  <div>
    <div className="ior-label">{label}</div>
    {children || 'None'}
  </div>
);

/** A record IT added by mistake can go again. It lands in the site's recycle bin. */
function RemoveAdded({ record, onRemove }) {
  const { ask, dialog } = useConfirm();
  const [working, setWorking] = useState(false);
  const [error, setError] = useState('');

  const remove = async () => {
    if (!await ask({
      title: 'Remove this OUT record?',
      body: `${record.name}, ${dayText(record.day)}. It goes to the recycle bin of the IT helpdesk site.`,
    })) return;
    setError('');
    setWorking(true);
    try {
      await onRemove(record);
    } catch (failure) {
      setError(failure.message);
      setWorking(false);
    }
  };

  return (
    <div>
      <Button variant="secondary" size="sm" loading={working} onClick={remove}>Remove this record</Button>
      {error && <p className="ior-note" role="alert">{error}</p>}
      {/* Out of the panel, which would otherwise hold it below the page's header. */}
      {dialog && createPortal(dialog, document.body)}
    </div>
  );
}

/** One record in full: beside the list, or a sheet from the bottom on a phone. */
export default function RecordPanel({ record, onClose, onRemove }) {
  const heading = useRef(null);

  useEffect(() => { heading.current?.focus(); }, [record.key]);
  useEffect(() => {
    const onKey = (event) => { if (event.key === 'Escape' && !document.querySelector('.ui-confirm')) onClose(); };
    document.addEventListener('keydown', onKey);
    return () => document.removeEventListener('keydown', onKey);
  }, [onClose]);

  return (
    <>
      <button type="button" className="ior-panel-back" aria-label="Close the record" tabIndex={-1} onClick={onClose} />
      <aside className="ior-panel" aria-label="Record">
        <div className="ior-panel-head">
          <div>
            <h2 ref={heading} tabIndex={-1}>{record.name}</h2>
            <div className="ior-sub">{dayText(record.day)}</div>
          </div>
          <Button variant="secondary" size="sm" onClick={onClose}>Close</Button>
        </div>
        <TypeBadge type={record.type} />
        {record.gone && <p className="ior-note">This record is no longer in the Power App. The copy is kept here.</p>}
        {record.edited && <p className="ior-note">{record.edited}</p>}
        <div className="ior-fields">
          <Field label="Employee no.">{record.employeeNo}</Field>
          <Field label="Entity">{record.entity}</Field>
          <Field label="Position">{record.position}</Field>
          {record.department && <Field label="Department">{record.department}</Field>}
          <Field label="Source">{record.source}</Field>
          <Field label="Items"><div className="ior-lines">{itemTexts(record).join('\n')}</div></Field>
          <Field label="Serial numbers">
            {record.serials.length > 0 && <div className="ior-lines ior-mono">{record.serials.join('\n')}</div>}
          </Field>
        </div>
        <Field label="Remarks">{record.remarks && <div className="ior-lines">{record.remarks}</div>}</Field>
        <Signature
          stored={record.signatureUrl}
          label="Signature"
          empty={record.signed ? 'Signed. The picture is not copied yet, Refresh will try again' : 'Not signed'}
        />
        {record.itSignatureUrl && <Signature stored={record.itSignatureUrl} label="IT's signature" empty="" />}
        {record.added && onRemove && <RemoveAdded key={record.key} record={record} onRemove={onRemove} />}
      </aside>
    </>
  );
}
