import { useEffect, useState } from 'react';
import Button from '../../../../components/ui/Button';
import Dialog from '../../../../components/ui/Dialog';
import QrShare from '../../../../components/QrShare';
import { ErrorBanner } from '../../../../components/ui/Surfaces';
import { QrCode } from '../../../../components/ui/Icons';
import { useConfirm } from '../../../../components/ui/useConfirm';
import { snapshotOptions } from '../../formOptions';
import { OPEN_FORM_PATH } from '../openForm';
import { readOpenForm, saveOpenForm } from '../../sharepoint/openForm';

const POSTER = { title: 'IT asset checklist', lead: 'Scan this code, fill in the form and sign it.' };

/**
 * The open form's QR and address. Opening this also hands the public form the
 * Entity and Department choices as HR's lists stand now, because the form
 * cannot read them itself. `directory` is null while those load, false if they
 * could not be read.
 */
export default function OpenFormDialog({ siteUrl, getToken, directory, onClose }) {
  const [form, setForm] = useState(null);
  const [error, setError] = useState('');
  const [saving, setSaving] = useState(false);
  const { ask, dialog } = useConfirm();
  const url = `${window.location.origin}${OPEN_FORM_PATH}`;

  useEffect(() => {
    if (directory === null) return undefined;
    let live = true;
    (async () => {
      try {
        const access = { siteUrl, token: (await getToken()).accessToken };
        const saved = await readOpenForm(access);
        if (live) setForm(saved);
        const options = snapshotOptions(directory);
        if (options && JSON.stringify(options) !== JSON.stringify(saved.options)) {
          const next = await saveOpenForm(access, { ...saved, options });
          if (live) setForm(next);
        }
      } catch (failure) {
        if (live) setError(`The form's Entity and Department choices could not be updated. ${failure.message}`);
      }
    })();
    return () => { live = false; };
  }, [siteUrl, getToken, directory]);

  const setPaused = async (paused) => {
    if (paused && !await ask({
      title: 'Pause the public form?',
      body: 'Anyone who opens the link or scans the QR code will be told the form is closed, until you resume it. Printed QR pages stay valid.',
      confirmLabel: 'Pause form',
    })) return;
    setSaving(true);
    setError('');
    try {
      const access = { siteUrl, token: (await getToken()).accessToken };
      setForm(await saveOpenForm(access, { ...await readOpenForm(access), paused }));
    } catch (failure) {
      setError(failure.message);
    } finally {
      setSaving(false);
    }
  };

  return (
    <>
      <Dialog title="Public checklist form" icon={QrCode} onClose={onClose} locked={saving || Boolean(dialog)}>
        <p className="ui-confirm-body">
          Anyone can fill in and sign this form without signing in. They see only the form and their own signed copy.
          Each one appears in Shared checklists, marked Public form.
        </p>
        {error && <ErrorBanner message={error} />}
        {form?.paused && <p className="ui-confirm-body" role="status"><strong>The form is paused.</strong> Nobody can fill it in until you resume it.</p>}
        <QrShare url={url} openUrl={`${url}?form=1`} alt="QR code for the public checklist form" poster={POSTER}>
          {form && (
            <Button variant="ghost" loading={saving} onClick={() => setPaused(!form.paused)}>
              {form.paused ? 'Resume form' : 'Pause form'}
            </Button>
          )}
        </QrShare>
        <div className="ui-confirm-actions"><Button variant="secondary" onClick={onClose} disabled={saving}>Close</Button></div>
      </Dialog>
      {dialog}
    </>
  );
}
