import { useEffect, useState } from 'react';
import { useNavigate } from 'react-router-dom';
import AppShell from '../components/AppShell';
import Button from '../components/ui/Button';
import { Card, ErrorBanner } from '../components/ui/Surfaces';
import { Check, AlertTriangle, Link2, ClipboardList, QrCode } from '../components/ui/Icons';
import { MODE_ICONS } from '../components/checklist/modeIcons';
import Field from '../components/form/Field';
import { RadioCards } from '../components/form/Choices';
import ChecklistFields from '../components/checklist/ChecklistFields';
import ChecklistSignature from '../components/checklist/ChecklistSignature';
import ChecklistAcknowledgement from '../components/checklist/ChecklistAcknowledgement';
import Wizard from '../components/form/Wizard';
import { useSharePointToken } from '../hooks/useRequests';
import {
  FORM_MODES, CHECKLIST_STEPS, emptyChecklist, modeLabel, needsAcknowledgement,
} from '../features/forms/checklistForm';
import { validateChecklist, hasErrors } from '../features/forms/validate';
import { submitChecklist } from '../features/forms/sharepoint/submitChecklist';
import { useOrgDirectory } from '../hooks/useOrgDirectory';
import { snapshotOptions, withEntity } from '../features/forms/formOptions';
import OpenFormDialog from '../features/forms/links/ui/OpenFormDialog';

const SHAREPOINT_SITE_URL =
  import.meta.env.VITE_SHAREPOINT_SITE_URL || 'https://pmwgroupcom.sharepoint.com/sites/IThelpdesk';

/**
 * The asset checklist — an employee's signed record of what they received or
 * handed back.
 *
 * Rebuilt from the IT ASSET TRACKING FORM supplied as the reference, and
 * rebuilt WITHOUT SurveyJS: the engine styled itself so the page never looked
 * like the rest of the portal, and making it behave had needed a signature
 * button injected as raw HTML and wired up through `getElementById`.
 *
 * Which fields each mode shows, and what counts as complete, live in
 * `features/forms/` and are tested there. This file only draws them.
 */

const PHASE_LABEL = {
  provisioning: 'Preparing SharePoint',
  signature: 'Saving your signature',
  saving: 'Saving the checklist',
};

export default function AssetChecklistPage() {
  const navigate = useNavigate();
  const getToken = useSharePointToken();
  // HR's company and department lists, as the Entity and Department choices.
  // Null until they arrive, and null if they cannot be read — then the form
  // offers the built-in entities and a typed department rather than refusing
  // to open.
  const directory = useOrgDirectory();
  const options = snapshotOptions(directory);

  const [values, setValues] = useState(emptyChecklist);
  const [step, setStep] = useState(0);
  const [errors, setErrors] = useState({});
  const [phase, setPhase] = useState(null);
  const [failure, setFailure] = useState('');
  const [done, setDone] = useState(false);
  const [sharing, setSharing] = useState(false);

  useEffect(() => {
    document.title = 'PMW IT — Asset checklist';
  }, []);

  /**
   * Errors are recomputed as soon as one is showing, so a field stops being
   * marked the moment it is fixed — rather than staying red until the next
   * time Submit is pressed.
   */
  const update = (field) => (value) => {
    const next = field === 'entity'
      ? withEntity(values, value, options)
      : { ...values, [field]: value };

    setValues(next);
    if (hasErrors(errors)) {
      setErrors(validateChecklist(next, { step }));
    }
  };

  const next = () => {
    const found = validateChecklist(values, { step });
    setErrors(found);
    if (hasErrors(found)) return;
    setStep(step + 1);
    setErrors({});
  };

  const submit = async () => {
    const found = validateChecklist(values);
    setErrors(found);
    if (hasErrors(found)) return;

    if (!navigator.onLine) {
      setFailure('You are offline. Your answers are still here — try again once you have a connection.');
      return;
    }

    setFailure('');
    try {
      const tokenRes = await getToken();
      await submitChecklist({
        siteUrl: SHAREPOINT_SITE_URL,
        token: tokenRes.accessToken,
        values,
        entities: (options?.entities ?? []).map((option) => option.value),
        onProgress: setPhase,
      });
      setDone(true);
    } catch (thrown) {
      // Never cleared on failure: retyping a whole checklist because the
      // network blinked is the worst thing a form can do to somebody.
      setFailure(thrown.message || 'The checklist could not be submitted');
    } finally {
      setPhase(null);
    }
  };

  const startAgain = () => {
    setValues(emptyChecklist());
    setStep(0);
    setErrors({});
    setDone(false);
    setFailure('');
  };

  if (done) {
    return (
      <AppShell title="Asset checklist" subtitle="Signed and saved">
        <Card className="ff-done">
          <Check size={28} />
          <h2>Thank you — that is recorded</h2>
          <p>
            Your {modeLabel(values.formMode)} checklist has been saved, with your
            signature against it.
          </p>
          <Button onClick={startAgain}>Fill in another</Button>
        </Card>
      </AppShell>
    );
  }

  return (
    <AppShell
      title="IT asset tracking form"
      actions={(
        <>
          <Button variant="ghost" icon={QrCode} onClick={() => setSharing(true)}>
            Show form QR
          </Button>
          <Button variant="ghost" icon={ClipboardList} onClick={() => navigate('/asset-checklist/links')}>
            Shared checklists
          </Button>
          <Button variant="ghost" icon={Link2} onClick={() => navigate('/asset-checklist/share')}>
            Share as a link
          </Button>
        </>
      )}
      subtitle={step === 0
        ? 'What is this checklist for?'
        : `${modeLabel(values.formMode)} — your details and what you are signing for`}
    >
      {sharing && (
        <OpenFormDialog
          siteUrl={SHAREPOINT_SITE_URL}
          getToken={getToken}
          directory={directory}
          onClose={() => setSharing(false)}
        />
      )}

      {failure && <ErrorBanner message={failure} onRetry={submit} />}

      {phase && (
        <Card className="ff-progress">
          <span className="spinner" />
          <span>{PHASE_LABEL[phase] ?? 'Working'}…</span>
        </Card>
      )}

      <Card className="ff-panel">
        <Wizard
          steps={CHECKLIST_STEPS}
          current={step}
          onBack={() => setStep(step - 1)}
          onNext={next}
          onSubmit={submit}
          submitting={Boolean(phase)}
        >
          {step === 0 && (
            <Field
              label="Form Type"
              required
              error={errors.formMode}
              help="Pick the one this checklist is for."
            >
              <RadioCards
                name="formMode"
                value={values.formMode}
                onChange={update('formMode')}
                options={FORM_MODES}
                icons={MODE_ICONS}
                error={errors.formMode}
              />
            </Field>
          )}

          {step === 1 && (
            <>
              <ChecklistFields
                values={values}
                errors={errors}
                update={update}
                options={options}
              />

              {needsAcknowledgement(values.formMode) && (
                <ChecklistAcknowledgement
                  formMode={values.formMode}
                  value={values.acknowledged}
                  onChange={update('acknowledged')}
                  error={errors.acknowledged}
                />
              )}

              <ChecklistSignature
                value={values.signature}
                onChange={update('signature')}
                error={errors.signature}
              />

              {hasErrors(errors) && (
                <p className="ff-summary" role="alert">
                  <AlertTriangle size={14} />
                  Some answers are still needed — they are marked above.
                </p>
              )}
            </>
          )}
        </Wizard>
      </Card>

    </AppShell>
  );
}
