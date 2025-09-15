import * as React from 'react';
import { useMemo, useState, useEffect } from 'react';
import styles from './CapaForm.module.scss';
import { ICapaFormProps } from './ICapaFormProps';

import { SPFI } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/folders';
import '@pnp/sp/files';
import '@pnp/sp/sputilities';     // sp.utility.sendEmail
import '@pnp/sp/site-users/web';  // sp.web.currentUser()

type YesNoEmpty = '' | 'Yes' | 'No';

export interface FormState {
  shortDescription: string;            // *
  requestorName: string;               // *
  requestorFunction: string;           // *
  impactedFunction?: string;

  capaSource: string;                  // *
  sourceDetails?: string;              // shown conditionally

  capaTrigger: string;                 // *
  triggerOther?: string;               // shown conditionally

  detailedDescription: string;         // *
  initialContainment: string;          // *
  initialCorrections: string;          // *
  initialCommunications: string;       // *

  isProductAffected: YesNoEmpty;       // * (now starts empty)
  productsImpacted?: string;           // * only when Yes
  initialRiskAssessment?: string;
}

/** ---- Dropdown options ---- */
const SOURCE_OPTIONS = [
  'Audit - External',
  'Audit – Internal',
  'C&R',
  'Complaints / Adverse Events',
  'Design/Defect Management',
  'Distribution/Warehouse/Shipping',
  'Documentation',
  'Equipment Issues (Non-product)',
  'Inspection Issues',
  'Internal communication',
  'Management Review',
  'Manufacturing',
  'Quality Data Monitoring and Trending',
  'Servicing',
  'Supplier Management',
  'Other',
];

const TRIGGER_OPTIONS = [
  'Safety issue',
  'Violation of an applicable regulation',
  'Nonconformity results in a "Correction and Removal"',
  'Management Request',
  'KPI Trigger',
  'Process Specific Trigger',
  'Other',
];

/** Visibility/requirement meta for Source Details */
const SOURCE_DETAILS_OPTIONAL_SET = new Set<string>([
  'Audit - External',
  'Audit – Internal',
  'C&R',
  'Complaints / Adverse Events',
  'Design/Defect Management',
]);

const getSourceDetailsMeta = (src: string) => {
  if (!src) return { visible: false, required: false, placeholder: 'Details (optional)' };
  if (src === 'Other') {
    return { visible: true, required: true, placeholder: 'Provide details (mandatory)' };
  }
  if (SOURCE_DETAILS_OPTIONAL_SET.has(src)) {
    const placeholder =
      src === 'Audit - External' || src === 'Audit – Internal'
        ? 'Provide audit/finding details (optional)'
        : src === 'C&R'
        ? 'Provide C&R / FCO details (optional)'
        : src === 'Complaints / Adverse Events'
        ? 'Provide complaint details (optional)'
        : 'Provide defect details (optional)';
    return { visible: true, required: false, placeholder };
  }
  return { visible: false, required: false, placeholder: 'Details (optional)' };
};

/** Trigger details visibility/requirement */
const getTriggerDetailsMeta = (trig: string) => {
  if (!trig) return { visible: false, required: false, placeholder: 'Details (optional)' };
  if (trig === 'KPI Trigger') {
    return { visible: true, required: true, placeholder: 'Provide details of KPI' };
  }
  if (trig === 'Process Specific Trigger') {
    return { visible: true, required: true, placeholder: 'Provide details of process' };
  }
  if (trig === 'Other') {
    return { visible: true, required: true, placeholder: 'Provide details of trigger' };
  }
  return { visible: false, required: false, placeholder: 'Details (optional)' };
};

const SUCCESS_DISPLAY_MS = 6000;

const CapaForm: React.FC<ICapaFormProps> = ({ sp, toEmail }) => {
  const [form, setForm] = useState<FormState>({
    shortDescription: '',
    requestorName: '',
    requestorFunction: '',
    impactedFunction: '',

    capaSource: '',          // force user selection
    sourceDetails: '',

    capaTrigger: '',         // force user selection
    triggerOther: '',

    detailedDescription: '',
    initialContainment: '',
    initialCorrections: '',
    initialCommunications: '',

    isProductAffected: '',   // force user selection
    productsImpacted: '',
    initialRiskAssessment: '',
  });

  const [files, setFiles] = useState<FileList | null>(null);
  const [submitting, setSubmitting] = useState(false);
  const [success, setSuccess] = useState<string | null>(null);
  const [showSuccess, setShowSuccess] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const [touched, setTouched] = useState<{ [K in keyof FormState]?: boolean }>({});
  const [triedSubmit, setTriedSubmit] = useState(false);

  const markTouched = (k: keyof FormState) => setTouched(prev => ({ ...prev, [k]: true }));

  const onChange =
    (key: keyof FormState) =>
    (e: React.ChangeEvent<HTMLInputElement | HTMLTextAreaElement | HTMLSelectElement>) => {
      setForm(prev => ({ ...prev, [key]: e.target.value as any }));
      markTouched(key);
    };

  const onBlur = (key: keyof FormState) => () => markTouched(key);

  /** Conditional meta */
  const sourceMeta = getSourceDetailsMeta(form.capaSource);
  const triggerMeta = getTriggerDetailsMeta(form.capaTrigger);

  /** Field-level validity */
  const invalid = {
    shortDescription: !form.shortDescription.trim(),
    requestorName: !form.requestorName.trim(),
    requestorFunction: !form.requestorFunction.trim(),

    capaSource: !form.capaSource.trim(),
    sourceDetails: sourceMeta.visible && sourceMeta.required && !form.sourceDetails?.trim(),

    capaTrigger: !form.capaTrigger.trim(),
    triggerOther: triggerMeta.visible && triggerMeta.required && !form.triggerOther?.trim(),

    detailedDescription: !form.detailedDescription.trim(),
    initialContainment: !form.initialContainment.trim(),
    initialCorrections: !form.initialCorrections.trim(),
    initialCommunications: !form.initialCommunications.trim(),

    isProductAffected: !form.isProductAffected, // '' invalid
    productsImpacted: form.isProductAffected === 'Yes' && !form.productsImpacted?.trim(),
  };

  const showError = (k: keyof typeof invalid) =>
    invalid[k] && (touched[k as keyof FormState] || triedSubmit);

  const inputClass = (k: keyof typeof invalid, base: string) =>
    `${base} ${showError(k) ? styles.invalid : ''}`;

  const canSubmit = useMemo(() => Object.values(invalid).every(v => !v), [invalid]);

  /** Prefill requestor name from current user (optional) */
  useEffect(() => {
    (async () => {
      try {
        const cu = await sp.web.currentUser();
        if (cu?.Title && !form.requestorName) {
          setForm(prev => ({ ...prev, requestorName: cu.Title }));
        }
      } catch { /* ignore */ }
    })();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  /** Upload files and return absolute links */
  const uploadFilesAndGetLinks = async (): Promise<string[]> => {
    if (!files || files.length === 0) return [];
    const now = new Date();
    const stamp = now.toISOString().replace(/[:.]/g, '-');
    const basePath = 'Shared Documents/CapaForm';
    const folderPath = `${basePath}/${stamp}`;

    const web = sp.web;
    await web.folders.addUsingPath(basePath).catch(() => {});
    await web.folders.addUsingPath(folderPath).catch(() => {});
    const folder = web.getFolderByServerRelativePath(folderPath);

    const links: string[] = [];
    for (let i = 0; i < files.length; i++) {
      const f = files.item(i)!;
      const addRes = await folder.files.addUsingPath(f.name, f, { Overwrite: true });
      const info = await addRes.file.select('ServerRelativeUrl')();
      links.push(`${window.location.origin}${info.ServerRelativeUrl}`);
    }
    return links;
  };

  const buildHtmlBody = (attachmentLinks: string[], currentUser: any) => {
    const val = (v?: string) => (v && v.trim() ? v.trim() : '—');

    const rows: [string, string][] = [
      ['Submitted by', `${currentUser.Title} (${currentUser.Email})`],
      ['Short Description', val(form.shortDescription)],
      ['Requestor name', val(form.requestorName)],
      ['Requestor function', val(form.requestorFunction)],
      ['Impacted function', val(form.impactedFunction)],
      ['CAPA Source',
        sourceMeta.visible
          ? (sourceMeta.required
              ? `Other – ${val(form.sourceDetails)}`
              : `${form.capaSource}${form.sourceDetails?.trim() ? ` – ${val(form.sourceDetails)}` : ''}`)
          : form.capaSource
      ],
      ['CAPA Trigger',
        triggerMeta.visible
          ? `${form.capaTrigger} – ${val(form.triggerOther)}`
          : form.capaTrigger
      ],
      ['CAPA Request detailed description', val(form.detailedDescription).replace(/\n/g, '<br/>')],
      ['Initial containment actions taken', val(form.initialContainment).replace(/\n/g, '<br/>')],
      ['Initial corrections taken', val(form.initialCorrections).replace(/\n/g, '<br/>')],
      ['Initial communications done', val(form.initialCommunications).replace(/\n/g, '<br/>')],
      ['Is Product Affected?', form.isProductAffected || '—'],
      ['Products impacted', form.isProductAffected === 'Yes' ? val(form.productsImpacted).replace(/\n/g, '<br/>') : '—'],
      ['Initial Risk Assessment', val(form.initialRiskAssessment).replace(/\n/g, '<br/>')],
    ];

    const rowsHtml = rows
      .map(([k, v]) =>
        `<tr><td style="padding:6px 10px;border:1px solid #eaeaea;"><b>${k}</b></td><td style="padding:6px 10px;border:1px solid #eaeaea;">${v}</td></tr>`
      )
      .join('');

    const attachHtml =
      attachmentLinks.length > 0
        ? `<h3 style="margin:12px 0 6px">Attachments</h3>
           <ul style="margin:0;padding-left:18px;">${attachmentLinks
             .map(a => `<li><a href="${a}">${decodeURIComponent(a.split('/').pop() || 'file')}</a></li>`)
             .join('')}</ul>`
        : '';

    return `
      <div style="font-family:Segoe UI,Arial,sans-serif">
        <h2 style="margin:0 0 8px 0;">New CAPA Request</h2>
        <table cellspacing="0" cellpadding="0" style="border-collapse:collapse">${rowsHtml}</table>
        ${attachHtml}
        <p style="color:#777;margin-top:10px;">Sent from CapaForm (SPFx)</p>
      </div>
    `;
  };

  const submit = async () => {
    setTriedSubmit(true);
    setSuccess(null);
    setError(null);

    if (!canSubmit) return;

    setSubmitting(true);
    try {
      const currentUser = await sp.web.currentUser();
      const links = await uploadFilesAndGetLinks();
      const subject = `CAPA: ${form.shortDescription} | Affected: ${form.isProductAffected || 'N/A'}`;
      const body = buildHtmlBody(links, currentUser);

      await (sp as unknown as SPFI & { utility: any }).utility.sendEmail({
        To: [toEmail],
        Subject: subject,
        Body: body,
        AdditionalHeaders: {
          'content-type': 'text/html',
          'Reply-To': currentUser.Email,
        },
      });

      setSuccess('Your CAPA request was sent successfully.');
      setShowSuccess(true);

      // reset for next use
      setForm({
        shortDescription: '',
        requestorName: '',
        requestorFunction: '',
        impactedFunction: '',
        capaSource: '',
        sourceDetails: '',
        capaTrigger: '',
        triggerOther: '',
        detailedDescription: '',
        initialContainment: '',
        initialCorrections: '',
        initialCommunications: '',
        isProductAffected: '',
        productsImpacted: '',
        initialRiskAssessment: '',
      });
      setFiles(null);
      setTouched({});
      setTriedSubmit(false);

      window.setTimeout(() => {
        setShowSuccess(false);
        setSuccess(null);
      }, SUCCESS_DISPLAY_MS);
    } catch (e: any) {
      setError(e?.message || 'Failed to submit CAPA.');
    } finally {
      setSubmitting(false);
    }
  };

  /** Success screen replaces the form after submit */
  if (showSuccess) {
    return (
      <div className={styles.successView}>
        <div className={styles.successIcon} aria-hidden>✅</div>
        <h2 className={styles.successTitle}>CAPA submitted</h2>
        <p className={styles.successText}>{success || 'Your CAPA request was sent successfully.'}</p>
        <div className={styles.actions} style={{ marginTop: 12 }}>
          <button
            className={`${styles.btn} ${styles.primary}`}
            onClick={() => { setShowSuccess(false); setSuccess(null); }}
          >
            Submit another
          </button>
        </div>
      </div>
    );
  }

  return (
    <div className={styles.root}>
      <div className={styles.formContainer}>
        {/* LEFT COLUMN - Single-line fields */}
        <div className={styles.leftColumn}>
          {/* Short Description */}
          <div className={styles.row}>
            <label className={styles.label}>Short Description *</label>
            <input
              className={inputClass('shortDescription', styles.input)}
              value={form.shortDescription}
              onChange={onChange('shortDescription')}
              onBlur={onBlur('shortDescription')}
              placeholder="Headline of the issue"
              required
            />
            {showError('shortDescription') && <span className={styles.error}>Short Description is required</span>}
          </div>

        {/* Requestor */}
        <div className={styles.row}>
          <label className={styles.label}>Requestor name *</label>
          <input
            className={inputClass('requestorName', styles.input)}
            value={form.requestorName}
            onChange={onChange('requestorName')}
            onBlur={onBlur('requestorName')}
            placeholder="Your name"
            required
          />
          {showError('requestorName') && <span className={styles.error}>Requestor name is required</span>}
        </div>

        <div className={styles.row}>
          <label className={styles.label}>Requestor function *</label>
          <input
            className={inputClass('requestorFunction', styles.input)}
            value={form.requestorFunction}
            onChange={onChange('requestorFunction')}
            onBlur={onBlur('requestorFunction')}
            placeholder="Function/organization reporting the issue"
            required
          />
          {showError('requestorFunction') && <span className={styles.error}>Requestor function is required</span>}
        </div>

        <div className={styles.row}>
          <label className={styles.label}>Impacted function (optional)</label>
          <input
            className={styles.input}
            value={form.impactedFunction}
            onChange={onChange('impactedFunction')}
            onBlur={onBlur('impactedFunction')}
            placeholder="Function/organization impacted by the issue"
          />
        </div>

        {/* CAPA Source */}
        <div className={styles.row}>
          <label className={styles.label}>CAPA Source *</label>
          <select
            className={inputClass('capaSource', styles.select)}
            value={form.capaSource}
            onChange={onChange('capaSource')}
            onBlur={onBlur('capaSource')}
            required
          >
            <option value="" disabled>-- Select CAPA Source --</option>
            {SOURCE_OPTIONS.map(o => (
              <option key={o} value={o}>{o}</option>
            ))}
          </select>
          {showError('capaSource') && <span className={styles.error}>CAPA Source is required</span>}
        </div>

        {/* Source details: render only when visible */}
        {(() => {
          const visible = getSourceDetailsMeta(form.capaSource).visible;
          return visible ? (
            <div className={styles.row}>
              <label className={styles.label}>
                {getSourceDetailsMeta(form.capaSource).required ? 'Source details *' : 'Source details (optional)'}
              </label>
              <input
                className={inputClass('sourceDetails', styles.input)}
                value={form.sourceDetails}
                onChange={onChange('sourceDetails')}
                onBlur={onBlur('sourceDetails')}
                placeholder={getSourceDetailsMeta(form.capaSource).placeholder}
                required={getSourceDetailsMeta(form.capaSource).required}
              />
              {showError('sourceDetails') && (
                <span className={styles.error}>Details are required for “Other”</span>
              )}
            </div>
          ) : null;
        })()}

        {/* CAPA Trigger */}
        <div className={styles.row}>
          <label className={styles.label}>CAPA Trigger *</label>
          <select
            className={inputClass('capaTrigger', styles.select)}
            value={form.capaTrigger}
            onChange={onChange('capaTrigger')}
            onBlur={onBlur('capaTrigger')}
            required
          >
            <option value="" disabled>-- Select CAPA Trigger --</option>
            {TRIGGER_OPTIONS.map(o => (
              <option key={o} value={o}>{o}</option>
            ))}
          </select>
          {showError('capaTrigger') && <span className={styles.error}>CAPA Trigger is required</span>}
        </div>

        {/* Trigger details: only when visible */}
        {(() => {
          const meta = getTriggerDetailsMeta(form.capaTrigger);
          return meta.visible ? (
            <div className={styles.row}>
              <label className={styles.label}>
                {meta.required ? 'Trigger details *' : 'Trigger details (optional)'}
              </label>
              <input
                className={inputClass('triggerOther', styles.input)}
                value={form.triggerOther}
                onChange={onChange('triggerOther')}
                onBlur={onBlur('triggerOther')}
                placeholder={meta.placeholder}
                required={meta.required}
              />
              {showError('triggerOther') && (
                <span className={styles.error}>
                  {meta.placeholder.replace('Provide', 'Please provide')}
                </span>
              )}
            </div>
          ) : null;
        })()}

          {/* Product & risk */}
          <div className={styles.row}>
            <label className={styles.label}>Is Product Affected? *</label>
            <select
              className={inputClass('isProductAffected', styles.select)}
              value={form.isProductAffected}
              onChange={onChange('isProductAffected')}
              onBlur={onBlur('isProductAffected')}
              required
            >
              <option value="" disabled>-- Select Yes/No --</option>
              <option value="Yes">Yes</option>
              <option value="No">No</option>
            </select>
            {showError('isProductAffected') && <span className={styles.error}>Please select Yes/No</span>}
          </div>

          {/* Attachments */}
          <div className={styles.row}>
            <label className={styles.label}>Attachments (optional)</label>
            <input className={styles.input} type="file" multiple onChange={(e) => setFiles(e.target.files)} />
          </div>
        </div>

        {/* RIGHT COLUMN - Multi-line fields */}
        <div className={styles.rightColumn}>
          {/* Long text sections */}
          <div className={styles.row}>
            <label className={styles.label}>CAPA Request detailed description *</label>
          <textarea
            className={inputClass('detailedDescription', styles.textarea)}
            rows={6}
            value={form.detailedDescription}
            onChange={onChange('detailedDescription')}
            onBlur={onBlur('detailedDescription')}
            placeholder="Include answers to Who/When/Where/How/Why"
            required
          />
          {showError('detailedDescription') && <span className={styles.error}>Detailed description is required</span>}
        </div>

        <div className={styles.row}>
          <label className={styles.label}>Initial containment actions taken *</label>
          <textarea
            className={inputClass('initialContainment', styles.textarea)}
            rows={4}
            value={form.initialContainment}
            onChange={onChange('initialContainment')}
            onBlur={onBlur('initialContainment')}
            placeholder="What immediate actions were taken? (Use 'None' if not applicable)"
            required
          />
          {showError('initialContainment') && <span className={styles.error}>Initial containment is required</span>}
        </div>

        <div className={styles.row}>
          <label className={styles.label}>Initial corrections taken *</label>
          <textarea
            className={inputClass('initialCorrections', styles.textarea)}
            rows={4}
            value={form.initialCorrections}
            onChange={onChange('initialCorrections')}
            onBlur={onBlur('initialCorrections')}
            placeholder="Corrections done so far (Use 'None' if not applicable)"
            required
          />
          {showError('initialCorrections') && <span className={styles.error}>Initial corrections are required</span>}
        </div>

        <div className={styles.row}>
          <label className={styles.label}>Initial communications done *</label>
          <textarea
            className={inputClass('initialCommunications', styles.textarea)}
            rows={4}
            value={form.initialCommunications}
            onChange={onChange('initialCommunications')}
            onBlur={onBlur('initialCommunications')}
            placeholder="Who was informed and how? (Use 'None' if not applicable)"
            required
          />
          {showError('initialCommunications') && <span className={styles.error}>Initial communications are required</span>}
        </div>

        {/* Products impacted: only when Yes */}
        {form.isProductAffected === 'Yes' && (
          <div className={styles.row}>
            <label className={styles.label}>Products impacted *</label>
            <textarea
              className={inputClass('productsImpacted', styles.textarea)}
              rows={3}
              value={form.productsImpacted}
              onChange={onChange('productsImpacted')}
              onBlur={onBlur('productsImpacted')}
              placeholder="Details of any evaluation of risk that was performed for the issue"
              required
            />
            {showError('productsImpacted') && (
              <span className={styles.error}>Products impacted are required when “Yes”</span>
            )}
          </div>
        )}

        <div className={styles.row}>
          <label className={styles.label}>Initial Risk Assessment (optional)</label>
          <textarea
            className={styles.textarea}
            rows={3}
            value={form.initialRiskAssessment}
            onChange={onChange('initialRiskAssessment')}
            onBlur={onBlur('initialRiskAssessment')}
            placeholder="Any preliminary risk notes"
          />
          </div>
        </div>
      </div>

      {/* Actions - Outside form container */}
      <div className={styles.actions}>
          <button className={`${styles.btn} ${styles.primary}`} onClick={submit} disabled={submitting}>
            {submitting ? 'Submitting…' : 'Submit CAPA'}
          </button>
          <button
            className={`${styles.btn} ${styles.secondary}`}
            type="button"
            disabled={submitting}
            onClick={() => {
              setForm({
                shortDescription: '',
                requestorName: '',
                requestorFunction: '',
                impactedFunction: '',
                capaSource: '',
                sourceDetails: '',
                capaTrigger: '',
                triggerOther: '',
                detailedDescription: '',
                initialContainment: '',
                initialCorrections: '',
                initialCommunications: '',
                isProductAffected: '',
                productsImpacted: '',
                initialRiskAssessment: '',
              });
              setFiles(null);
              setSuccess(null);
              setError(null);
              setTouched({});
              setTriedSubmit(false);
            }}
          >
            Reset
          </button>
        </div>

        {/* Backend errors (only when something fails) */}
        {error && <div className={`${styles.msg} ${styles.err}`}>{error}</div>}
      </div>
  );
};

export default CapaForm;
export type { ICapaFormProps };
