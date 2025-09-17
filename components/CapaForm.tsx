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
import '@pnp/sp/lists';
import '@pnp/sp/items';
import '@pnp/sp/fields';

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

  isProductAffected: YesNoEmpty;       // *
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

/* =========================================================================
   DAILY SEQUENTIAL ID: YYYYMMDD-#### with ETag concurrency
   ========================================================================= */
const COUNTER_LIST = 'CAPA_Counter';
// const SUBMISSIONS_LIST = 'CAPA_Submissions';
const COUNTER_FIELD = 'LastNumber'; // internal name we’ll enforce
const PAD_WIDTH = 4;                // 0001..9999
const MAX_PER_DAY = 100;            // hard cap per request

/** Create YYYYMMDD string from *local* time (same day for your users) */
const getDateKey = (d = new Date()) => {
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const dd = String(d.getDate()).padStart(2, '0');
  return `${yyyy}${mm}${dd}`;
};

/** Ensure list exists and counter column exists (create if missing) */
async function ensureCounterList(sp: SPFI) {
  let listRef = sp.web.lists.getByTitle(COUNTER_LIST);
  try {
    await listRef.select('Id')();
  } catch {
    await sp.web.lists.add(COUNTER_LIST, 'Holds per-day CAPA counters', 100, false);
    listRef = sp.web.lists.getByTitle(COUNTER_LIST);
  }

  // Ensure number column (by internal name or title)
  try {
    await listRef.fields.getByInternalNameOrTitle(COUNTER_FIELD).select('InternalName')();
  } catch {
    await listRef.fields.addNumber(COUNTER_FIELD, { Required: true, MinimumValue: 0 });
  }
}

// async function ensureSubmissionsList(sp: SPFI) {
//   let listRef = sp.web.lists.getByTitle(SUBMISSIONS_LIST);
//   try {
//     await listRef.select('Id')();
//   } catch {
//     await sp.web.lists.add(SUBMISSIONS_LIST, 'CAPA submissions and assigned numbers', 100, false);
//     listRef = sp.web.lists.getByTitle(SUBMISSIONS_LIST);
//     await listRef.fields.addText('TrackNumber', { Required: true, EnforceUniqueValues: true });
//     await listRef.fields.addText('ShortDescription', { Required: false });
//     await listRef.fields.addDateTime('SubmissionDate', { Required: false });
//     await listRef.fields.addText('RequestorName', { Required: false });
//     await listRef.fields.addText('RequestorEmail', { Required: false });
//   }
// }

/**
 * Reserve next daily ID as "YYYYMMDD-####".
 * Uses a single item per day (Title = YYYYMMDD) and ETag-based update to avoid races.
 */
async function getNextDailyTrackId(sp: SPFI): Promise<string> {
  await ensureCounterList(sp);
  const list = sp.web.lists.getByTitle(COUNTER_LIST);
  const dateKey = getDateKey();

  // Find/create per-day counter row
  let items = await list.items
    .filter(`Title eq '${dateKey}'`)
    .top(1)
    // dynamic field select; keep TS happy with "as any"
    .select('Id', 'Title', COUNTER_FIELD as any)();

  if (items.length === 0) {
    const init: any = { Title: dateKey };
    init[COUNTER_FIELD] = 0;
    await list.items.add(init);

    items = await list.items
      .filter(`Title eq '${dateKey}'`)
      .top(1)
      .select('Id', 'Title', COUNTER_FIELD as any)();
  }

  const counterId = items[0].Id;

  const tryOnce = async (): Promise<string> => {
    const fresh = await list.items.getById(counterId).select('Id', 'Title', COUNTER_FIELD as any)();
    const etag = (fresh as any)['@odata.etag'];
    const current = (fresh as any)[COUNTER_FIELD] || 0;
    const next = current + 1;

    if (next > MAX_PER_DAY) {
      throw new Error(`Daily CAPA limit reached (${MAX_PER_DAY}). Please try again tomorrow.`);
    }

    const payload: any = {};
    payload[COUNTER_FIELD] = next;

    try {
      await list.items.getById(counterId).update(payload, etag);
      const seq = String(next).padStart(PAD_WIDTH, '0');
      return `${dateKey}-${seq}`;
    } catch (err: any) {
      if (err?.status === 412 || /etag|precondition/i.test(err?.message || '')) {
        // ETag conflict -> tell caller to retry
        throw new Error('RETRY');
      }
      throw err;
    }
  };

  const MAX_TRIES = 6;
  for (let i = 0; i < MAX_TRIES; i++) {
    try {
      return await tryOnce();
    } catch (e: any) {
      if (e.message !== 'RETRY') throw e;
      // immediate retry on ETag conflict
    }
  }
  throw new Error('Could not reserve a new daily CAPA number due to high contention. Please try again.');
}

/** Add one definitive submission row (TrackNumber is unique) */
// async function recordSubmission(
//   sp: SPFI,
//   trackId: string,
//   currentUser: any,
//   shortDescription: string
// ): Promise<void> {
//   await ensureSubmissionsList(sp);
//   const list = sp.web.lists.getByTitle(SUBMISSIONS_LIST);
//   await list.items.add({
//     Title: trackId,
//     TrackNumber: trackId,
//     ShortDescription: shortDescription,
//     SubmissionDate: new Date().toISOString(),
//     RequestorName: currentUser?.Title || '',
//     RequestorEmail: currentUser?.Email || '',
//   });
// }

/* ========================================================================= */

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
  const [trackId, setTrackId] = useState<string | null>(null);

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

  /** Upload files and return file information with links */
  const uploadFilesAndGetLinks = async (): Promise<Array<{name: string, url: string, size: number}>> => {
    if (!files || files.length === 0) return [];

    const now = new Date();
    const stamp = now.toISOString().replace(/[:.]/g, '-');
    const basePath = 'Shared Documents/CapaForm';
    const folderPath = `${basePath}/${stamp}`;

    const web = sp.web;
    await web.folders.addUsingPath(basePath).catch(() => {});
    await web.folders.addUsingPath(folderPath).catch(() => {});
    const folder = web.getFolderByServerRelativePath(folderPath);

    const fileInfos: Array<{name: string, url: string, size: number}> = [];
    for (let i = 0; i < files.length; i++) {
      const f = files.item(i)!;
      const addRes = await folder.files.addUsingPath(f.name, f, { Overwrite: true });
      const info = await addRes.file.select('ServerRelativeUrl')();
      const url = `${window.location.origin}${info.ServerRelativeUrl}`;
      
      fileInfos.push({
        name: f.name,
        url: url,
        size: f.size
      });
    }
    return fileInfos;
  };

  const buildHtmlBody = (attachmentInfos: Array<{name: string, url: string, size: number}>, currentUser: any, trackId: string) => {
    const val = (v?: string) => (v && v.trim() ? v.trim() : '—');

    const formatFileSize = (bytes: number): string => {
      if (bytes === 0) return '0 B';
      const k = 1024;
      const sizes = ['B', 'KB', 'MB', 'GB'];
      const i = Math.floor(Math.log(bytes) / Math.log(k));
      return parseFloat((bytes / Math.pow(k, i)).toFixed(1)) + ' ' + sizes[i];
    };

    const rows: [string, string][] = [
      ['Track Number', trackId],
      ['Submitted by', `${currentUser.Title} (${currentUser.Email})`],
      ['Short Description', val(form.shortDescription)],
      ['Requestor name', val(form.requestorName)],
      ['Requestor function', val(form.requestorFunction)],
      ['Impacted function', val(form.impactedFunction)],
      ['CAPA Source',
        getSourceDetailsMeta(form.capaSource).visible
          ? (getSourceDetailsMeta(form.capaSource).required
              ? `Other – ${val(form.sourceDetails)}`
              : `${form.capaSource}${form.sourceDetails?.trim() ? ` – ${val(form.sourceDetails)}` : ''}`)
          : form.capaSource
      ],
      ['CAPA Trigger',
        getTriggerDetailsMeta(form.capaTrigger).visible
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
      attachmentInfos.length > 0
        ? `<h3 style="margin:20px 0 10px; color:#0078d4;">📎 Attached Files (${attachmentInfos.length})</h3>
           <div style="background:#f8f9fa; padding:15px; border-radius:5px; margin:10px 0;">
             ${attachmentInfos
               .map(file => 
                 `<div style="margin:8px 0; padding:10px; background:white; border-radius:3px; border-left:4px solid #0078d4;">
                    <strong style="color:#0078d4;">📄 ${file.name}</strong><br/>
                    <small style="color:#666;">Size: ${formatFileSize(file.size)}</small><br/>
                    <a href="${file.url}" style="color:#0078d4; text-decoration:none; font-weight:500;">
                      🔗 Download File
                    </a>
                  </div>`
               )
               .join('')}
           </div>`
        : '';

    return `
      <div style="font-family:Segoe UI,Arial,sans-serif; max-width:800px;">
        <h2 style="margin:0 0 20px 0; color:#0078d4; border-bottom:2px solid #0078d4; padding-bottom:10px;">
          🔔 New CAPA Request - ${trackId}
        </h2>
        <table cellspacing="0" cellpadding="0" style="border-collapse:collapse; width:100%; margin-bottom:20px;">
          ${rowsHtml}
        </table>
        ${attachHtml}
        <hr style="margin:20px 0; border:none; border-top:1px solid #eee;"/>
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
      // 1) Reserve the next DAILY sequential ID (YYYYMMDD-####)
      const nextTrackId = await getNextDailyTrackId(sp);
      setTrackId(nextTrackId);

      // 2) Gather user, files, and build email
      const currentUser = await sp.web.currentUser();
      const fileInfos = await uploadFilesAndGetLinks();

      const subject = `[New_CAPA_Request] - ${nextTrackId}: ${form.shortDescription}`;
      const body = buildHtmlBody(fileInfos, currentUser, nextTrackId);

      // 3) Send the email
      await (sp as unknown as SPFI & { utility: any }).utility.sendEmail({
        To: [toEmail],
        Subject: subject,
        Body: body,
        AdditionalHeaders: {
          'content-type': 'text/html',
          'Reply-To': currentUser.Email,
        },
      });

      // 4) Record a single definitive submission row (unique TrackNumber)
      // await recordSubmission(sp, nextTrackId, currentUser, form.shortDescription);

      setSuccess(`Your CAPA request (${nextTrackId}) was sent successfully.`);
      setShowSuccess(true);
      // keep submitting=true so the success view persists
    } catch (e: any) {
      setError(e?.message || 'Failed to submit CAPA.');
      setSubmitting(false);
    }
  };

  /** Success screen replaces the form after submit */
  if (showSuccess) {
    return (
      <div className={styles.successView}>
        <div className={styles.successIcon} aria-hidden>✅</div>
        <h2 className={styles.successTitle}>CAPA submitted successfully</h2>
        {trackId && (
          <p className={styles.successText} style={{ fontSize: '1.1rem', fontWeight: 'bold', color: '#0078d4' }}>
            Track Number: {trackId}
          </p>
        )}
        <p className={styles.successText}>{success || 'Your CAPA request was sent successfully.'}</p>
        <p className={styles.successText} style={{ marginTop: '16px', fontSize: '0.9rem', opacity: 0.8 }}>
          To submit another CAPA, please refresh the page or navigate back to this form.
        </p>
      </div>
    );
  }

  /** Submitting screen shows while form is being processed */
  if (submitting) {
    return (
      <div className={styles.successView}>
        <div className={styles.successIcon} aria-hidden>⏳</div>
        <h2 className={styles.successTitle}>Submitting CAPA...</h2>
        <p className={styles.successText}>Please wait while your CAPA request is being processed.</p>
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
            const meta = getSourceDetailsMeta(form.capaSource);
            return meta.visible ? (
              <div className={styles.row}>
                <label className={styles.label}>
                  {meta.required ? 'Source details *' : 'Source details (optional)'}
                </label>
                <input
                  className={inputClass('sourceDetails', styles.input)}
                  value={form.sourceDetails}
                  onChange={onChange('sourceDetails')}
                  onBlur={onBlur('sourceDetails')}
                  placeholder={meta.placeholder}
                  required={meta.required}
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
