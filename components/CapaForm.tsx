// CapaForm.tsx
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

import { initMsal, acquireToken } from '../auth/msalClient';
// import { sendMailWithBearerToken } from '../services/graphMail'; // <-- keep this import

type YesNoEmpty = '' | 'Yes' | 'No';

export interface FormState {
  shortDescription: string;
  requestorName: string;
  requestorFunction: string;
  impactedFunction?: string;

  capaSource: string;
  sourceDetails?: string;

  capaTrigger: string;
  triggerOther?: string;

  detailedDescription: string;
  initialContainment: string;
  initialCorrections: string;
  initialCommunications: string;

  isProductAffected: YesNoEmpty;
  productsImpacted?: string;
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
  NOTE: Track ID generation removed per request. Previous daily-sequence
  helpers were intentionally deleted and any display of Track Number was
  removed from the form and emails.
  ========================================================================= */
const SHAREPOINT_NO_REPLY_EMAIL = 'no-reply@sharepointonline.com';
const DEFAULT_RECIPIENT = 'capa-functional@contoso.com';

function normalizeRecipients(raw?: string): string[] {
  const src = (raw || '').trim();
  const candidate = src || DEFAULT_RECIPIENT;
  const parts = candidate.split(/[,;\s]+/).map(p => p.trim()).filter(Boolean);
  const emailRe = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  const valid = parts.filter(p => emailRe.test(p));
  return [...new Set(valid)];
}
// Track ID helpers removed

const CapaForm: React.FC<ICapaFormProps> = (props) => {
  // NOTE: removed msGraphClientFactory (SPO app path). Keep only your app (MSAL) + SP no-reply.
  const { sp, toEmail, aadTokenProviderFactory, msalClientId, msalAuthority, msalRedirectUri } = props;

  const [form, setForm] = useState<FormState>({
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

  const [files, setFiles] = useState<FileList | null>(null);
  const [submitting, setSubmitting] = useState(false);
  const [success, setSuccess] = useState<string | null>(null);
  const [showSuccess, setShowSuccess] = useState(false);
  const [error, setError] = useState<string | null>(null);
  // trackId state removed per request
  const [touched, setTouched] = useState<{ [K in keyof FormState]?: boolean }>({});
  const [triedSubmit, setTriedSubmit] = useState(false);

  // Max size for inline Graph message fileAttachment (~3 MB). Larger files require an upload session.
  const MAX_INLINE_ATTACHMENT = 3 * 1024 * 1024; // 3 MiB

  // Convert browser FileList into Graph fileAttachment objects ({'@odata.type','#microsoft.graph.fileAttachment', name, contentBytes})
  const readFilesAsGraphAttachments = async (filesList: FileList | null) => {
    const out: Array<any> = [];
    if (!filesList || filesList.length === 0) return out;
    for (let i = 0; i < filesList.length; i++) {
      const f = filesList.item(i)!;
      if (f.size > MAX_INLINE_ATTACHMENT) {
        console.warn(`Skipping attachment '${f.name}' (${f.size} bytes) - exceeds ${MAX_INLINE_ATTACHMENT} bytes inline limit`);
        continue;
      }
      const base64 = await new Promise<string>((resolve, reject) => {
        const fr = new FileReader();
        fr.onload = () => {
          try {
            const data = fr.result as string;
            const comma = data.indexOf(',');
            resolve(comma >= 0 ? data.substring(comma + 1) : data);
          } catch (e) { reject(e); }
        };
        fr.onerror = () => reject(fr.error);
        fr.readAsDataURL(f);
      });
      out.push({
        '@odata.type': '#microsoft.graph.fileAttachment',
        name: f.name,
        contentBytes: base64,
      });
    }
    return out;
  };

  const markTouched = (k: keyof FormState) => setTouched(prev => ({ ...prev, [k]: true }));
  const onChange =
    (key: keyof FormState) =>
    (e: React.ChangeEvent<HTMLInputElement | HTMLTextAreaElement | HTMLSelectElement>) => {
      setForm(prev => ({ ...prev, [key]: e.target.value as any }));
      markTouched(key);
    };
  const onBlur = (key: keyof FormState) => () => markTouched(key);

  const sourceMeta = getSourceDetailsMeta(form.capaSource);
  const triggerMeta = getTriggerDetailsMeta(form.capaTrigger);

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

    isProductAffected: !form.isProductAffected,
    productsImpacted: form.isProductAffected === 'Yes' && !form.productsImpacted?.trim(),
  };

  const showError = (k: keyof typeof invalid) =>
    invalid[k] && (touched[k as keyof FormState] || triedSubmit);
  const inputClass = (k: keyof typeof invalid, base: string) =>
    `${base} ${showError(k) ? styles.invalid : ''}`;
  const canSubmit = useMemo(() => Object.values(invalid).every(v => !v), [invalid]);

  /** Prefill requestor + init MSAL */
  useEffect(() => {
    (async () => {
      try {
        const cu = await sp.web.currentUser();
        if (cu?.Title && !form.requestorName) {
          setForm(prev => ({ ...prev, requestorName: cu.Title }));
        }
      } catch { /* ignore */ }
    })();

    const cid = msalClientId || (window as any).__MSAL_CLIENT_ID;
    const auth = msalAuthority || (window as any).__MSAL_AUTHORITY;
    const ruri = msalRedirectUri || (window as any).__MSAL_REDIRECT_URI;

    if (cid && auth && !String(cid).includes('<YOUR') && !String(auth).includes('<YOUR')) {
      initMsal({ clientId: cid, authority: auth, redirectUri: ruri });
    }

    // Optional diagnostic: show SPO token scopes (does NOT send any email)
    (async () => {
      try {
        const tp = await aadTokenProviderFactory.getTokenProvider();
        const token = await tp.getToken("https://graph.microsoft.com");
        const payload = JSON.parse(atob(token.split(".")[1]));
        const scopes: string = payload?.scp ?? "";
        console.log("SPO enterprise app token scopes (for info only):", scopes.split(" "));
      } catch { /* ignore */ }
    })();

    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  /** Uploads to a timestamped folder and returns file links */
  // SharePoint uploads have been disabled per request. Return empty attachments list.
  const uploadFilesAndGetLinks = async (): Promise<Array<{name: string, url: string, size: number}>> => {
    if (files && files.length > 0) {
      console.info('SharePoint upload disabled; files will not be saved to SharePoint. Attachments will be sent inline via Graph when available.');
    }
    return [];
  };

  const buildHtmlBody = (attachmentInfos: Array<{name: string, url: string, size: number}>, currentUser: any) => {
    const val = (v?: string) => (v && v.trim() ? v.trim() : '—');
    const formatFileSize = (bytes: number): string => {
      if (bytes === 0) return '0 B';
      const k = 1024;
      const sizes = ['B', 'KB', 'MB', 'GB'];
      const i = Math.floor(Math.log(bytes) / Math.log(k));
      return parseFloat((bytes / Math.pow(k, i)).toFixed(1)) + ' ' + sizes[i];
    };

    const rows: [string, string][] = [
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
                    <div style="color:#666; font-weight:500;">
                      🔗 File stored in SharePoint (link removed)
                    </div>
                  </div>`
               )
               .join('')}
           </div>`
        : '';

    return `
      <div style="font-family:Segoe UI,Arial,sans-serif; max-width:800px;">
        <h2 style="margin:0 0 20px 0; color:#0078d4; border-bottom:2px solid #0078d4; padding-bottom:10px;">
          🔔 New CAPA Request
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
      // 1️⃣ Upload files (SharePoint upload disabled; attachments sent inline via Graph when possible)
      const fileInfos = await uploadFilesAndGetLinks();

    // 2️⃣ Resolve current user (for name only)
    const fallbackUser = {
      Title: form.requestorName?.trim() || 'SharePoint Submission',
      Email: SHAREPOINT_NO_REPLY_EMAIL,
    };
    let currentUser: any = fallbackUser;
    try {
      const u = await sp.web.currentUser();
      if (u) currentUser = { ...u, Title: u.Title || fallbackUser.Title, Email: u.Email || fallbackUser.Email };
    } catch (e) {
      console.warn('Could not resolve current user; using SharePoint no-reply.', e);
    }

    // 3️⃣ Prepare email content
    const subject = `[New_CAPA_REQUEST] - Topic: ${form.shortDescription ?? ''}`;
  const body = buildHtmlBody(fileInfos, currentUser);
    const recipients = normalizeRecipients(toEmail);
    if (!recipients?.length) {
      setError('No valid recipient configured. Please contact your administrator.');
      setSubmitting(false);
      return;
    }

    // 4️⃣ Try MSAL delegated Mail.Send
    let sent = false;
    const cid = msalClientId || (window as any).__MSAL_CLIENT_ID;
    const auth = msalAuthority || (window as any).__MSAL_AUTHORITY;
    const ruri = msalRedirectUri || (window as any).__MSAL_REDIRECT_URI;

    try {
      if (!cid || !auth || String(cid).includes('<YOUR') || String(auth).includes('<YOUR')) {
        throw new Error('MSAL settings missing. Please configure Client ID and Authority.');
      }

      console.log('[MSAL] Initializing and acquiring token...');
      initMsal({ clientId: cid, authority: auth, redirectUri: ruri });
      const token = await acquireToken(['Mail.Send']); // delegated scope
      console.log('[MSAL] Token acquired.');
      try {
        const payload = JSON.parse(atob(token.split('.')[1]));
        const scp: string = payload?.scp ?? '';
        const scpArr = scp.split(' ').filter(Boolean);
        console.log('[MSAL] token scp:', scpArr);
        if (!scpArr.some(s => s.toLowerCase() === 'mail.send')) {
          console.warn('[MSAL] token does NOT include Mail.Send (delegated)');
        }
      } catch (decodeErr) {
        console.warn('[MSAL] Failed to decode token payload', decodeErr);
      }

      const attachmentsForGraph = await readFilesAsGraphAttachments(files);
      const payload = {
        message: {
          subject,
          body: { contentType: 'HTML', content: body },
          toRecipients: recipients.map(r => ({ emailAddress: { address: r } })),
          attachments: attachmentsForGraph.length > 0 ? attachmentsForGraph : undefined,
        },
        saveToSentItems: true,
      };

      console.log('[MSAL] About to POST /me/sendMail; Authorization header present:', !!token);
      const res = await fetch('https://graph.microsoft.com/v1.0/me/sendMail', {
        method: 'POST',
        headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
        body: JSON.stringify(payload),
      });

      if (!res.ok) {
        const text = await res.text().catch(() => '');
        console.error('[MSAL] Graph responded with error', { status: res.status, statusText: res.statusText, body: text });
        throw new Error(`Graph sendMail failed: ${res.status} ${res.statusText} - ${text}`);
      }

      console.log('[MSAL] Graph sendMail success ✅');
      sent = true;
    } catch (msalErr: any) {
      console.error('[MSAL] sendMail failed:', msalErr?.message || msalErr);
    }

    // 5️⃣ Fallback: SharePoint no-reply (if MSAL failed)
    if (!sent) {
      console.warn('[Fallback] Using SharePoint no-reply email path...');
      await (sp as unknown as SPFI & { utility: any }).utility.sendEmail({
        To: recipients,
        Subject: subject,
        Body: body,
        AdditionalHeaders: {
          'content-type': 'text/html',
          // 'Reply-To' removed - replies will be handled by external automation
        },
      });
      console.log('[Fallback] SharePoint sendEmail executed.');
    }

    // 6️⃣ User feedback
    // User-facing message: do not expose which sending method was used.
    setSuccess('Please wait until getting confirmation email with your request ID.');
    setShowSuccess(true);
  } catch (e: any) {
    console.error('Submit failed:', e);
    setError(e?.message || 'Failed to submit CAPA.');
    setSubmitting(false);
  }
};


  if (showSuccess) {
    return (
      <div className={styles.successView}>
        <div className={styles.successIcon} aria-hidden>✅</div>
        <h2 className={styles.successTitle}>CAPA submitted successfully</h2>
        {/* Track number removed per request */}
        <p className={styles.successText}>{success || 'Your CAPA request was sent successfully.'}</p>
        <p className={styles.successText} style={{ marginTop: '16px', fontSize: '0.9rem', opacity: 0.8 }}>
          To submit another CAPA, please refresh the page or navigate back to this form.
        </p>
      </div>
    );
  }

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
        {/* LEFT COLUMN */}
        <div className={styles.leftColumn}>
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
              {SOURCE_OPTIONS.map(o => (<option key={o} value={o}>{o}</option>))}
            </select>
            {showError('capaSource') && <span className={styles.error}>CAPA Source is required</span>}
          </div>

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
              {TRIGGER_OPTIONS.map(o => (<option key={o} value={o}>{o}</option>))}
            </select>
            {showError('capaTrigger') && <span className={styles.error}>CAPA Trigger is required</span>}
          </div>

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

          <div className={styles.row}>
            <label className={styles.label}>Attachments (optional)</label>
            <input className={styles.input} type="file" multiple onChange={(e) => setFiles(e.target.files)} />
          </div>
        </div>

        {/* RIGHT COLUMN */}
        <div className={styles.rightColumn}>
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

      {error && <div className={`${styles.msg} ${styles.err}`}>{error}</div>}
    </div>
  );
};

export default CapaForm;
export type { ICapaFormProps };
