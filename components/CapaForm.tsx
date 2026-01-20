// CapaForm.tsx
import * as React from 'react';
import { useMemo, useState, useEffect } from 'react';
import styles from './CapaForm.module.scss';
import { ICapaFormProps } from './ICapaFormProps';

import '@pnp/sp/webs';
import '@pnp/sp/site-users/web';  // sp.web.currentUser()

import { initMsal, getToken } from '../../../Shared/msalClient';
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

function normalizeRecipients(raw?: string): string[] {
  const src = (raw || '').trim();
  // ⛔ Do NOT use fallback - we want validation to fail if empty
  if (!src) {
    return []; // Return empty array if no recipient configured
  }
  const parts = src.split(/[,;\s]+/).map(p => p.trim()).filter(Boolean);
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
  const [draftRestored, setDraftRestored] = useState(false);
  const [showManualEmailWarning, setShowManualEmailWarning] = useState(false);

  // Max size for inline Graph message fileAttachment (~3 MB). Larger files require an upload session.
  const MAX_INLINE_ATTACHMENT = 3 * 1024 * 1024; // 3 MiB

  // Draft management constants
  const DRAFT_STORAGE_KEY = 'capaForm_draft';
  const DRAFT_TIMESTAMP_KEY = 'capaForm_draft_timestamp';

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

  /** Save draft to sessionStorage */
  const saveDraft = () => {
    try {
      const draft = {
        form,
        touched,
        timestamp: Date.now()
      };
      sessionStorage.setItem(DRAFT_STORAGE_KEY, JSON.stringify(draft));
      sessionStorage.setItem(DRAFT_TIMESTAMP_KEY, Date.now().toString());
      console.log('💾 [CapaForm] Draft saved to sessionStorage');
    } catch (err) {
      console.error('❌ [CapaForm] Failed to save draft:', err);
    }
  };

  /** Restore draft from sessionStorage */
  const restoreDraft = () => {
    try {
      const draftStr = sessionStorage.getItem(DRAFT_STORAGE_KEY);
      const timestampStr = sessionStorage.getItem(DRAFT_TIMESTAMP_KEY);
      
      if (!draftStr || !timestampStr) {
        console.log('ℹ️ [CapaForm] No draft found in sessionStorage');
        return false;
      }

      // Check if draft is less than 1 hour old
      const timestamp = parseInt(timestampStr, 10);
      const age = Date.now() - timestamp;
      const MAX_DRAFT_AGE = 60 * 60 * 1000; // 1 hour

      if (age > MAX_DRAFT_AGE) {
        console.log('⏰ [CapaForm] Draft expired, clearing...');
        clearDraft();
        return false;
      }

      const draft = JSON.parse(draftStr);
      setForm(draft.form);
      setTouched(draft.touched || {});
      setDraftRestored(true);
      console.log('✅ [CapaForm] Draft restored from sessionStorage');
      console.log('   Draft age:', Math.round(age / 1000), 'seconds');
      
      // Clear draft after successful restore
      clearDraft();
      
      // Hide the draft restored message after 5 seconds
      setTimeout(() => setDraftRestored(false), 5000);
      
      return true;
    } catch (err) {
      console.error('❌ [CapaForm] Failed to restore draft:', err);
      clearDraft();
      return false;
    }
  };

  /** Clear draft from sessionStorage */
  const clearDraft = () => {
    try {
      sessionStorage.removeItem(DRAFT_STORAGE_KEY);
      sessionStorage.removeItem(DRAFT_TIMESTAMP_KEY);
      console.log('🗑️ [CapaForm] Draft cleared from sessionStorage');
    } catch (err) {
      console.error('❌ [CapaForm] Failed to clear draft:', err);
    }
  };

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

    // Try to restore draft from sessionStorage (after redirect)
    const draftRestored = restoreDraft();
    if (draftRestored) {
      console.log('✅ [CapaForm] Draft successfully restored after authentication redirect');
    }

    // Priority: Global window variables → Property pane settings
    const cid = (window as any).__MSAL_CLIENT_ID || msalClientId;
    const auth = (window as any).__MSAL_AUTHORITY || msalAuthority;
    const ruri = (window as any).__MSAL_REDIRECT_URI || msalRedirectUri;

    if (cid && auth && !String(cid).includes('<YOUR') && !String(auth).includes('<YOUR')) {
      console.log('[MSAL] Initializing CapaForm with Client ID:', cid);
      console.log('[MSAL] Authority:', auth);
      console.log('[MSAL] Source:', (window as any).__MSAL_CLIENT_ID ? 'Global window variables' : 'Property pane');
      // ✅ Updated to use shared msalClient with individual parameters
      initMsal(cid, auth, ruri).catch(err => {
        console.error('[MSAL] Initialization error:', err);
      });
    }

    // Listen for MSAL draft save event (triggered before redirect)
    const handleSaveDraft = (event: CustomEvent) => {
      console.log('🔔 [CapaForm] Received MSAL draft save event:', event.detail);
      saveDraft();
    };

    window.addEventListener('msal-save-draft-before-redirect', handleSaveDraft as EventListener);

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

    // Cleanup event listener on unmount
    return () => {
      window.removeEventListener('msal-save-draft-before-redirect', handleSaveDraft as EventListener);
    };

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

  /** Escapes HTML for safe insertion in <pre> block */
  const escapeHtml = (s: string) =>
    (s || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;');

  /** Build BOTH HTML (for email) and clean TEXT (for Planner) */
  const buildBodies = (currentUser: any) => {
    const NL = '\r\n';
    const val = (v?: string) => (v && v.trim() ? v.trim() : '—');
    const toHtmlMultiline = (v?: string) => val(v).replace(/\r?\n/g, '<br/>');
    const toTextMultiline = (v?: string) => val(v).replace(/\r?\n/g, NL);

    // rows: [label, htmlValue, textValue]
    const rows: [string, string, string][] = [
      ['Requestor name', `${currentUser.Title} (${currentUser.Email})`, `${currentUser.Title} (${currentUser.Email})`],
      ['Short Description', val(form.shortDescription), val(form.shortDescription)],
      ['Requestor function', val(form.requestorFunction), val(form.requestorFunction)],
      ['Impacted function', val(form.impactedFunction), val(form.impactedFunction)],
      ['CAPA Source',
        getSourceDetailsMeta(form.capaSource).visible
          ? (getSourceDetailsMeta(form.capaSource).required
              ? `Other – ${val(form.sourceDetails)}`
              : `${form.capaSource}${form.sourceDetails?.trim() ? ` – ${val(form.sourceDetails)}` : ''}`)
          : form.capaSource,
        getSourceDetailsMeta(form.capaSource).visible
          ? (getSourceDetailsMeta(form.capaSource).required
              ? `Other – ${val(form.sourceDetails)}`
              : `${form.capaSource}${form.sourceDetails?.trim() ? ` – ${val(form.sourceDetails)}` : ''}`)
          : form.capaSource
      ],
      ['CAPA Trigger',
        getTriggerDetailsMeta(form.capaTrigger).visible
          ? `${form.capaTrigger} – ${val(form.triggerOther)}`
          : form.capaTrigger,
        getTriggerDetailsMeta(form.capaTrigger).visible
          ? `${form.capaTrigger} – ${val(form.triggerOther)}`
          : form.capaTrigger
      ],
      ['CAPA Request detailed description', toHtmlMultiline(form.detailedDescription), toTextMultiline(form.detailedDescription)],
      ['Initial containment actions taken', toHtmlMultiline(form.initialContainment), toTextMultiline(form.initialContainment)],
      ['Initial corrections taken', toHtmlMultiline(form.initialCorrections), toTextMultiline(form.initialCorrections)],
      ['Initial communications done', toHtmlMultiline(form.initialCommunications), toTextMultiline(form.initialCommunications)],
      ['Is Product Affected?', form.isProductAffected || '—', form.isProductAffected || '—'],
      ['Products impacted',
        form.isProductAffected === 'Yes' ? toHtmlMultiline(form.productsImpacted) : '—',
        form.isProductAffected === 'Yes' ? toTextMultiline(form.productsImpacted) : '—'
      ],
      ['Initial Risk Assessment', toHtmlMultiline(form.initialRiskAssessment), toTextMultiline(form.initialRiskAssessment)],
    ];

    // HTML table for email
    const rowsHtml = rows
      .map(([k, vHtml]) =>
        `<tr>
          <td style="padding:8px;background:#f3f2f1;font-weight:bold;width:180px;vertical-align:top">${k}</td>
          <td style="padding:8px;border-bottom:1px solid #edebe9">${vHtml}</td>
        </tr>`
      )
      .join('');

    const plannerText = [
      '🔔 NEW CAPA REQUEST',
      '',
      ...rows.map(([k, _vHtml, vText]) => `${k}: ${vText}`)
    ].join(NL);

    const htmlBody =
`<html>
  <body style="font-family:'Segoe UI',Tahoma,Geneva,Verdana,sans-serif;color:#333">
    <h2 style="color:#0078d4">🔔 New CAPA Request</h2>
    <table style="border-collapse:collapse;width:100%;max-width:700px">${rowsHtml}</table>
    <hr style="margin:24px 0;border:none;border-top:1px solid #ddd"/>
    <h3 style="margin:0 0 8px 0;color:#444">=== PLANNER TEXT ===</h3>
    <pre style="white-space:pre-wrap;font-family:Consolas,Menlo,monospace;font-size:13px;border:1px solid #eee;padding:12px;background:#fafafa">${escapeHtml(plannerText)}</pre>
  </body>
</html>`;

    return { htmlBody, plannerText };
  };

  /** Generate mailto link with pre-filled content for manual email fallback */
  const generateManualEmailFallback = (currentUser: any) => {
    const recipients = normalizeRecipients(toEmail);
    const toAddress = recipients.join(';'); // Multiple recipients separated by semicolon
    
    const subject = `[New_CAPA_REQUEST] - Topic: ${form.shortDescription ?? ''}`;
    
    // Build plain text email body
    const NL = '\r\n';
    const val = (v?: string) => (v && v.trim() ? v.trim() : '—');
    
    const emailBodyLines = [
      '🔔 NEW CAPA REQUEST',
      '',
      `Requestor name: ${currentUser.Title} (${currentUser.Email})`,
      `Short Description: ${val(form.shortDescription)}`,
      `Requestor function: ${val(form.requestorFunction)}`,
      `Impacted function: ${val(form.impactedFunction)}`,
      '',
      `CAPA Source: ${
        getSourceDetailsMeta(form.capaSource).visible
          ? (getSourceDetailsMeta(form.capaSource).required
              ? `Other – ${val(form.sourceDetails)}`
              : `${form.capaSource}${form.sourceDetails?.trim() ? ` – ${val(form.sourceDetails)}` : ''}`)
          : form.capaSource
      }`,
      '',
      `CAPA Trigger: ${
        getTriggerDetailsMeta(form.capaTrigger).visible
          ? `${form.capaTrigger} – ${val(form.triggerOther)}`
          : form.capaTrigger
      }`,
      '',
      `CAPA Request detailed description: ${val(form.detailedDescription)}`,
      '',
      `Initial containment actions taken: ${val(form.initialContainment)}`,
      '',
      `Initial corrections taken: ${val(form.initialCorrections)}`,
      '',
      `Initial communications done: ${val(form.initialCommunications)}`,
      '',
      `Is Product Affected? ${form.isProductAffected || '—'}`,
      `Products impacted: ${form.isProductAffected === 'Yes' ? val(form.productsImpacted) : '—'}`,
      '',
      `Initial Risk Assessment: ${val(form.initialRiskAssessment)}`,
    ];

    if (files && files.length > 0) {
      emailBodyLines.push('');
      emailBodyLines.push('⚠️ ATTACHMENTS: Please manually attach the following files to this email:');
      Array.from(files).forEach((f, i) => {
        emailBodyLines.push(`${i + 1}. ${f.name}`);
      });
    }

    emailBodyLines.push('');
    emailBodyLines.push('=== PLANNER TEXT ===');
    emailBodyLines.push('🔔 NEW CAPA REQUEST');
    emailBodyLines.push('');
    emailBodyLines.push(`Requestor name: ${currentUser.Title} (${currentUser.Email})`);
    emailBodyLines.push(`Short Description: ${val(form.shortDescription)}`);
    emailBodyLines.push(`Requestor function: ${val(form.requestorFunction)}`);
    emailBodyLines.push(`Impacted function: ${val(form.impactedFunction)}`);
    emailBodyLines.push(`CAPA Source: ${
      getSourceDetailsMeta(form.capaSource).visible
        ? (getSourceDetailsMeta(form.capaSource).required
            ? `Other – ${val(form.sourceDetails)}`
            : `${form.capaSource}${form.sourceDetails?.trim() ? ` – ${val(form.sourceDetails)}` : ''}`)
        : form.capaSource
    }`);
    emailBodyLines.push(`CAPA Trigger: ${
      getTriggerDetailsMeta(form.capaTrigger).visible
        ? `${form.capaTrigger} – ${val(form.triggerOther)}`
        : form.capaTrigger
    }`);
    emailBodyLines.push(`CAPA Request detailed description: ${val(form.detailedDescription)}`);
    emailBodyLines.push(`Initial containment actions taken: ${val(form.initialContainment)}`);
    emailBodyLines.push(`Initial corrections taken: ${val(form.initialCorrections)}`);
    emailBodyLines.push(`Initial communications done: ${val(form.initialCommunications)}`);
    emailBodyLines.push(`Is Product Affected? ${form.isProductAffected || '—'}`);
    emailBodyLines.push(`Products impacted: ${form.isProductAffected === 'Yes' ? val(form.productsImpacted) : '—'}`);
    emailBodyLines.push(`Initial Risk Assessment: ${val(form.initialRiskAssessment)}`);

    const emailBody = emailBodyLines.join(NL);

    // Encode for mailto URL
    const encodedSubject = encodeURIComponent(subject);
    const encodedBody = encodeURIComponent(emailBody);
    
    // mailto link format: mailto:recipient?subject=...&body=...
    const mailtoLink = `mailto:${toAddress}?subject=${encodedSubject}&body=${encodedBody}`;
    
    return mailtoLink;
  };

  /** Download form data as text file for offline saving */
  const downloadFormDataAsFile = async () => {
    try {
      // Get current user
      let currentUser: any = {
        Title: form.requestorName?.trim() || 'User',
        Email: '',
      };
      try {
        const u = await sp.web.currentUser();
        if (u) currentUser = u;
      } catch (e) {
        console.warn('Could not resolve current user; using form data.', e);
      }

      const recipients = normalizeRecipients(toEmail);
      const NL = '\r\n';
      const val = (v?: string) => (v && v.trim() ? v.trim() : '—');
      const subject = `[New_CAPA_REQUEST] - Topic: ${form.shortDescription || '[Short Description]'}`;

      const fileContent = [
        '═══════════════════════════════════════════════════════════',
        '                    CAPA REQUEST - DRAFT',
        '═══════════════════════════════════════════════════════════',
        '',
        `Saved: ${new Date().toLocaleString()}`,
        `Email Recipients: ${recipients.join('; ') || 'Not configured'}`,
        '',
        '───────────────────────────────────────────────────────────',
        'INSTRUCTIONS - Choose ONE of the following options:',
        '───────────────────────────────────────────────────────────',
        '',
        'OPTION 1:',
        '  1. Copy the FORM CONTENT section below',
        '  2. Paste it into the email body',
        '  3. Copy and paste the SUBJECT LINE shown below',
        '  4. Send to: ' + (recipients.join('; ') || '[recipients not configured]'),
        '',
        'OPTION 2:',
        '  1. Attach this entire .txt file to a new email',
        '  2. Copy and paste the SUBJECT LINE shown below',
        '  3. Send to: ' + (recipients.join('; ') || '[recipients not configured]'),
        '',
        '⚠️⚠️⚠️ CRITICAL - DO NOT MODIFY THE SUBJECT LINE ⚠️⚠️⚠️',
        '',
        '   The subject line MUST remain EXACTLY as shown below.',
        '   It triggers an automated workflow. Changing it will',
        '   cause your CAPA request to fail processing.',
        '',
        '   REQUIRED SUBJECT LINE (copy exactly):',
        '   ─────────────────────────────────────────────────────',
        `    ${subject.padEnd(51)}                                  `,
        '   ─────────────────────────────────────────────────────',
        '',
        '═══════════════════════════════════════════════════════════',
        '                    FORM CONTENT',
        '═══════════════════════════════════════════════════════════',
        '',
        `Requestor name: ${currentUser.Title} (${currentUser.Email})`,
        '',
        `Short Description: ${val(form.shortDescription)}`,
        '',
        `Requestor function: ${val(form.requestorFunction)}`,
        '',
        `Impacted function: ${val(form.impactedFunction)}`,
        '',
        `CAPA Source: ${
          getSourceDetailsMeta(form.capaSource).visible
            ? (getSourceDetailsMeta(form.capaSource).required
                ? `Other – ${val(form.sourceDetails)}`
                : `${form.capaSource}${form.sourceDetails?.trim() ? ` – ${val(form.sourceDetails)}` : ''}`)
            : form.capaSource
        }`,
        '',
        `CAPA Trigger: ${
          getTriggerDetailsMeta(form.capaTrigger).visible
            ? `${form.capaTrigger} – ${val(form.triggerOther)}`
            : form.capaTrigger
        }`,
        '',
        `CAPA Request detailed description: ${val(form.detailedDescription)}`,
        '',
        `Initial containment actions taken: ${val(form.initialContainment)}`,
        '',
        `Initial corrections taken: ${val(form.initialCorrections)}`,
        '',
        `Initial communications done: ${val(form.initialCommunications)}`,
        '',
        `Is Product Affected? ${form.isProductAffected || '—'}`,
        `Products impacted: ${form.isProductAffected === 'Yes' ? val(form.productsImpacted) : '—'}`,
        '',
        `Initial Risk Assessment: ${val(form.initialRiskAssessment)}`,
      ];

      if (files && files.length > 0) {
        fileContent.push('');
        fileContent.push('───────────────────────────────────────────────────────────');
        fileContent.push('ATTACHMENTS (manually attach these files to your email):');
        fileContent.push('───────────────────────────────────────────────────────────');
        Array.from(files).forEach((f, i) => {
          fileContent.push(`${i + 1}. ${f.name} (${(f.size / 1024).toFixed(1)} KB)`);
        });
      }

      fileContent.push('');

      const blob = new Blob([fileContent.join(NL)], { type: 'text/plain' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      // Format timestamp as dd-mm-yy-hh-mm
      const now = new Date();
      const dd = String(now.getDate()).padStart(2, '0');
      const mm = String(now.getMonth() + 1).padStart(2, '0');
      const yy = String(now.getFullYear()).substring(2);
      const hh = String(now.getHours()).padStart(2, '0');
      const min = String(now.getMinutes()).padStart(2, '0');
      const timestamp = `${dd}-${mm}-${yy}-${hh}-${min}`;
      a.download = `CAPA_Intake_draft_${timestamp}.txt`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);

      console.log('✅ [CapaForm] Draft saved as file');
      alert('✅ Draft saved! You can submit this later.');
    } catch (err) {
      console.error('❌ [CapaForm] Failed to download draft:', err);
      alert('Failed to save draft file. Please try again.');
    }
  };

  /** Open manual email fallback */
  const openManualEmailFallback = async () => {
    try {
      // Get current user for email body
      let currentUser: any = {
        Title: form.requestorName?.trim() || 'User',
        Email: '',
      };
      try {
        const u = await sp.web.currentUser();
        if (u) currentUser = u;
      } catch (e) {
        console.warn('Could not resolve current user; using form data.', e);
      }

      const mailtoLink = generateManualEmailFallback(currentUser);
      
      // Open user's email client with pre-filled content
      window.location.href = mailtoLink;
      
      console.log('✅ [CapaForm] Manual email fallback opened');
      
      // Clear the error and show yellow warning screen
      setError(null);
      setSuccess(
        'Your email client has been opened with pre-filled CAPA request content.\n\n' +
        '📧 Please review the email, attach any files if needed, and click Send.\n\n' +
        '⏳ Once sent, please wait until you receive a confirmation email with your request ID.'
      );
      setShowManualEmailWarning(true);
    } catch (err) {
      console.error('❌ [CapaForm] Failed to open manual email fallback:', err);
      setError('Failed to open email client. Please contact your administrator.');
    }
  };

  const submit = async () => {
    setTriedSubmit(true);
    setSuccess(null);
    setError(null);

    // ⛔ Check if email recipient is configured BEFORE anything else
    console.log('[CAPA] Validating email recipient. toEmail prop:', toEmail);
    const recipients = normalizeRecipients(toEmail);
    console.log('[CAPA] Normalized recipients:', recipients);

    if (!recipients || recipients.length === 0) {
      const errMsg = '❌ Email recipient not configured. Please configure the "To Email" field in the web part settings.';
      console.error('[CAPA] Email validation failed:', errMsg);
      setError(errMsg);
      alert(errMsg); // Immediate user feedback
      return; // Stop immediately
    }

    // ⛔ Check form validation
    if (!canSubmit) {
      const errMsg = '❌ Please fill in all required fields before submitting.';
      console.error('[CAPA] Form validation failed');
      setError(errMsg);
      alert(errMsg); // Immediate user feedback
      return; // Stop immediately
    }

    setSubmitting(true);

    try {
      // 1️⃣ Upload files (SharePoint upload disabled; attachments sent inline via Graph when possible)
      await uploadFilesAndGetLinks();

      // 2️⃣ Resolve current user (for email body display only; MSAL sends from authenticated user)
      let currentUser: any = {
        Title: form.requestorName?.trim() || 'User',
        Email: '', // Will be populated from sp.web.currentUser() below
      };
      try {
        const u = await sp.web.currentUser();
        if (u) currentUser = u;
      } catch (e) {
        console.warn('Could not resolve current user; using form data.', e);
      }

      // 3️⃣ Prepare email content (HTML + Planner text)
      const subject = `[New_CAPA_REQUEST] - Topic: ${form.shortDescription ?? ''}`;
      const { htmlBody /*, plannerText*/ } = buildBodies(currentUser);

      // 4️⃣ Try MSAL delegated Mail.Send
      let sent = false;
      // Priority: Global window variables → Property pane settings
      const cid = (window as any).__MSAL_CLIENT_ID || msalClientId;
      const auth = (window as any).__MSAL_AUTHORITY || msalAuthority;
      const ruri = (window as any).__MSAL_REDIRECT_URI || msalRedirectUri;

      try {
        if (!cid || !auth || String(cid).includes('<YOUR') || String(auth).includes('<YOUR')) {
          throw new Error('MSAL settings missing. Please configure Client ID and Authority.');
        }

        console.log('[MSAL] Initializing and acquiring token...');
        console.log('[MSAL] Source:', (window as any).__MSAL_CLIENT_ID ? 'Global window variables' : 'Property pane');

        // ✅ Updated to use shared msalClient with individual parameters
        await initMsal(cid, auth, ruri);
        const token = await getToken(['Mail.Send'], cid, auth, ruri); // delegated scope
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
            body: { contentType: 'HTML', content: htmlBody },
            toRecipients: recipients.map(r => ({ emailAddress: { address: r } })),
            attachments: attachmentsForGraph.length > 0 ? attachmentsForGraph : undefined,
          },
          saveToSentItems: true,
        };

        console.log('[MSAL] 📧 Email will be sent to recipients:', recipients);
        console.log('[MSAL] Email subject:', subject);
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
        
        // Determine if this is a network issue or authentication/permission issue
        const errMsg = msalErr?.message || '';
        const isNetworkError = 
          errMsg.toLowerCase().includes('network') ||
          errMsg.toLowerCase().includes('fetch') ||
          errMsg.toLowerCase().includes('connection') ||
          errMsg.toLowerCase().includes('timeout') ||
          msalErr?.name === 'NetworkError' ||
          msalErr?.name === 'TypeError';
        
        if (isNetworkError) {
          // Network-related error - show network message
          throw new Error('Failed to send email. Please check your network connection and try again.');
        } else {
          // Authentication/permission error - guide user to submit feedback
          // Log full error details to console for debugging
          console.error('[MSAL] Authentication error details:', errMsg);
          
          const feedbackMsg = 
            '⚠️ Authentication Error\n\n' +
            'There was a problem with email authentication.\n' +
            '📸 Please take a screenshot of this error and submit feedback to the team.';
          throw new Error(feedbackMsg);
        }
      }

      // 5️⃣ Fallback: SharePoint no-reply (if MSAL failed)
      if (!sent) {
        // This should never be reached due to error throwing above, but kept as safety
        throw new Error('Failed to send email. Please contact support.');
      }

      // 6️⃣ User feedback
      setSuccess('Please wait until you receive a confirmation email with your request ID.');
      setShowSuccess(true);
    } catch (e: any) {
      console.error('Submit failed:', e);
      setError(e?.message || 'Failed to submit CAPA.');
      setSubmitting(false);
    }
  };

  if (showManualEmailWarning) {
    return (
      <div className={styles.successView} style={{ backgroundColor: '#fff3cd', borderColor: '#ffc107' }}>
        <div className={styles.successIcon} aria-hidden style={{ fontSize: '4rem' }}>⚠️</div>
        <h2 className={styles.successTitle} style={{ color: '#856404' }}>Email Client Opened</h2>
        <p className={styles.successText} style={{ color: '#856404', whiteSpace: 'pre-line' }}>{success || 'Please check your email client to complete sending.'}</p>
        <button
          className={`${styles.btn} ${styles.primary}`}
          onClick={() => {
            setShowManualEmailWarning(false);
            setSuccess(null);
          }}
          style={{ marginTop: '16px' }}
        >
          Return to Form
        </button>
      </div>
    );
  }

  if (showSuccess) {
    return (
      <div className={styles.successView}>
        <div className={styles.successIcon} aria-hidden>✅</div>
        <h2 className={styles.successTitle}>CAPA Intake Form submitted successfully</h2>
        {/* Track number removed per request */}
        <p className={styles.successText}>{success || 'Your CAPA request was sent successfully.'}</p>
        <p className={styles.successText} style={{ marginTop: '16px', fontSize: '0.9rem', opacity: 0.8 }}>
          To submit another CAPA, click the button below or refresh the page.
        </p>
        <button
          className={`${styles.btn} ${styles.primary}`}
          onClick={() => {
            setShowSuccess(false);
            setSuccess(null);
            setSubmitting(false);
            // Reset form to initial state (preserve requestor name since it's auto-filled and read-only)
            setForm(prev => ({
              shortDescription: '',
              requestorName: prev.requestorName, // Keep the auto-filled requestor name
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
            }));
            setFiles(null);
            setTouched({});
            setTriedSubmit(false);
            setDraftRestored(false);
            clearDraft();
          }}
          style={{ marginTop: '16px' }}
        >
          Return to Form
        </button>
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

  // Check if email is configured
  const isEmailConfigured = normalizeRecipients(toEmail).length > 0;

  return (
    <div className={styles.root}>
      {draftRestored && (
        <div className={styles.noteBox} style={{ backgroundColor: '#d4edda', borderColor: '#c3e6cb', color: '#155724', marginBottom: '16px' }}>
          <strong>✅ Draft Restored:</strong> Your form data has been restored after authentication.
        </div>
      )}
      
      <div className={styles.noteBox}>
        <strong>Note:</strong> TrackWise serves as the official CAPA Intake record - this form is only meant to assist a team in addressing all the aspects of the CAPA Intake, not serve as a record - do NOT attach this to the TrackWise record.
      </div>

      <div className={styles.formContainer}>
        {/* LEFT COLUMN */}
        <div className={styles.leftColumn}>
          <div className={styles.row}>
            <label className={styles.label}>Short Description <span style={{ color: '#ff4444' }}>*</span></label>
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
            <label className={styles.label}>Requestor name</label>
            <input
              className={inputClass('requestorName', styles.input)}
              value={form.requestorName}
              onChange={onChange('requestorName')}
              onBlur={onBlur('requestorName')}
              placeholder="Your name"
              required
              readOnly
              disabled
              style={{ backgroundColor: '#f3f2f1', cursor: 'not-allowed' }}
            />
            {showError('requestorName') && <span className={styles.error}>Requestor name is required</span>}
          </div>

          <div className={styles.row}>
            <label className={styles.label}>Requestor function <span style={{ color: '#ff4444' }}>*</span></label>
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
            <label className={styles.label}>CAPA Source <span style={{ color: '#ff4444' }}>*</span></label>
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
                  {meta.required ? <>Source details <span style={{ color: '#ff4444' }}>*</span></> : 'Source details (optional)'}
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
            <label className={styles.label}>CAPA Trigger <span style={{ color: '#ff4444' }}>*</span></label>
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
                  {meta.required ? <>Trigger details <span style={{ color: '#ff4444' }}>*</span></> : 'Trigger details (optional)'}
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
            <label className={styles.label}>Is Product Affected? <span style={{ color: '#ff4444' }}>*</span></label>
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
            <label className={styles.label}>CAPA Request detailed description <span style={{ color: '#ff4444' }}>*</span></label>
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
            <label className={styles.label}>Initial containment actions taken <span style={{ color: '#ff4444' }}>*</span></label>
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
            <label className={styles.label}>Initial corrections taken <span style={{ color: '#ff4444' }}>*</span></label>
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
            <label className={styles.label}>Initial communications done <span style={{ color: '#ff4444' }}>*</span></label>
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
              <label className={styles.label}>Products impacted <span style={{ color: '#ff4444' }}>*</span></label>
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
        <button 
          className={`${styles.btn} ${styles.primary}`} 
          onClick={submit} 
          disabled={submitting || !canSubmit}
          title={!canSubmit ? 'Please fill in all required fields before submitting' : 'Submit CAPA Intake Form'}
        >
          {submitting ? '📤 Submitting…' : '📤 Submit CAPA Intake Form'}
        </button>
        <button
          className={`${styles.btn} ${styles.secondary}`}
          type="button"
          disabled={submitting || !canSubmit}
          onClick={downloadFormDataAsFile}
          title="Save form data as a text file"
        >
          💾 Save Draft 
        </button>
        <button
          className={`${styles.btn} ${styles.secondary}`}
          type="button"
          disabled={submitting}
          onClick={() => {
            // Reset form (preserve requestor name since it's auto-filled and read-only)
            setForm(prev => ({
              shortDescription: '',
              requestorName: prev.requestorName, // Keep the auto-filled requestor name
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
            }));
            setFiles(null);
            setSuccess(null);
            setError(null);
            setTouched({});
            setTriedSubmit(false);
            setDraftRestored(false);
            clearDraft(); // Clear any saved draft
          }}
        >
          Reset
        </button>
      </div>

      {error && (
        <div className={`${styles.msg} ${styles.err}`} style={{ whiteSpace: 'pre-line' }}>
          {error}
          
          {/* Manual email fallback button - only show if recipients are configured */}
          {isEmailConfigured && (
            <div style={{ marginTop: '16px' }}>
              <p style={{ fontSize: '0.9rem', marginBottom: '12px', fontWeight: 500 }}>
                💡 Don't lose your data! You can submit this CAPA manually.<br />
                <strong>⚠️ Important: Do not change the email subject line.</strong>
              </p>
              <button
                className={`${styles.btn} ${styles.secondary}`}
                onClick={openManualEmailFallback}
                type="button"
              >
                📧 Open Email Client to Send Manually
              </button>
              {files && files.length > 0 && (
                <p style={{ fontSize: '0.85rem', marginTop: '8px', opacity: 0.8 }}>
                  <strong>Note:</strong> You will need to manually attach your files.
                </p>
              )}
            </div>
          )}
        </div>
      )}
    </div>
  );
};

export default CapaForm;
export type { ICapaFormProps };