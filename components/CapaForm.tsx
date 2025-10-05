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
const COUNTER_FIELD = 'LastNumber'; // internal name we’ll enforce
const PAD_WIDTH = 4;                // 0001..9999
const MAX_PER_DAY = 100;            // hard cap per request
const SHAREPOINT_NO_REPLY_EMAIL = 'no-reply@sharepointonline.com';
const DEFAULT_RECIPIENT = 'capa-functional@contoso.com';

/** Normalize and validate recipient string into array of email addresses.
 * If input is empty, fall back to DEFAULT_RECIPIENT. Filters out invalid entries.
 */
function normalizeRecipients(raw?: string): string[] {
  const src = (raw || '').trim();
  const candidate = src || DEFAULT_RECIPIENT;
  // split by common separators
  const parts = candidate.split(/[,;\s]+/).map(p => p.trim()).filter(Boolean);
  // simple email validation
  const emailRe = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  const valid = parts.filter(p => emailRe.test(p));
  if (valid.length === 0) return [];
  return [...new Set(valid)];
}

/** Create YYYYMMDD string from *local* time (same day for your users) */
const getDateKey = (d = new Date()) => {
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const dd = String(d.getDate()).padStart(2, '0');
  return `${yyyy}${mm}${dd}`;
};

/** Ensure list exists and counter column exists (create if missing) */
async function ensureCounterList(sp: SPFI) {
  // NOTE: Original implementation ensured the CAPA_Counter list and numeric field existed
  // and created them when missing. This write logic has been disabled to avoid requiring
  // tenant/list write permissions for every user. The original code is retained below
  // as a comment for future reference.

  /*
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
  */

  // No-op implementation to preserve API surface. Returning immediately.
  return Promise.resolve();
}

async function ensureSubmissionsList(sp: SPFI) {
  // NOTE: Original implementation created/ensured the CAPA_Submissions list and fields.
  // This has been disabled to avoid write operations from the client. The original
  // creation logic is retained below as a comment.

  /*
  let listRef = sp.web.lists.getByTitle('CAPA_Submissions');
  try {
    await listRef.select('Id')();
  } catch {
    // create list with default settings (template id 100 = generic list)
    await sp.web.lists.add('CAPA_Submissions', 'CAPA submissions and assigned numbers', 100, false);
    listRef = sp.web.lists.getByTitle('CAPA_Submissions');
    // Add fields we will use. Use addText/addDateTime which are safe in PnP
    try {
      await listRef.fields.addText('TrackNumber', { Required: true, EnforceUniqueValues: true });
    } catch { }
    try {
      await listRef.fields.addText('ShortDescription', { Required: false });
    } catch { }
    try {
      await listRef.fields.addDateTime('SubmissionDate', { Required: false });
    } catch { }
    try {
      await listRef.fields.addText('RequestorName', { Required: false });
    } catch { }
    try {
      await listRef.fields.addText('RequestorEmail', { Required: false });
    } catch { }
  }
  */

  // No-op: do not perform any list creation from the client.
  return Promise.resolve();
}

/**
 * Reserve next daily ID as "YYYYMMDD-####".
 * Uses a single item per day (Title = YYYYMMDD) and ETag-based update to avoid races.
 */
async function getNextDailyTrackId(sp: SPFI): Promise<string> {
  // The original implementation allocated sequential per-day IDs via a
  // SharePoint list and ETag-based updates. That client-side write logic has
  // been commented out to avoid requiring tenant/list write permissions. For
  // now we return a random per-request ID in the same YYYYMMDD-#### format.
  const dateKey = getDateKey();
  const rand = Math.floor(Math.random() * 9999) + 1;
  const seq = String(rand).padStart(PAD_WIDTH, '0');
  return `${dateKey}-${seq}`;
}

/** Add one definitive submission row (TrackNumber is unique) */
async function recordSubmission(sp: SPFI, trackId: string, currentUser: any, shortDescription: string) {
  // NOTE: Recording submissions to the CAPA_Submissions list has been disabled
  // to avoid requiring client write permissions. The original implementation is
  // preserved below as a comment for traceability.

  /*
  await ensureSubmissionsList(sp);
  const list = sp.web.lists.getByTitle('CAPA_Submissions');
  // Use Title for display and a TrackNumber field for uniqueness
  await list.items.add({
    Title: trackId,
    TrackNumber: trackId,
    ShortDescription: shortDescription,
    SubmissionDate: new Date().toISOString(),
    RequestorName: currentUser?.Title || '',
    RequestorEmail: currentUser?.Email || '',
  });
  */

  // No-op: return immediately to indicate success from the caller's perspective.
  return Promise.resolve();
}

/*
  The original implementation used a central SharePoint list with ETag-based
  incrementing to allocate sequential per-day IDs. To avoid requiring list
  write permissions for all users this client runs as, that allocation logic
  has been left commented above. The active behavior below is intentionally
  lightweight: generate a random per-request ID in the format YYYYMMDD-####.
*/

// Prevent TypeScript "declared but its value is never read" errors for
// preserved constants/functions (we intentionally keep the original logic
// commented in this file for traceability). These void references ensure the
// symbols remain in the emitted JS without changing runtime behaviour.
void COUNTER_LIST;
void COUNTER_FIELD;
void MAX_PER_DAY;
void ensureCounterList;
void ensureSubmissionsList;
void recordSubmission;

const CapaForm: React.FC<ICapaFormProps> = ({ sp, toEmail, msGraphClientFactory, aadTokenProviderFactory }) => {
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

    // Diagnostic: log Graph token scopes if AAD token provider factory is passed
    const logGraphScopes = async (aadTokenProviderFactory: any) => {
      try {
        const tp = await aadTokenProviderFactory.getTokenProvider();
        const token = await tp.getToken("https://graph.microsoft.com");

        // Decode payload
        const payload = JSON.parse(atob(token.split(".")[1]));
        console.log("Full token payload:", payload);

        const scopes: string = payload?.scp ?? "";
        const arr = scopes.split(" ").filter(Boolean);
        console.log("Scopes:", arr);

        return arr;
      } catch (err) {
        console.error("Failed to inspect token", err);
        return [] as string[];
      }
    };

    (async () => {
      try {
        if (aadTokenProviderFactory) {
          await logGraphScopes(aadTokenProviderFactory);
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
    // Attempt to create/get folders. If anything fails (400/permissions),
    // do not block the entire submit flow — return no attachments and
    // include a diagnostic entry in the console for investigation.
    try {
      await web.folders.addUsingPath(basePath).catch(() => {});
      await web.folders.addUsingPath(folderPath).catch(() => {});
    } catch (folderCreateErr) {
      console.warn('Folder creation addUsingPath failed, proceeding without uploads', folderCreateErr);
      return [];
    }

    let folder: any;
    try {
      folder = web.getFolderByServerRelativePath(folderPath);
    } catch (getFolderErr) {
      console.warn('Unable to resolve upload folder, proceeding without uploads', getFolderErr);
      return [];
    }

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

  // helper (unchanged): see what scopes we actually have
const getGraphScopes = async (ctx: any): Promise<string[]> => {
  try {
    const tp = await ctx.aadTokenProviderFactory.getTokenProvider();
    const token = await tp.getToken("https://graph.microsoft.com");
    const payload = JSON.parse(atob(token.split(".")[1]));
    const scpArr = (payload?.scp || "").split(" ").filter(Boolean);
    try {
      console.debug('getGraphScopes: decoded token payload', { payload, scp: scpArr, includesMailSend: scpArr.some((s: string) => s.toLowerCase().includes('mail.send')) });
    } catch { /* ignore logging failures */ }
    return scpArr;
  } catch { return []; }
};

// keep symbol referenced to avoid TS unused warning (we preserve helper for diagnostics)
void getGraphScopes;

const submit = async () => {
  setTriedSubmit(true);
  setSuccess(null);
  setError(null);
  if (!canSubmit) return;

  setSubmitting(true);
  try {
    const nextTrackId = await getNextDailyTrackId(sp);
    setTrackId(nextTrackId);

    const fileInfos = await uploadFilesAndGetLinks();

    // Resolve current user (for Reply-To + body)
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

    const subject = `[New_CAPA_REQUEST] - Topic: ${form.shortDescription}`;
    const body = buildHtmlBody(fileInfos, currentUser, nextTrackId);
    const replyToHeader = currentUser?.Email || SHAREPOINT_NO_REPLY_EMAIL;
    const recipients = normalizeRecipients(toEmail);
    if (!recipients?.length) {
      setError('No valid recipient configured. Please contact your administrator.');
      setSubmitting(false);
      return;
    }

    // Try Graph (delegated) so it sends AS THE USER
    let graphUsed = false;
    let graphPermissionDenied = false;
    const safeTruncate = (s?: string, n = 1400) =>
      !s ? '' : s.length > n ? `${s.slice(0, n)}... (truncated ${s.length - n} chars)` : s;

    if (msGraphClientFactory) {
      try {
  // We can't use `this.context` inside a functional component. Instead
  // show whether msGraphClientFactory is available; actual scope checks
  // will happen when the Graph call is attempted (403 handling below).
  console.debug('msGraphClientFactory present:', !!msGraphClientFactory);

        const client = await msGraphClientFactory.getClient('3');
        const toRecipients = recipients.map(r => ({ emailAddress: { address: r } }));
        const payload = {
          message: {
            subject,
            body: { contentType: 'HTML', content: body },
            toRecipients,
            replyTo: [{ emailAddress: { address: replyToHeader } }],
          },
          saveToSentItems: true
        };

        console.debug('POST /me/sendMail', {
          recipients, replyTo: replyToHeader,
          subject: subject.slice(0, 200), bodySnippet: safeTruncate(body, 800)
        });

        await client.api('/me/sendMail').post(payload);
        graphUsed = true;
      } catch (graphErr: any) {
        const status = graphErr?.status || graphErr?.statusCode || graphErr?.response?.status;
        const bodyAny = graphErr?.responseText || graphErr?.body || graphErr?.odataError || graphErr?.message;
        const bodyStr = typeof bodyAny === 'string' ? bodyAny : JSON.stringify(bodyAny || '');
        if (status === 403 || /erroraccessdenied|access is denied/i.test(bodyStr)) graphPermissionDenied = true;
        console.debug('Graph sendMail failed; status/body:', status, safeTruncate(bodyStr, 1200));
      }
    }

    // Fallback to SharePoint email (will show as no-reply)
    if (!graphUsed) {
      await (sp as unknown as SPFI & { utility: any }).utility.sendEmail({
        To: recipients,
        Subject: subject,
        Body: body,
        AdditionalHeaders: {
          'content-type': 'text/html',
          'Reply-To': replyToHeader,
        },
      });
    }

    let successMsg = `Your CAPA request (${nextTrackId}) was sent successfully.`;
    if (!graphUsed && graphPermissionDenied) {
      successMsg += ' Note: used SharePoint fallback (no-reply) because delegated Mail.Send is not available yet.';
    }
    setSuccess(successMsg);
    setShowSuccess(true);
  } catch (e: any) {
    setError(e?.message || 'Failed to submit CAPA.');
    setSubmitting(false);
  }
};



  // const submit = async () => {
  //   setTriedSubmit(true);
  //   setSuccess(null);
  //   setError(null);

  //   if (!canSubmit) return;

  //   setSubmitting(true);
  //   try {
  //     // 1) Reserve the next DAILY sequential ID (YYYYMMDD-####)
  //     const nextTrackId = await getNextDailyTrackId(sp);
  //     setTrackId(nextTrackId);

  //     // 2) Gather user, files, and build email
  //     const fileInfos = await uploadFilesAndGetLinks();

  //     // Resolve current user; fall back to SharePoint no-reply when Graph is unavailable
  //     const fallbackUser = {
  //       Title: form.requestorName?.trim() || 'SharePoint Submission',
  //       Email: SHAREPOINT_NO_REPLY_EMAIL,
  //     };

  //     let currentUser: any = fallbackUser;
  //     try {
  //       const fetchedUser = await sp.web.currentUser();
  //       if (fetchedUser) {
  //         currentUser = {
  //           ...fetchedUser,
  //           Title: fetchedUser.Title || fallbackUser.Title,
  //           Email: fetchedUser.Email || fallbackUser.Email,
  //         };
  //       }
  //     } catch (graphError) {
  //       console.warn('Graph API failed while resolving current user; using SharePoint no-reply email.', graphError);
  //     }

  //     const subject = `[New_CAPA_REQUEST] - Topic: ${form.shortDescription}`;
  //     const body = buildHtmlBody(fileInfos, currentUser, nextTrackId);
  //     const replyToHeader = currentUser?.Email || SHAREPOINT_NO_REPLY_EMAIL;

  //     // 3) Send the email
  //     const recipients = normalizeRecipients(toEmail);
  //     if (!recipients || recipients.length === 0) {
  //       console.error('No valid recipients resolved for sendEmail. toEmail property:', toEmail);
  //       setError('Failed to send CAPA notification: no valid recipient configured. Please contact your administrator.');
  //       setSubmitting(false);
  //       return;
  //     }

  //     // Prefer Graph if possible
  //     let graphUsed = false;
  //     let graphPermissionDenied = false;
  //     const safeTruncate = (s: string | undefined, n = 1400) => {
  //       if (!s) return '';
  //       return s.length > n ? `${s.slice(0, n)}... (truncated ${s.length - n} chars)` : s;
  //     };

  //     if (msGraphClientFactory) {
  //       try {
  //         console.debug('Attempting to send via Graph /me/sendMail (debug)', {
  //           currentUser: { Title: currentUser?.Title, Email: currentUser?.Email },
  //           replyToHeader,
  //           recipients,
  //           subjectSnippet: subject?.slice(0, 200),
  //           bodySnippet: safeTruncate(body, 800)
  //         });

  //         const client = await msGraphClientFactory.getClient('3');
  //         const toRecipients = recipients.map(r => ({ emailAddress: { address: r } }));
  //         const msg = {
  //           message: {
  //             subject,
  //             body: { contentType: 'HTML', content: body },
  //             toRecipients,
  //             replyTo: [{ emailAddress: { address: replyToHeader } }]
  //           },
  //           saveToSentItems: 'true'
  //         } as any;

  //         console.debug('Graph send payload (summary)', {
  //           toRecipients,
  //           replyTo: replyToHeader,
  //           subject: subject?.slice(0, 200),
  //           bodySnippet: safeTruncate(body, 800)
  //         });

  //         const graphRes = await client.api('/me/sendMail').post(msg);
  //         console.debug('Graph sendMail completed', { graphRes: graphRes || 'no-content' });
  //         graphUsed = true;
  //       } catch (graphErr: any) {
  //         try {
  //           const status = graphErr?.status || graphErr?.statusCode || (graphErr?.response && graphErr.response.status);
  //           const body = graphErr?.responseText || graphErr?.body || graphErr?.odataError || graphErr?.message;
  //           const bodyStr = typeof body === 'string' ? body : JSON.stringify(body || '');
  //           if (status === 403 || /access is denied|erroraccessdenied/i.test(bodyStr)) {
  //             graphPermissionDenied = true;
  //           }
  //           console.debug('Graph error details', { status, bodySnippet: safeTruncate(bodyStr, 1200), name: graphErr?.name, message: graphErr?.message });
  //         } catch (inner) { /* ignore */ }
  //         console.warn('Graph sendMail failed or permission not granted, falling back to sp.utility.sendEmail');
  //       }
  //     }

  //     if (!graphUsed) {
  //       try {
  //         console.debug('sendEmail - currentUser/resolved Reply-To', { currentUser, replyToHeader, recipients });
  //         await (sp as unknown as SPFI & { utility: any }).utility.sendEmail({
  //           To: recipients,
  //           Subject: subject,
  //           Body: body,
  //           AdditionalHeaders: {
  //             'content-type': 'text/html',
  //             'Reply-To': replyToHeader,
  //           },
  //         });
  //       } catch (sendErr: any) {
  //         console.error('sendEmail failed', sendErr);

  //         const safeTruncate = (s: string | undefined, n = 1400) => {
  //           if (!s) return '';
  //           return s.length > n ? `${s.slice(0, n)}... (truncated ${s.length - n} chars)` : s;
  //         };

  //         const probe: { status?: number | string; message?: string; body?: string } = {};
  //         try { probe.message = sendErr?.message || String(sendErr); } catch { probe.message = String(sendErr); }
  //         try {
  //           if (sendErr?.responseText) probe.body = sendErr.responseText;
  //           else if (sendErr?.body) probe.body = typeof sendErr.body === 'string' ? sendErr.body : JSON.stringify(sendErr.body);
  //           else if (sendErr?.odataError) probe.body = JSON.stringify(sendErr.odataError);
  //         } catch { /* ignore */ }
  //         try { probe.status = sendErr?.status || sendErr?.statusCode || (sendErr?.response && sendErr.response.status) || undefined; } catch { /* ignore */ }

  //         const accessDeniedRegex = /access is denied|e_accessdenied|0x80070005|accessdenied|403|unauthor/i;
  //         const detailLower = (probe.message || probe.body || '').toLowerCase();
  //         if (accessDeniedRegex.test(detailLower) || probe.status === 403 || probe.status === '403') {
  //           const uiMsg = `Failed to send email: Access denied (status=${probe.status || 'unknown'}). Please check credentials/permissions. CAPA id: ${nextTrackId}`;
  //           console.debug('sendEmail debug probe:', { probe, truncatedBody: safeTruncate(probe.body) });
  //           setError(uiMsg);
  //           setSubmitting(false);
  //           return;
  //         }

  //         const summary = probe.message || 'Unknown error while sending email';
  //         const bodySnippet = safeTruncate(probe.body);
  //         console.debug('sendEmail debug probe:', { probe, bodySnippet });
  //         setError(`Sending email failed: ${summary}${bodySnippet ? ` — response: ${bodySnippet}` : ''}`);
  //         setSubmitting(false);
  //         return;
  //       }
  //     }

  //     // 4) Record submission if desired (currently no-op)
  //     // await recordSubmission(sp, nextTrackId, currentUser, form.shortDescription);

  //     let successMsg = `Your CAPA request (${nextTrackId}) was sent successfully.`;
  //     if (!graphUsed && graphPermissionDenied) {
  //       successMsg += ' Note: message was sent using SharePoint fallback (no-reply) because delegated Mail.Send has not been approved for this solution.';
  //     }
  //     setSuccess(successMsg);
  //     setShowSuccess(true);
  //     // leave submitting true so success view persists
  //   } catch (e: any) {
  //     setError(e?.message || 'Failed to submit CAPA.');
  //     setSubmitting(false);
  //   }
  // };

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

