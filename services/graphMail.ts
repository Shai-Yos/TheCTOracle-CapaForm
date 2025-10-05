// graphMail.ts
export type MailAttachment = {
  name: string;
  contentBytes: string; // base64
  '@odata.type'?: '#microsoft.graph.fileAttachment';
};

export async function sendMailWithBearerToken(
  accessToken: string,
  to: string[],
  subject: string,
  htmlBody: string,
  attachments?: MailAttachment[]
) {
  const payload: any = {
    message: {
      subject,
      body: { contentType: "HTML", content: htmlBody },
      toRecipients: to.map(a => ({ emailAddress: { address: a } })),
      attachments: attachments?.map(a => ({
        '@odata.type': a['@odata.type'] || '#microsoft.graph.fileAttachment',
        name: a.name,
        contentBytes: a.contentBytes,
      })),
    },
    saveToSentItems: true,
  };

  const res = await fetch("https://graph.microsoft.com/v1.0/me/sendMail", {
    method: "POST",
    headers: { Authorization: `Bearer ${accessToken}`, "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });

  if (!res.ok) {
    const text = await res.text().catch(() => "");
    throw new Error(`Graph sendMail failed: ${res.status} ${res.statusText} – ${text}`);
  }
}
