function escape(value) {
  return String(value ?? '').replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;').replaceAll("'", '&#39;');
}
async function sendNightReportEmail(report, recipients, { env = process.env, fetchImpl = fetch } = {}) {
  if (!env.RESEND_API_KEY || !env.EMAIL_FROM) { const error = new Error('Email service is not configured.'); error.code = 'RESEND_REJECTED'; throw error; }
  const from = /<[^>]+>/.test(env.EMAIL_FROM) ? env.EMAIL_FROM : `ACCOM Tools - LCH <${env.EMAIL_FROM}>`;
  const groups = ['Task', 'Check', 'Other'].map(type => {
    const items = report.items.filter(item => item.type === type);
    return items.length ? `<h3>${escape(type)}</h3><ul>${items.map(item => `<li>${escape(item.text)}: ${item.checked ? '✓' : '✗'}${item.observations ? `<br>${escape(item.observations)}` : ''}</li>`).join('')}</ul>` : '';
  }).join('');
  const html = `<h2>Night Report — ${escape(report.report_date)}</h2><p>Submitted by: ${escape(report.submitted_by_email || '')}</p>${groups}`;
  const response = await fetchImpl('https://api.resend.com/emails', { method: 'POST', headers: { Authorization: `Bearer ${env.RESEND_API_KEY}`, 'Content-Type': 'application/json', 'Idempotency-Key': `night-report/${report.id}/${report.revision}` }, body: JSON.stringify({ from, to: recipients, subject: `Night Report - ${report.report_date}`, html }) });
  const payload = await response.json().catch(() => ({}));
  if (!response.ok) { const error = new Error(String(payload.message || 'Email delivery failed.')); error.code = response.status >= 400 && response.status < 500 && response.status !== 409 ? 'RESEND_REJECTED' : 'RESEND_UNCERTAIN'; throw error; }
  return payload;
}
module.exports = { sendNightReportEmail };
