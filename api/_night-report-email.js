function escape(value) {
  return String(value ?? '').replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;').replaceAll("'", '&#39;');
}
async function sendNightReportEmail(report, recipients, { env = process.env, fetchImpl = fetch } = {}) {
  if (!env.RESEND_API_KEY || !env.EMAIL_FROM) { const error = new Error('Email service is not configured.'); error.code = 'RESEND_REJECTED'; throw error; }
  const from = /<[^>]+>/.test(env.EMAIL_FROM) ? env.EMAIL_FROM : `ACCOM Tools - LCH <${env.EMAIL_FROM}>`;
  const groups = ['Task', 'Check', 'Other'].map(type => {
    const items = report.items.filter(item => item.type === type);
    const cell = 'border:1px solid #d1d5db;padding:8px;text-align:left;vertical-align:top;';
    return items.length ? `<h3>${escape(type)}</h3><table style="border-collapse:collapse;width:100%;"><thead><tr><th style="${cell}">Task</th><th style="${cell}">Done</th><th style="${cell}">Observations</th></tr></thead><tbody>${items.map(item => `<tr><td style="${cell}">${escape(item.text)}</td><td style="${cell}">${item.checked ? '✓' : '✗'}</td><td style="${cell}">${escape(item.observations || '').replace(/\r\n|\r|\n/g, '<br>')}</td></tr>`).join('')}</tbody></table>` : '';
  }).join('');
  const html = `<h2>Night Report — ${escape(report.report_date)}</h2><p>Name: ${escape(report.reporter_name || '-')}</p><p>Submitted by: ${escape(report.submitted_by_email || '')}</p>${groups}`;
  const response = await fetchImpl('https://api.resend.com/emails', { method: 'POST', headers: { Authorization: `Bearer ${env.RESEND_API_KEY}`, 'Content-Type': 'application/json', 'Idempotency-Key': `night-report/${report.id}/${report.revision}` }, body: JSON.stringify({ from, to: recipients, subject: `Night Report - ${report.report_date}`, html }) });
  const payload = await response.json().catch(() => ({}));
  if (!response.ok) { const error = new Error(String(payload.message || 'Email delivery failed.')); error.code = response.status >= 400 && response.status < 500 && response.status !== 409 ? 'RESEND_REJECTED' : 'RESEND_UNCERTAIN'; throw error; }
  return payload;
}
module.exports = { sendNightReportEmail };
