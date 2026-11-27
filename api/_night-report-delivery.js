const { restQuery: defaultRestQuery } = require('./_supabase');
const { sendNightReportEmail } = require('./_night-report-email');

async function deliverNightReport(reportId, revision, { restQuery = defaultRestQuery, send = sendNightReportEmail, confirmedOldUncertain = false } = {}) {
  const path = `night_report_deliveries?report_id=eq.${encodeURIComponent(reportId)}&revision=eq.${Number(revision)}`;
  const now = new Date().toISOString();
  const staleBefore = new Date(Date.now() - 5 * 60 * 1000).toISOString();
  const safeAfter = new Date(Date.now() - 23 * 60 * 60 * 1000).toISOString();
  const claimFilter = `(status.in.(pending,failed),and(status.eq.sending,claimed_at.lt.${staleBefore}${confirmedOldUncertain ? '' : `,claimed_at.gt.${safeAfter}`}))`;
  const claimed = await restQuery(`${path}&or=${encodeURIComponent(claimFilter)}&select=*`, { method: 'PATCH', body: { status: 'sending', claimed_at: now, updated_at: now }, preferRepresentation: true });
  const delivery = claimed?.[0];
  if (!delivery) return { status: 'unavailable' };
  let result;
  try {
    result = await send(delivery.report_snapshot, delivery.recipients);
  } catch (error) {
    if (error?.code !== 'RESEND_REJECTED') return { status: 'uncertain', error: 'Delivery could not be confirmed. Check Resend before retrying.' };
    await restQuery(`${path}&status=eq.sending&claimed_at=eq.${encodeURIComponent(now)}`, { method: 'PATCH', body: { status: 'failed', last_error: String(error?.message || 'Delivery failed').slice(0, 500), updated_at: new Date().toISOString() } });
    return { status: 'failed', error: String(error?.message || 'Delivery failed') };
  }
  try {
    await restQuery(`${path}&status=eq.sending&claimed_at=eq.${encodeURIComponent(now)}`, { method: 'PATCH', body: { status: 'sent', provider_id: String(result?.id || ''), last_error: '', updated_at: new Date().toISOString() } });
    return { status: 'sent' };
  } catch {
    return { status: 'uncertain', error: 'Email accepted, but delivery status could not be saved. Check before retrying.' };
  }
}
module.exports = { deliverNightReport };
