const { cleanText, parseBody, requireAssignedFeature, restQuery, sendError } = require('./_supabase');
const { lisbonDate, validateReportDate, mergeNightReportAnswers } = require('./_night-report');
const { loadNightReportSettings } = require('./night-report-settings');
const { deliverNightReport } = require('./_night-report-delivery');

const SELECT = 'id,report_date,reporter_name,status,items,revision,submitted_by_user_id,submitted_by_email,submitted_at,created_at,updated_at';
function invalid(message, status = 400) { const error = new Error(message); error.statusCode = status; return error; }

module.exports = async function handler(req, res) {
  try {
    const { user } = await requireAssignedFeature(req, 'app', 'night-report');
    if (req.method === 'GET') {
      const rows = await restQuery(`night_reports?select=${SELECT}&order=report_date.desc`, { method: 'GET' });
      const deliveries = await restQuery('night_report_deliveries?select=report_id,revision,status,last_error&order=updated_at.desc', { method: 'GET' });
      const history = (rows || []).filter(row => row.status === 'submitted').map(row => ({ ...row, delivery: (deliveries || []).find(entry => entry.report_id === row.id && entry.revision === row.revision) || null }));
      return res.status(200).json({ openReport: (rows || []).find(row => row.status === 'open') || null, history });
    }
    if (req.method === 'POST') {
      const body = await parseBody(req);
      const settings = await loadNightReportSettings();
      const row = { report_date: body.reportDate ? validateReportDate(body.reportDate) : lisbonDate(), status: 'open', items: settings.items.map(item => ({ ...item, checked: false, observations: '' })) };
      const created = await restQuery(`night_reports?select=${SELECT}`, { method: 'POST', body: row, preferRepresentation: true });
      return res.status(201).json({ report: created?.[0] });
    }
    if (req.method === 'PUT') {
      const id = cleanText(req.query?.id);
      if (!/^[0-9a-f-]{36}$/i.test(id)) throw invalid('Invalid report ID.');
      const body = await parseBody(req);
      const rows = await restQuery(`night_reports?select=${SELECT}&id=eq.${encodeURIComponent(id)}&limit=1`, { method: 'GET' });
      const existing = rows?.[0];
      if (!existing) throw invalid('Report not found.', 404);
      if (!body.updatedAt || body.updatedAt !== existing.updated_at) throw invalid('The report changed. Refresh and try again.', 409);
      const action = cleanText(body.action);
      const now = new Date().toISOString();
      let patch;
      if (action === 'retry-email') {
        if (existing.status !== 'submitted') throw invalid('Only submitted reports can retry email.', 409);
        const delivery = await deliverNightReport(id, existing.revision, { confirmedOldUncertain: body.confirmedOldUncertain === true });
        return res.status(200).json({ report: existing, delivery });
      }
      if (action === 'reopen') {
        if (existing.status !== 'submitted') throw invalid('Only submitted reports can be reopened.', 409);
        patch = { status: 'open', updated_at: now };
      } else {
        if (existing.status !== 'open' || !['save', 'submit'].includes(action)) throw invalid('This report cannot be updated.', 409);
        patch = { report_date: validateReportDate(body.reportDate), reporter_name: cleanText(body.reporterName), items: mergeNightReportAnswers(existing.items, body.items, action === 'submit'), updated_at: now };
        if (action === 'submit') {
          if (!patch.reporter_name) throw invalid('Name is required before submitting.');
          const settings = await loadNightReportSettings();
          if (!settings.recipients.length) throw invalid('Configure at least one recipient before submitting.');
          const report = await restQuery('rpc/submit_night_report', { method: 'POST', body: { p_id: id, p_updated_at: existing.updated_at, p_report_date: patch.report_date, p_items: patch.items, p_user_id: user.id, p_email: cleanText(user.email).toLowerCase(), p_recipients: settings.recipients, p_reporter_name: patch.reporter_name } });
          if (!report) throw invalid('The report changed. Refresh and try again.', 409);
          const delivery = await deliverNightReport(id, report.revision);
          return res.status(200).json({ report, delivery });
        }
      }
      const updated = await restQuery(`night_reports?id=eq.${encodeURIComponent(id)}&updated_at=eq.${encodeURIComponent(existing.updated_at)}&status=eq.${existing.status}&select=${SELECT}`, { method: 'PATCH', body: patch, preferRepresentation: true });
      if (!updated?.length) throw invalid('The report changed. Refresh and try again.', 409);
      return res.status(200).json({ report: updated[0] });
    }
    return res.status(405).json({ error: 'Method not allowed.' });
  } catch (error) { return sendError(res, error); }
};
