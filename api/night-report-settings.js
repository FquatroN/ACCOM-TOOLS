const { parseBody, requireAssignedFeature, restQuery, sendError } = require('./_supabase');
const { DEFAULT_NIGHT_REPORT_SETTINGS, normalizeNightReportSettings } = require('./_night-report');

async function loadNightReportSettings() {
  const rows = await restQuery('night_report_settings?select=payload&id=eq.true&limit=1', { method: 'GET' });
  return rows?.[0]?.payload ? normalizeNightReportSettings(rows[0].payload) : structuredClone(DEFAULT_NIGHT_REPORT_SETTINGS);
}

module.exports = async function handler(req, res) {
  try {
    await requireAssignedFeature(req, 'settings', 'night-report');
    if (req.method === 'GET') return res.status(200).json({ settings: await loadNightReportSettings() });
    if (req.method === 'PUT') {
      const body = await parseBody(req);
      const settings = normalizeNightReportSettings(body.settings);
      await restQuery('night_report_settings?on_conflict=id', { method: 'POST', body: { id: true, payload: settings, updated_at: new Date().toISOString() }, prefer: 'resolution=merge-duplicates' });
      return res.status(200).json({ settings });
    }
    return res.status(405).json({ error: 'Method not allowed.' });
  } catch (error) { return sendError(res, error); }
};
module.exports.loadNightReportSettings = loadNightReportSettings;
