const { parseBody, requireFeature, restQuery, sendError } = require('./_supabase');
const { validatePayrollMonths } = require('../ine-payroll');

module.exports = async function handler(req, res) {
  try {
    await requireFeature(req, 'settings', 'bi-settings');
    if (req.method === 'GET') {
      const rows = await restQuery('guests_bi_ine_payroll?select=month,remuneration,charges,other&order=month.desc', {method:'GET'});
      res.status(200).json({months: (rows || []).map((row) => ({...row, month: row.month.slice(0,7)}))});
      return;
    }
    if (req.method === 'PUT') {
      const body = await parseBody(req);
      let months;
      try { months = validatePayrollMonths(body?.months); } catch (error) { error.statusCode = 400; throw error; }
      await restQuery('rpc/replace_guests_bi_ine_payroll', {method:'POST', body:{p_months:months}});
      res.status(200).json({updated:months.length});
      return;
    }
    res.status(405).json({error:'Method not allowed.'});
  } catch (error) { sendError(res, error); }
};
