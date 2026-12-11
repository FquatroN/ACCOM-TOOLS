const { requireFeature, restQuery, sendError } = require('./_supabase');
const { sanitizeBiSettings } = require('./_bi-settings');
const { extractIncome } = require('./_guests-bi-ine-report');

module.exports = async function handler(req, res) {
  try {
    await requireFeature(req, 'app', 'guests-bi');
    if (req.method !== 'GET') return res.status(405).json({error:'Method not allowed.'});
    const month = String(req.query?.month || ''), property = String(req.query?.ha || '');
    if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(month) || !['H','A'].includes(property)) return res.status(400).json({error:'Select a valid month and one property.'});
    const year = Number(month.slice(0,4));
    const [configs, payrollRows, availabilityRows, financial] = await Promise.all([
      restQuery('app_settings?select=payload&setting_key=eq.bi_settings&limit=1',{method:'GET'}),
      restQuery(`guests_bi_ine_payroll?select=remuneration,charges,other&month=eq.${month}-01&limit=1`,{method:'GET'}),
      restQuery('rpc/guests_bi_ine_source_availability',{method:'POST',body:{p_month:`${month}-01`,p_ha:property}}),
      restQuery('rpc/get_bi_financial_analysis_sales_payload',{method:'POST',body:{p_year_from:year,p_year_to:year,p_cc:property}}),
    ]);
    const availability = availabilityRows?.[0] || {};
    const income = extractIncome(financial?.[0]?.rows || [], month, property, availability.drinks_complete === true, availability.occupancy_complete === true, availability.sales_present === true);
    const settings = sanitizeBiSettings(configs?.[0]?.payload || {}).ine;
    res.status(200).json({month, ha:property, settings, ...income, payroll:payrollRows?.[0] || null,
      sourceAvailability:{accommodation:income.accommodationGross !== null, drinks:income.drinksGross !== null, payroll: Boolean(payrollRows?.length)}});
  } catch (error) { sendError(res, error); }
};
