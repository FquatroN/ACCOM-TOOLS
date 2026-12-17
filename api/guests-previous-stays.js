const { parseBody, requireFeature, restQuery, sendError } = require('./_supabase');

module.exports = async function handler(req, res) {
  try {
    await requireFeature(req, 'app', 'guests');
    if (req.method !== 'POST') { res.setHeader('Allow', 'POST'); return res.status(405).json({error:'Method not allowed.'}); }
    const body = await parseBody(req);
    const ids = body?.ids;
    const uuid = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
    if (!Array.isArray(ids) || ids.length > 200 || ids.some(id => typeof id !== 'string' || !uuid.test(id))) {
      return res.status(400).json({error:'Expected up to 200 guest IDs.'});
    }
    const uniqueIds = [...new Set(ids)];
    if (!uniqueIds.length) return res.status(200).json({history:[]});
    const rows = await restQuery('rpc/guest_previous_hostel_stays', {method:'POST',body:{p_guest_ids:uniqueIds}});
    if (!Array.isArray(rows)) throw new Error('Guest history was not available.');
    const allowed = new Set(uniqueIds);
    const history = rows.filter(row => allowed.has(row.guest_id) && Number.isInteger(Number(row.previous_stays)) && Number(row.previous_stays) > 0 && /^\d{4}-\d{2}-\d{2}$/.test(row.last_checkout))
      .map(row => ({guestId:row.guest_id,count:Number(row.previous_stays),lastCheckout:row.last_checkout}));
    return res.status(200).json({history});
  } catch (error) { return sendError(res, error); }
};
