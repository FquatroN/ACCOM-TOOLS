function invalid(message) { const error = new Error(message); error.statusCode = 400; throw error; }
function parseCommunicationsSearch(query = {}) {
  const text = (value) => String(value ?? '').trim();
  const date = (value) => { const raw = text(value); if (!raw) return null; if (!/^\d{4}-\d{2}-\d{2}$/.test(raw) || Number.isNaN(Date.parse(`${raw}T00:00:00Z`)) || new Date(`${raw}T00:00:00Z`).toISOString().slice(0,10) !== raw) invalid('Invalid date.'); return raw; };
  const sort = text(query.sort) || 'date', dir = text(query.dir) || 'desc', status = text(query.status);
  if (!['date','person','category','status'].includes(sort) || !['asc','desc'].includes(dir)) invalid('Invalid sort.');
  if (!['','Open','Closed'].includes(status)) invalid('Invalid status.');
  const offsetText = text(query.offset) || '0';
  if (!/^\d+$/.test(offsetText) || Number(offsetText) > 1000000) invalid('Invalid offset.');
  const search = text(query.q); if (search.length > 500) invalid('Search text is too long.');
  const from = date(query.from), to = date(query.to);
  return {p_search:search, p_active:text(query.active) === '1', p_status:status, p_category:text(query.category), p_from:from, p_to:to, p_sort:sort, p_dir:dir, p_offset:Number(offsetText), p_limit:101};
}
module.exports = {parseCommunicationsSearch};
