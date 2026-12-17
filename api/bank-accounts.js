const { cleanText, requireFeature, restQuery, sendError } = require("./_supabase");

const MAX_ROWS = 500;
const MAX_EXPORT_ROWS = 2000;

const SOURCES = Object.freeze({
  "cgd-extrato": {
    table: "import_cgd_extrato_ordem",
    reconciliationSourceType: "import_cgd_extrato_ordem",
    dateColumn: "data",
    descriptionColumn: "descritivo",
    amountColumn: "montante",
    select: "id,data,data_valor,descritivo,montante,saldo",
  },
  "cartao-credito": {
    table: "import_cgd_cartao_credito",
    reconciliationSourceType: "import_cgd_cartao_credito",
    dateColumn: "data",
    descriptionColumn: "descricao",
    amountColumn: "valor",
    select: "id,data,data_valor,descricao,debito,credito,valor",
  },
});

function normalizeSource(value) {
  const source = cleanText(value).toLowerCase();
  return SOURCES[source] ? source : "cgd-extrato";
}

function normalizeDate(value) {
  const date = cleanText(value);
  return /^\d{4}-\d{2}-\d{2}$/.test(date) ? date : "";
}

function normalizeSort(value) {
  return cleanText(value).toLowerCase() === "asc" ? "asc" : "desc";
}

function buildQuery(source, query = {}, limit = MAX_ROWS, offset = 0) {
  const config = SOURCES[source];
  const params = [
    `select=${config.select}`,
    `order=${config.dateColumn}.${normalizeSort(query.sort)},id.${normalizeSort(query.sort)}`,
    `limit=${limit}`,
  ];
  if (offset) params.push(`offset=${offset}`);
  const dateFrom = normalizeDate(query.date_from);
  const dateTo = normalizeDate(query.date_to);
  if (dateFrom) params.push(`${config.dateColumn}=gte.${encodeURIComponent(dateFrom)}`);
  if (dateTo) params.push(`${config.dateColumn}=lte.${encodeURIComponent(dateTo)}`);
  if (query.direction === "debit") params.push(`${config.amountColumn}=lt.0`);
  if (query.direction === "credit") params.push(`${config.amountColumn}=gt.0`);

  const description = cleanText(query.description).slice(0, 160).replace(/[,%]/g, " ");
  if (description) {
    params.push(`${config.descriptionColumn}=ilike.${encodeURIComponent(`%${description}%`)}`);
  }
  return `${config.table}?${params.join("&")}`;
}

const EXPORT_SOURCES = Object.freeze({
  financial_documents: {label:'Financial Documents', select:'id,document_date,description', date:'document_date', description:'description'},
  import_fdm_accounts: {label:'FDM Accounts', select:'id,event_date,description', date:'event_date', description:'description'},
  import_cgd_cartao_credito: {label:'CGD Credit Card', select:'id,data,descricao', date:'data', description:'descricao'},
  import_cgd_extrato_ordem: {label:'CGD Bank Statement', select:'id,data,descritivo', date:'data', description:'descritivo'},
});

async function loadExportMatches(rows, source) {
  const reconciliationIds = [...new Set(rows.map(row => cleanText(row.reconciliationId)).filter(Boolean))];
  const itemGroups = await Promise.all(chunks(reconciliationIds, 50).map(async (batch) => {
    const items = [];
    for (let offset = 0;; offset += 500) {
      const ids = batch.map(encodeURIComponent).join(',');
      const page = await restQuery(`financial_reconciliation_items?select=id,reconciliation_id,source_type,source_id,amount_snapshot,created_at&reconciliation_id=in.(${ids})&order=created_at.asc,id.asc&limit=500&offset=${offset}`, {method:'GET'});
      if (!Array.isArray(page)) throw new Error('Could not load reconciliation items.');
      items.push(...page);
      if (page.length < 500) break;
    }
    return items;
  }));
  const items = itemGroups.flat();
  const lookups = await Promise.all(Object.entries(EXPORT_SOURCES).flatMap(([type, config]) => {
    const ids = [...new Set(items.filter(item => item.source_type === type).map(item => cleanText(item.source_id)).filter(Boolean))];
    return chunks(ids, 100).map(async (batch) => {
      const data = await restQuery(`${type}?select=${config.select}&id=in.(${batch.map(encodeURIComponent).join(',')})&limit=100`, {method:'GET'});
      if (!Array.isArray(data)) throw new Error('Could not load matching record details.');
      return data.map(value => [`${type}:${cleanText(value.id)}`, value]);
    });
  }));
  const details = new Map(lookups.flat());
  const byReconciliation = new Map();
  items.forEach(item => {
    const id = cleanText(item.reconciliation_id);
    if (!byReconciliation.has(id)) byReconciliation.set(id, []);
    byReconciliation.get(id).push(item);
  });
  return rows.map(row => ({...row, matches:(byReconciliation.get(cleanText(row.reconciliationId)) || [])
    .filter(item => !(item.source_type === SOURCES[source].reconciliationSourceType && cleanText(item.source_id) === cleanText(row.id)))
    .map(item => {
      const config = EXPORT_SOURCES[item.source_type];
      if (!config) throw new Error('Unknown reconciliation source.');
      const detail = details.get(`${item.source_type}:${cleanText(item.source_id)}`) || {};
      return {source:config.label,date:cleanText(detail[config.date]),description:cleanText(detail[config.description]),amount:item.amount_snapshot};
    })}));
}

async function buildExport(source, query) {
  const rows = [];
  for (let offset = 0; offset <= MAX_EXPORT_ROWS; offset += MAX_ROWS) {
    const limit = offset === MAX_EXPORT_ROWS ? 1 : MAX_ROWS;
    const page = await restQuery(buildQuery(source, query, limit, offset), {method:'GET'});
    if (!Array.isArray(page)) throw new Error('Could not load bank transactions.');
    rows.push(...page);
    if (page.length < limit) break;
  }
  const truncated = rows.length > MAX_EXPORT_ROWS;
  const enriched = await enrichWithReconciliation(rows.slice(0, MAX_EXPORT_ROWS), source, true);
  return {source,rows:await loadExportMatches(enriched, source),truncated};
}

function chunks(values, size = 100) {
  const result = [];
  for (let index = 0; index < values.length; index += size) result.push(values.slice(index, index + size));
  return result;
}

async function enrichWithReconciliation(rows, source, strict = false) {
  const config = SOURCES[source];
  const ids = [...new Set((Array.isArray(rows) ? rows : []).map((row) => cleanText(row?.id)).filter(Boolean))];
  if (!ids.length) return Array.isArray(rows) ? rows : [];

  const itemRows = [];
  for (const batch of chunks(ids)) {
    const encodedIds = batch.map((id) => encodeURIComponent(id)).join(",");
    const result = await restQuery(
      `financial_reconciliation_items?select=source_id,reconciliation_id&source_type=eq.${config.reconciliationSourceType}&source_id=in.(${encodedIds})`,
      { method: "GET" },
    );
    if (strict && !Array.isArray(result)) throw new Error('Could not load reconciliation links.');
    if (Array.isArray(result)) itemRows.push(...result);
  }

  const reconciliationIds = [...new Set(itemRows
    .map((item) => cleanText(item?.reconciliation_id || item?.reconciliationId))
    .filter(Boolean))];
  const reconciliationRows = [];
  for (const batch of chunks(reconciliationIds)) {
    const encodedIds = batch.map((id) => encodeURIComponent(id)).join(",");
    const result = await restQuery(
      `financial_reconciliations?select=id,status,difference_amount&deleted_at=is.null&id=in.(${encodedIds})`,
      { method: "GET" },
    );
    if (strict && !Array.isArray(result)) throw new Error('Could not load reconciliations.');
    if (Array.isArray(result)) reconciliationRows.push(...result);
  }

  const reconciliationById = new Map(reconciliationRows.map((row) => [cleanText(row?.id), row]));
  const reconciliationBySourceId = new Map();
  itemRows.forEach((item) => {
    const reconciliation = reconciliationById.get(cleanText(item?.reconciliation_id || item?.reconciliationId));
    const sourceId = cleanText(item?.source_id || item?.sourceId);
    if (sourceId && reconciliation) reconciliationBySourceId.set(sourceId, reconciliation);
  });

  return rows.map((row) => {
    const reconciliation = reconciliationBySourceId.get(cleanText(row?.id));
    if (!reconciliation) return row;
    return {
      ...row,
      reconciliationId: cleanText(reconciliation.id),
      reconciliationStatus: cleanText(reconciliation.status),
      reconciliationDifferenceAmount: reconciliation.difference_amount ?? reconciliation.differenceAmount,
    };
  });
}

module.exports = async function handler(req, res) {
  try {
    await requireFeature(req, "app", "bank-accounts");
    if (req.method !== "GET") {
      res.setHeader("Allow", "GET");
      res.status(405).json({ error: "Method not allowed." });
      return;
    }
    const source = normalizeSource(req.query?.source);
    if (req.query?.export === 'reconciliation') {
      await requireFeature(req, 'app', 'financial-reconciliation');
      res.status(200).json(await buildExport(source, req.query));
      return;
    }
    const rows = await restQuery(buildQuery(source, req.query), { method: "GET" });
    const result = await enrichWithReconciliation(Array.isArray(rows) ? rows : [], source);
    res.status(200).json({ source, rows: result, truncated: result.length >= MAX_ROWS });
  } catch (error) {
    sendError(res, error);
  }
};
