const { parseBody, requireFeature, restQuery, sendError } = require("./_supabase");
const {
  CASH_CONTROL_SETTING_KEY,
  CASH_DENOMINATIONS,
  CASH_MIN_ALERT_DENOMINATIONS,
  calculateCashTotal,
  getPreviousShiftDescriptor,
  sanitizeCashControlPayload,
  sanitizeCashControlRecord,
  sanitizeCashControlRecords,
  validateCashControlRecord,
  normalizeCashStatus,
} = require("./_cash-control");

function cleanId(value) {
  return String(value || "").trim();
}

function cleanText(value) {
  return String(value || "").trim();
}

function escapeHtml(value) {
  return String(value ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#39;");
}

function formatCashDenominationLabel(value) {
  const amount = Number(value);
  if (!Number.isFinite(amount)) return `${value}€`;
  if (Math.abs(amount - Math.round(amount)) < 0.000001) return `${Math.round(amount)}€`;
  return `${String(amount).replace(".", ",")}€`;
}

function formatCashAlertDay(value) {
  const raw = cleanText(value);
  const match = raw.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) return raw;
  const monthNames = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  const monthLabel = monthNames[Math.max(0, Number(match[2]) - 1)] || "";
  return `${match[3]}${monthLabel}`;
}

function formatCashAlertShift(record) {
  const raw = cleanText(record?.shiftName || record?.shiftId).toLowerCase();
  if (raw === "night" || raw.startsWith("night")) return "N";
  if (raw === "morning" || raw.startsWith("morning")) return "M";
  if (raw === "afternoon" || raw.startsWith("afternoon")) return "T";
  return cleanText(record?.shiftName || record?.shiftId);
}

async function sendWithResend({ to, subject, html, text }) {
  const apiKey = process.env.RESEND_API_KEY;
  const rawFrom = process.env.EMAIL_FROM;
  const replyTo = "global@lisboacentralhostel.com";
  if (!apiKey) {
    const error = new Error("Missing server environment variable: RESEND_API_KEY");
    error.statusCode = 500;
    throw error;
  }
  if (!rawFrom) {
    const error = new Error("Missing server environment variable: EMAIL_FROM");
    error.statusCode = 500;
    throw error;
  }
  const from = /<[^>]+>/.test(rawFrom) ? rawFrom : `ACCOM Tools - LCH <${rawFrom}>`;
  const response = await fetch("https://api.resend.com/emails", {
    method: "POST",
    headers: {
      Authorization: `Bearer ${apiKey}`,
      "Content-Type": "application/json",
    },
    body: JSON.stringify({ from, reply_to: replyTo, to, subject, html, text }),
  });
  const payload = await response.json().catch(() => ({}));
  if (!response.ok) {
    const error = new Error(payload?.message || payload?.error || `Email provider failed (${response.status})`);
    error.statusCode = 502;
    throw error;
  }
  return payload;
}

function findLowCashDenominations(record, settings) {
  const minCash = settings?.minCash || {};
  return CASH_MIN_ALERT_DENOMINATIONS
    .map((key) => {
      const minimum = Math.max(0, Number(minCash?.[key] || 0));
      const quantity = Math.max(0, Number(record?.denominations?.[key] || 0));
      return { key, label: formatCashDenominationLabel(key), minimum, quantity };
    })
    .filter((item) => item.quantity < item.minimum);
}

function findHighCashDenominations(record, settings) {
  const maxCashByDenomination = settings?.maxCashByDenomination || {};
  return CASH_MIN_ALERT_DENOMINATIONS
    .map((key) => {
      const maximum = Math.max(0, Number(maxCashByDenomination?.[key] || 0));
      const quantity = Math.max(0, Number(record?.denominations?.[key] || 0));
      return { key, label: formatCashDenominationLabel(key), maximum, quantity };
    })
    .filter((item) => item.maximum > 0 && item.quantity >= item.maximum);
}

function buildLowCashAlertContent(items = []) {
  const subject = items.length === 1
    ? `Notas/Moedas de ${items[0].label} abaixo de ${items[0].minimum}`
    : "Notas/Moedas abaixo do minimo configurado";
  const bodyRows = items.map((item) => `<tr>
      <td style="border:1px solid #d8d0c7;padding:6px;">${escapeHtml(item.label)}</td>
      <td style="border:1px solid #d8d0c7;padding:6px;text-align:center;">${escapeHtml(String(item.quantity))}</td>
    </tr>`).join("");
  const html = `<!doctype html><html><body style="font-family:Arial,sans-serif;color:#1f2937;">
    <p>A quantidade das seguintes notas moedas precisa de ser reforcadas:</p>
    <table style="border-collapse:collapse;min-width:280px;">
      <thead>
        <tr>
          <th style="border:1px solid #d8d0c7;padding:6px;text-align:left;">Nota/Moeda</th>
          <th style="border:1px solid #d8d0c7;padding:6px;text-align:center;">Quantidade existente</th>
        </tr>
      </thead>
      <tbody>${bodyRows}</tbody>
    </table>
  </body></html>`;
  const text = [
    "A quantidade das seguintes notas moedas precisa de ser reforcadas:",
    "",
    "Nota/Moeda | Quantidade existente",
    ...items.map((item) => `${item.label} | ${item.quantity}`),
  ].join("\n");
  return { subject, html, text };
}

async function maybeSendLowCashAlert(record, settings) {
  const recipients = Array.isArray(settings?.managerAlertEmails) ? settings.managerAlertEmails.filter(Boolean) : [];
  if (!recipients.length || !settings?.minimumCashEmailEnabled) return null;
  const lowItems = findLowCashDenominations(record, settings);
  if (!lowItems.length) return null;
  const mail = buildLowCashAlertContent(lowItems);
  return sendWithResend({ to: recipients, ...mail });
}

function buildHighCashAlertContent(record, items = []) {
  const cashTotalValue = calculateCashTotal(record?.denominations || {});
  const cashTotal = Number(cashTotalValue || 0).toFixed(2).replace(".", ",");
  const noteItems = CASH_DENOMINATIONS
    .map((item) => ({ label: formatCashDenominationLabel(item.key), quantity: Math.max(0, Number(record?.denominations?.[item.key] || 0)) }))
    .filter((item) => item.quantity > 0);
  const dayLabel = formatCashAlertDay(record?.day);
  const shiftLabel = formatCashAlertShift(record);
  const subject = `Deposito Necessario - ${dayLabel}${shiftLabel ? ` ${shiftLabel}` : ""}`;
  const tableRows = noteItems.length
    ? noteItems.map((item) => `<tr>
      <td style="border:1px solid #d8d0c7;padding:6px;">${escapeHtml(item.label)}</td>
      <td style="border:1px solid #d8d0c7;padding:6px;text-align:center;">${escapeHtml(String(item.quantity))}</td>
    </tr>`).join("")
    : `<tr>
      <td colspan="2" style="border:1px solid #d8d0c7;padding:6px;text-align:center;">-</td>
    </tr>`;
  const html = `<!doctype html><html><body style="font-family:Arial,sans-serif;color:#1f2937;">
    <p>O valor em caixa e ${escapeHtml(cashTotal)}€, existindo as seguintes notas: ${escapeHtml(noteList || "-")}.</p>
  </body></html>`;
  const text = `O valor em caixa e ${cashTotal}€, existindo as seguintes notas: ${noteList || "-"}.`;
  return { subject, html, text };
}

function buildHighCashAlertContent(record, items = []) {
  const cashTotalValue = calculateCashTotal(record?.denominations || {});
  const cashTotal = Number(cashTotalValue || 0).toFixed(2).replace(".", ",");
  const noteItems = CASH_DENOMINATIONS
    .map((item) => ({ label: formatCashDenominationLabel(item.key), quantity: Math.max(0, Number(record?.denominations?.[item.key] || 0)) }))
    .filter((item) => item.quantity > 0);
  const dayLabel = formatCashAlertDay(record?.day);
  const shiftLabel = formatCashAlertShift(record);
  const subject = `Deposito Necessario - ${dayLabel}${shiftLabel ? ` ${shiftLabel}` : ""}`;
  const tableRows = noteItems.length
    ? noteItems.map((item) => `<tr>
      <td style="border:1px solid #d8d0c7;padding:6px;">${escapeHtml(item.label)}</td>
      <td style="border:1px solid #d8d0c7;padding:6px;text-align:center;">${escapeHtml(String(item.quantity))}</td>
    </tr>`).join("")
    : `<tr>
      <td colspan="2" style="border:1px solid #d8d0c7;padding:6px;text-align:center;">-</td>
    </tr>`;
  const html = `<!doctype html><html><body style="font-family:Arial,sans-serif;color:#1f2937;">
    <p>O valor em caixa e ${escapeHtml(cashTotal)}â‚¬.</p>
    <p>Existem as seguintes notas/moedas em caixa:</p>
    <table style="border-collapse:collapse;min-width:280px;">
      <thead>
        <tr>
          <th style="border:1px solid #d8d0c7;padding:6px;text-align:left;">Nota/Moeda</th>
          <th style="border:1px solid #d8d0c7;padding:6px;text-align:center;">Quantidade existente</th>
        </tr>
      </thead>
      <tbody>${tableRows}</tbody>
    </table>
  </body></html>`;
  const text = [
    `O valor em caixa e ${cashTotal}â‚¬.`,
    "Existem as seguintes notas/moedas em caixa:",
    "",
    "Nota/Moeda | Quantidade existente",
    ...(noteItems.length ? noteItems.map((item) => `${item.label} | ${item.quantity}`) : ["- | -"]),
  ].join("\n");
  return { subject, html, text };
}

async function maybeSendHighCashAlert(record, settings) {
  const recipients = Array.isArray(settings?.managerAlertEmails) ? settings.managerAlertEmails.filter(Boolean) : [];
  if (!recipients.length || !settings?.maximumCashEmailEnabled) return null;
  const highItems = findHighCashDenominations(record, settings);
  const maximumCash = Math.max(0, Number(settings?.maximumCash || 0));
  const cashTotal = calculateCashTotal(record?.denominations || {});
  const exceedsCashLimit = maximumCash > 0 && cashTotal > maximumCash;
  if (!highItems.length && !exceedsCashLimit) return null;
  const mail = buildHighCashAlertContent(record, highItems);
  return sendWithResend({ to: recipients, ...mail });
}

function isMissingCashTableError(error) {
  const message = String(error?.message || "").toLowerCase();
  return message.includes("cash_control_records") && (
    message.includes("could not find") ||
    message.includes("schema cache") ||
    message.includes("relation") ||
    message.includes("does not exist")
  );
}

async function loadCashPayloadRow() {
  const rows = await restQuery(`app_settings?select=id,payload&setting_key=eq.${encodeURIComponent(CASH_CONTROL_SETTING_KEY)}&limit=1`, {
    method: "GET",
  });
  const row = Array.isArray(rows) && rows[0] ? rows[0] : null;
  return {
    rowId: row?.id || "",
    payload: sanitizeCashControlPayload(row?.payload || {}),
  };
}

async function saveCashPayload(rowId, payload) {
  const safe = sanitizeCashControlPayload(payload);
  if (rowId) {
    await restQuery(`app_settings?id=eq.${encodeURIComponent(rowId)}`, {
      method: "PATCH",
      body: { payload: safe, updated_at: new Date().toISOString() },
    });
    return safe;
  }
  const created = await restQuery("app_settings", {
    method: "POST",
    body: [{ setting_key: CASH_CONTROL_SETTING_KEY, payload: safe }],
  });
  return sanitizeCashControlPayload(Array.isArray(created) && created[0]?.payload ? created[0].payload : safe);
}

function mapCashTableRow(row, settings) {
  return sanitizeCashControlRecord({
    id: row?.id,
    day: row?.record_day ?? row?.day,
    shiftId: row?.shift_id,
    shiftName: row?.shift_name,
    status: row?.status,
    name: row?.name,
    denominations: row?.denominations,
    cardPos: row?.card_pos,
    cashFdm: row?.cash_fdm,
    cardFdm: row?.card_fdm,
    justification: row?.justification,
    itemCounts: row?.item_counts,
    itemJustifications: row?.item_justifications,
    createdAt: row?.created_at,
    updatedAt: row?.updated_at,
  }, settings);
}

async function loadCashTableRows(settings) {
  const rows = [];
  let cursor = "";
  while (true) {
    const page = await restQuery(`cash_control_records?select=*&order=record_day.desc,id.desc&limit=1000${cursor}`, { method: "GET" });
    if (!Array.isArray(page)) throw new Error("Could not load cash control records.");
    rows.push(...page);
    if (page.length < 1000) break;
    const last = page[page.length - 1];
    if (!last?.record_day || !last?.id) throw new Error("Could not continue loading cash control records.");
    cursor = `&or=${encodeURIComponent(`(record_day.lt.${last.record_day},and(record_day.eq.${last.record_day},id.lt.${last.id}))`)}`;
  }
  return sanitizeCashControlRecords(rows.map((row) => mapCashTableRow(row, settings)), settings);
}

async function assertCashShiftCanBeCreated(record) {
  const day = encodeURIComponent(record.day);
  const shift = encodeURIComponent(record.shiftId);
  const [duplicate, open] = await Promise.all([
    restQuery(`cash_control_records?select=id&record_day=eq.${day}&shift_id=eq.${shift}&limit=1`, { method: "GET" }),
    restQuery("cash_control_records?select=id&status=eq.O&limit=1", { method: "GET" }),
  ]);
  if (duplicate.length) {
    const error = new Error(`A cash control record for ${record.day} ${record.shiftName || record.shiftId} already exists. Refresh the page to view it.`);
    error.statusCode = 409;
    throw error;
  }
  if (open.length) {
    const error = new Error("Close the current open shift before adding a new record. Refresh the page to view it.");
    error.statusCode = 409;
    throw error;
  }
}

function buildCashTableBody(record, existing = {}) {
  return {
    id: cleanId(record.id || existing.id) || undefined,
    record_day: record.day,
    shift_id: record.shiftId,
    shift_name: record.shiftName,
    status: record.status,
    name: record.name,
    denominations: record.denominations,
    card_pos: Number(record.cardPos || 0),
    cash_fdm: Number(record.cashFdm || 0),
    card_fdm: Number(record.cardFdm || 0),
    justification: record.justification || "",
    item_counts: record.itemCounts || {},
    item_justifications: record.itemJustifications || {},
    created_at: existing.createdAt || record.createdAt || new Date().toISOString(),
    updated_at: new Date().toISOString(),
  };
}

async function createCashTableRows(records) {
  if (!Array.isArray(records) || records.length === 0) return [];
  return restQuery("cash_control_records", {
    method: "POST",
    body: records.map((record) => buildCashTableBody(record)),
    preferRepresentation: true,
  });
}

async function updateCashTableRow(id, record, existing = {}) {
  return restQuery(`cash_control_records?id=eq.${encodeURIComponent(id)}`, {
    method: "PATCH",
    body: buildCashTableBody(record, existing),
    preferRepresentation: true,
  });
}

async function loadCashMutationRecords(record, settings, { id = "", includeLatest = false } = {}) {
  const day = encodeURIComponent(record.day);
  const shift = encodeURIComponent(record.shiftId);
  const previous = getPreviousShiftDescriptor(record.day, record.shiftId, settings);
  const queries = [
    `cash_control_records?select=*&record_day=eq.${day}&shift_id=eq.${shift}&limit=1`,
    `cash_control_records?select=*&status=eq.O${id ? `&id=neq.${encodeURIComponent(id)}` : ""}&limit=1`,
  ];
  if (previous) queries.push(`cash_control_records?select=*&record_day=eq.${encodeURIComponent(previous.day)}&shift_id=eq.${encodeURIComponent(previous.shiftId)}&limit=1`);
  if (id) queries.push(`cash_control_records?select=*&id=eq.${encodeURIComponent(id)}&limit=1`);
  if (includeLatest) queries.push("cash_control_records?select=record_day&order=record_day.desc&limit=1");
  const results = await Promise.all(queries.map((path) => restQuery(path, { method: "GET" })));
  if (results.some((rows) => !Array.isArray(rows))) throw new Error("Could not load cash control validation records.");
  const latestResult = includeLatest ? results.pop() : null;
  if (includeLatest && latestResult.length) {
    const latestDay = cleanText(latestResult[0]?.record_day);
    if (!latestDay) throw new Error("Could not determine the latest cash shift.");
    const latestRows = await restQuery(`cash_control_records?select=*&record_day=eq.${encodeURIComponent(latestDay)}`, { method: "GET" });
    if (!Array.isArray(latestRows)) throw new Error("Could not load the latest cash shifts.");
    results.push(latestRows);
  }
  return sanitizeCashControlRecords(results.flat().map((row) => mapCashTableRow(row, settings)), settings);
}

function mergeCashRecord(records, input, settings, id = "") {
  const existing = records.find((row) => cleanId(row.id) === cleanId(id)) || {};
  const nextRecord = sanitizeCashControlRecord({ ...existing, ...input, id: id || input?.id || existing.id }, settings, existing);
  validateCashControlRecord(nextRecord, records, settings, { excludeId: id || nextRecord.id, isCreate: !id });
  const nextRows = [...records];
  const index = id ? nextRows.findIndex((row) => cleanId(row.id) === cleanId(id)) : -1;
  if (index >= 0) {
    nextRows[index] = {
      ...nextRecord,
      id: nextRows[index].id,
      createdAt: nextRows[index].createdAt || nextRecord.createdAt || new Date().toISOString(),
      updatedAt: new Date().toISOString(),
    };
  } else {
    nextRows.push({
      ...nextRecord,
      createdAt: nextRecord.createdAt || new Date().toISOString(),
      updatedAt: new Date().toISOString(),
    });
  }
  return sanitizeCashControlRecords(nextRows, settings);
}

async function maybeSendCashAlertEmails(record, settings) {
  const errors = [];
  try {
    await maybeSendLowCashAlert(record, settings);
  } catch (emailError) {
    errors.push(emailError.message || "Could not send minimum cash alert email.");
  }
  try {
    await maybeSendHighCashAlert(record, settings);
  } catch (emailError) {
    errors.push(emailError.message || "Could not send maximum cash alert email.");
  }
  if (!errors.length) return null;
  return { error: errors.join(" | ") };
}

async function loadRecordsAndSettings() {
  const { payload } = await loadCashPayloadRow();
  const settings = payload.settings;
  try {
    const rows = await loadCashTableRows(settings);
    return { mode: "table", settings, rows };
  } catch (error) {
    if (!isMissingCashTableError(error)) throw error;
    return { mode: "legacy", settings, rows: payload.records };
  }
}

module.exports = async function handler(req, res) {
  try {
    await requireFeature(req, "app", "cash");

    if (req.method === "GET") {
      const current = await loadRecordsAndSettings();
      res.status(200).json({ rows: current.rows, settings: current.settings });
      return;
    }

    if (req.method === "POST") {
      const body = await parseBody(req);
      const { rowId, payload } = await loadCashPayloadRow();
      const nextRecord = sanitizeCashControlRecord({ ...body, status: "O" }, payload.settings);
      let validationRows;
      try {
        validationRows = await loadCashMutationRecords(nextRecord, payload.settings, { includeLatest: true });
      } catch (error) {
        if (!isMissingCashTableError(error)) throw error;
        const nextRows = mergeCashRecord(payload.records, body, payload.settings);
        const saved = await saveCashPayload(rowId, { settings: payload.settings, records: nextRows });
        res.status(200).json({ rows: saved.records, settings: saved.settings });
        return;
      }
      validateCashControlRecord(nextRecord, validationRows, payload.settings, { isCreate: true });
      await assertCashShiftCanBeCreated(nextRecord);
      let savedRows;
      try {
        savedRows = await createCashTableRows([{
          ...nextRecord,
          createdAt: new Date().toISOString(),
          updatedAt: new Date().toISOString(),
        }]);
      } catch (error) {
        if (error?.supabasePayload?.code !== "23505" || !String(error.message || "").includes("cash_control_records_day_shift_unique")) throw error;
        const conflict = new Error(`A cash control record for ${nextRecord.day} ${nextRecord.shiftName || nextRecord.shiftId} already exists. Refresh the page to view it.`);
        conflict.statusCode = 409;
        throw conflict;
      }
      if (!Array.isArray(savedRows) || !savedRows[0]?.id) throw new Error("Cash shift was saved, but its result could not be confirmed. Refresh before retrying.");
      const record = mapCashTableRow(savedRows[0], payload.settings);
      if (req.query?.compact === "1") res.status(200).json({ record, settings: payload.settings });
      else res.status(200).json({ rows: await loadCashTableRows(payload.settings), settings: payload.settings });
      return;
    }

    if (req.method === "PUT") {
      const id = cleanId(req.query?.id);
      if (!id) {
        res.status(400).json({ error: "Record id is required." });
        return;
      }
      const body = await parseBody(req);
      const { rowId, payload } = await loadCashPayloadRow();
      let existingRows;
      try {
        existingRows = await restQuery(`cash_control_records?select=*&id=eq.${encodeURIComponent(id)}&limit=1`, { method: "GET" });
      } catch (error) {
        if (!isMissingCashTableError(error)) throw error;
        const existing = payload.records.find((row) => cleanId(row.id) === id);
        if (!existing) {
          res.status(404).json({ error: "Record not found." });
          return;
        }
        const nextRows = mergeCashRecord(payload.records, body, payload.settings, id);
        const saved = await saveCashPayload(rowId, { settings: payload.settings, records: nextRows });
        const updatedRecord = saved.records.find((row) => cleanId(row.id) === id) || null;
        let alertEmailResult = null;
        if (updatedRecord && normalizeCashStatus(existing.status) !== "C" && normalizeCashStatus(updatedRecord.status) === "C") {
          alertEmailResult = await maybeSendCashAlertEmails(updatedRecord, saved.settings);
        }
        res.status(200).json({ rows: saved.records, settings: saved.settings, alertEmailResult });
        return;
      }
      if (!Array.isArray(existingRows)) throw new Error("Could not load the cash shift.");
      const existing = existingRows[0] ? mapCashTableRow(existingRows[0], payload.settings) : null;
      if (!existing) {
        res.status(404).json({ error: "Record not found." });
        return;
      }
      const updated = sanitizeCashControlRecord({ ...existing, ...body, id: existing.id, status: body?.status ?? existing.status }, payload.settings, existing);
      const validationRows = await loadCashMutationRecords(updated, payload.settings, { id });
      validateCashControlRecord(updated, validationRows, payload.settings, { excludeId: existing.id, isCreate: false });
      const savedRows = await updateCashTableRow(existing.id, updated, existing);
      if (!Array.isArray(savedRows) || !savedRows[0]?.id) throw new Error("Cash shift update could not be confirmed. Refresh before retrying.");
      const persisted = mapCashTableRow(savedRows[0], payload.settings);
      let alertEmailResult = null;
      if (normalizeCashStatus(existing.status) !== "C" && normalizeCashStatus(persisted.status) === "C") {
        alertEmailResult = await maybeSendCashAlertEmails(persisted, payload.settings);
      }
      if (req.query?.compact === "1") res.status(200).json({ record: persisted, settings: payload.settings, alertEmailResult });
      else res.status(200).json({ rows: await loadCashTableRows(payload.settings), settings: payload.settings, alertEmailResult });
      return;
    }

    res.status(405).json({ error: "Method not allowed." });
  } catch (error) {
    sendError(res, error);
  }
};
