"use strict";
const { cleanText, parseBody, requireFeature, restQuery, sendError } = require("./_supabase");
const { analyzeCandidateBatch } = require("./_reconciliation-ai");
const UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const AI_FAILURE_MESSAGES = Object.freeze({
  missing_api_key: "The OpenAI API key is not configured.",
  provider_authentication: "OpenAI authentication failed. Check the API key and its permissions.",
  provider_rate_limit: "OpenAI returned a rate limit or usage limit. Try again later or check the account limits.",
  provider_request: "OpenAI rejected the analysis request. Check the configured model and request settings.",
  provider_unavailable: "The AI provider is currently unavailable. Try again later.",
  provider_timeout: "The AI provider request timed out. Try again.",
  provider_network: "The app could not connect to the AI provider. Try again.",
  provider_incomplete: "The AI provider returned an incomplete analysis. Try again.",
  provider_invalid_response: "The AI provider returned an invalid response. Try again.",
  invalid_candidate: "The candidate data could not be prepared for AI analysis.",
});
const AI_RESPONSE_ISSUES = Object.freeze({
  decision_count_mismatch: "The AI returned an incomplete list of decisions, even after retrying.",
  unknown_id: "The AI returned an unrecognized candidate, even after retrying.",
  duplicate_id: "The AI returned a duplicate candidate, even after retrying.",
  provider_refusal: "The AI provider declined the analysis request.",
  response_json: "The AI provider returned an unreadable response.",
  response_envelope: "The AI provider returned an unexpected response format.",
  response_content: "The AI provider returned an unexpected response format.",
  decision_json: "The AI provider returned unreadable decisions.",
  decision_envelope: "The AI provider returned an unexpected decision format.",
  decision_shape: "The AI provider returned an unexpected decision format.",
  decision_value: "The AI provider returned an invalid decision or explanation.",
});

function logFailure(category, providerStatus, issue) {
  const details = { category };
  if (Number.isInteger(providerStatus) && providerStatus >= 100 && providerStatus <= 599) details.providerStatus = providerStatus;
  if (category === "provider_invalid_response" && typeof issue === "string" && Object.hasOwn(AI_RESPONSE_ISSUES, issue)) details.issue = issue;
  console.error("AI reconciliation diagnostic", details);
}

function badRequest() {
  const error = new Error("Invalid AI reconciliation request.");
  error.statusCode = 400;
  return error;
}

function publicSettings(value) {
  if (!value || typeof value.enabled !== "boolean" || typeof value.allow_manual_execution !== "boolean" ||
      value.include_in_scheduled_batch !== false || !Number.isInteger(value.max_difference_days) ||
      value.max_difference_days < 0 || value.max_difference_days > 90 || !/^\d+(?:\.\d{1,2})?$/.test(String(value.difference_allowed))) {
    throw new Error("Invalid AI reconciliation settings state.");
  }
  return { enabled: value.enabled, allowManualExecution: value.allow_manual_execution,
    includeInScheduledBatch: false, maxDifferenceDays: value.max_difference_days, differenceAllowed: String(value.difference_allowed) };
}

module.exports = async function handler(req, res) {
  try {
    const area = req.method === "PUT" || (req.method === "GET" && req.query?.view === "settings") ? "settings" : "app";
    const auth = await requireFeature(req, area, "financial-reconciliation");
    const actor = cleanText(auth.user?.email) || cleanText(auth.user?.id);
    if (!actor || !cleanText(auth.access?.profile?.id)) {
      const error = new Error("You do not have permission for this feature."); error.statusCode = 403; throw error;
    }
    if (req.method === "GET") {
      if (!new Set(["settings", "rule"]).has(req.query?.view)) throw badRequest();
      const rows = await restQuery("financial_reconciliation_ai_rule_settings?id=eq.true&select=enabled,allow_manual_execution,include_in_scheduled_batch,max_difference_days,difference_allowed");
      if (!Array.isArray(rows) || rows.length !== 1) throw new Error("Invalid AI reconciliation settings state.");
      return res.status(200).json(publicSettings(rows[0]));
    }
    if (req.method === "PUT") {
      const settings = await parseBody(req);
      if (!settings || Object.keys(settings).length !== 4 || Object.keys(settings).some(key => !["enabled", "allowManualExecution", "maxDifferenceDays", "differenceAllowed"].includes(key)) ||
          typeof settings.enabled !== "boolean" || typeof settings.allowManualExecution !== "boolean" || !Number.isInteger(settings.maxDifferenceDays) ||
          settings.maxDifferenceDays < 0 || settings.maxDifferenceDays > 90 || !/^\d+(?:\.\d{1,2})?$/.test(String(settings.differenceAllowed)) ||
          Number(settings.differenceAllowed) > 999999999999.99) throw badRequest();
      const result = await restQuery("rpc/update_financial_reconciliation_ai_rule", { method: "POST", body: {
        p_actor: actor, p_enabled: settings.enabled, p_allow_manual: settings.allowManualExecution,
        p_days: settings.maxDifferenceDays, p_difference: settings.differenceAllowed,
      } });
      return res.status(200).json(publicSettings(result));
    }
    if (req.method !== "POST") { res.setHeader("Allow", "GET, PUT, POST"); return res.status(405).json({ error: "Method not allowed." }); }
    const body = await parseBody(req);
    if (body && body.action === "execute") {
      if (!UUID.test(body.proposalId || "") || (body.comment !== undefined && (typeof body.comment !== "string" || body.comment.length > 1000)) ||
          Object.keys(body).some(key => !["action", "proposalId", "comment"].includes(key))) throw badRequest();
      const result = await restQuery("rpc/execute_financial_reconciliation_ai_proposal", {
        method: "POST", body: { p_candidate_id: body.proposalId, p_actor: actor, p_comment: cleanText(body.comment) || null },
      });
      if (!result || result.status !== "completed" || !UUID.test(result.reconciliationId || "")) throw new Error("Invalid AI execution result.");
      return res.status(200).json({ status: result.status, reconciliationId: result.reconciliationId });
    }
    if (!body || body.action !== "analyze" || !UUID.test(body.clientRequestId || "") ||
        Object.keys(body).some(key => !["action", "clientRequestId"].includes(key))) throw badRequest();
    const analysis = await restQuery("rpc/create_financial_reconciliation_ai_analysis", {
      method: "POST", body: { p_actor: actor, p_request_id: body.clientRequestId },
    });
    if (analysis?.status === "ready" && UUID.test(analysis.runId || "") && Array.isArray(analysis.proposals)) {
      return res.status(200).json(analysis);
    }
    if (!analysis || !UUID.test(analysis.runId || "") || !Array.isArray(analysis.candidates) || analysis.candidates.length > 1000) throw new Error("Invalid AI analysis state.");
    const candidates = analysis.candidates.map(c => ({
      id: c.id, documentId: c.document_id, bankId: c.bank_id,
      documentDate: c.document_date, bankDate: c.bank_date, documentAmount: c.document_amount, bankAmount: c.bank_amount,
      supplier: c.supplier, documentNumber: c.document_number, documentDescription: c.document_description, bankDescription: c.bank_description,
    }));
    const pages = [];
    for (let offset = 0; offset < candidates.length; offset += 100) pages.push(candidates.slice(offset, offset + 100));
    const decisions = (await Promise.all(pages.map(page => analyzeCandidateBatch({ candidates: page, apiKey: process.env.OPENAI_API_KEY, model: process.env.OPENAI_MODEL || "gpt-5" })))).flat();
    const output = await restQuery("rpc/finish_financial_reconciliation_ai_analysis", {
      method: "POST", body: { p_run_id: analysis.runId, p_actor: actor, p_decisions: decisions.map(d => ({
        id: d.id, decision: d.status === "proposed" ? "match" : d.status === "ambiguous" ? "uncertain" : "no_match", reason: d.reason,
      })) },
    });
    return res.status(200).json(output);
  } catch (error) {
    if (error.supabasePayload) {
      const limitReached = error.supabasePayload.message === "AI candidate limit exceeded; analysis was not performed.";
      logFailure(limitReached ? "candidate_limit" : "database_error");
      const safe = new Error(limitReached
        ? "AI candidate limit exceeded (1,000 pairs); analysis was not performed."
        : "AI reconciliation state changed or could not be processed. Refresh and try again.");
      safe.statusCode = 409;
      return sendError(res, safe);
    }
    if (typeof error.aiFailureCode === "string" && Object.hasOwn(AI_FAILURE_MESSAGES, error.aiFailureCode)) {
      const issue = error.aiFailureCode === "provider_invalid_response" && typeof error.aiResponseIssue === "string" && Object.hasOwn(AI_RESPONSE_ISSUES, error.aiResponseIssue) ? error.aiResponseIssue : "";
      logFailure(error.aiFailureCode, error.providerStatus, issue);
      const safe = new Error(`${issue ? AI_RESPONSE_ISSUES[issue] : AI_FAILURE_MESSAGES[error.aiFailureCode]} No proposals were created.`);
      safe.statusCode = 500;
      return sendError(res, safe);
    }
    if (!error.statusCode || error.statusCode >= 500) {
      logFailure("unexpected");
      const safe = new Error("AI reconciliation could not be completed; no unreviewed matches were executed."); safe.statusCode = 500;
      return sendError(res, safe);
    }
    return sendError(res, error);
  }
};
