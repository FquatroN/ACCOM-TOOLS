(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.FinancialReconciliationAiUi = factory();
})(typeof globalThis === "object" ? globalThis : this, function () {
  "use strict";
  const escape = value => String(value ?? "").replace(/[&<>"']/g, character => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[character]);
  function cents(value) {
    const match = /^(-?)(\d+)(?:\.(\d{1,2}))?$/.exec(String(value));
    if (!match) return null;
    const amount = BigInt(match[2]) * 100n + BigInt((match[3] || "").padEnd(2, "0"));
    return match[1] ? -amount : amount;
  }
  function renderProposal(proposal) {
    const documentAmount = cents(proposal.document_amount);
    const bankAmount = cents(proposal.bank_amount);
    const difference = documentAmount === null || bankAmount === null ? null : documentAmount + bankAmount;
    const magnitude = difference === null ? null : difference < 0n ? -difference : difference;
    const differenceText = magnitude === null ? "Unavailable" : `${difference < 0n ? "-" : ""}${magnitude / 100n}.${String(magnitude % 100n).padStart(2, "0")} €`;
    const executable = proposal.status === "proposed" && difference !== null;
    const action = executable ? `<label>Comment${difference !== 0n ? " (required for difference)" : " (optional)"}<input data-ai-comment maxlength="1000" ${difference !== 0n ? "required" : ""}></label><button type="button" data-ai-execute="${escape(proposal.id)}" data-ai-comment-required="${difference !== 0n}">Execute</button>` : "";
    return `<article class="financial-reconciliation-automation-proposal"><div class="financial-reconciliation-automation-proposal-meta"><strong>${escape(proposal.status)}</strong><span>Difference ${escape(differenceText)}</span>${action}</div><div class="financial-reconciliation-automation-proposal-records"><p><strong>Financial document:</strong> ${escape(proposal.supplier)} · ${escape(proposal.document_number)} · ${escape(proposal.document_date)} · ${escape(proposal.document_amount)} €<br>${escape(proposal.document_description)}</p><p><strong>Bank account:</strong> ${escape(proposal.bank_date)} · ${escape(proposal.bank_amount)} €<br>${escape(proposal.bank_description)}</p><p><strong>AI explanation:</strong> ${escape(proposal.reason)}</p></div></article>`;
  }
  async function executeProposal(proposal, comment, send) {
    const documentAmount = cents(proposal?.document_amount);
    const bankAmount = cents(proposal?.bank_amount);
    const message = String(comment ?? "").trim();
    if (proposal?.status !== "proposed" || !proposal.id || documentAmount === null || bankAmount === null ||
        (documentAmount + bankAmount !== 0n && !message) || message.length > 1000) {
      throw new Error("Review the proposal and provide a comment for any nonzero difference.");
    }
    return send({ action: "execute", proposalId: proposal.id, comment: message });
  }
  return { renderProposal, executeProposal };
});
