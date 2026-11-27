const TYPES = ["Task", "Check", "Other"];
const INITIAL = {
  Task: [
    "Noshows cancelados – indicar números",
    "Noshows booking e expedia cancelados nos backoffices respetivos",
    "Quadro da receção atualizado",
    "Emails de agradecimento para hostel",
    "Emails de agradecimento para apartamentos",
    "Enviar email de boas vindas hostel",
    "Tratar releases do dia",
    "Pão e Bolos recebidos da panificação mecânica",
    "Pequeno Almoço colocado",
    "Cobrar cartões virtuais booking, expedia, agoda e edreams (hostel e apartamentos)",
  ],
  Check: [
    "Emails respondidos no dia verificados",
    "Transfers marcados no dia corretos (email correto, google drive e charge)",
    "Tours marcados no dia corretos (cityaccess/plataforma empresa, e charge na reserva)",
    "Verificar valor FDM corresponde ao Fact (excel controlo)",
    "Diferenças existentes na lavandaria recebida no dia anterior (colocar enviados e recebidos)",
  ],
  Other: ["Comportamentos incorretos a reportar", "Outros temas a reportar (manutenção, etc..)"],
};
const DEFAULT_NIGHT_REPORT_SETTINGS = {
  recipients: [],
  items: TYPES.flatMap(type => INITIAL[type].map((text, index) => ({ id: `${type.toLowerCase()}-${index + 1}`, type, text, observationsRequired: false }))),
};

function error(message) { const result = new Error(message); result.statusCode = 400; return result; }
function clean(value) { return String(value ?? "").trim(); }
function normalizeNightReportSettings(input = {}) {
  const rawRecipients = Array.isArray(input.recipients) ? input.recipients : clean(input.recipients).split(/[\n,;]/);
  const recipients = [...new Set(rawRecipients.map(value => clean(value).toLowerCase()).filter(Boolean))];
  if (recipients.some(value => !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(value))) throw error("Invalid email address.");
  if (!Array.isArray(input.items)) throw error("Items must be a list.");
  const seen = new Set();
  const items = input.items.map(item => {
    const id = clean(item?.id), type = clean(item?.type), text = clean(item?.text);
    if (!id || seen.has(id)) throw error("Task IDs must be unique.");
    seen.add(id);
    if (!TYPES.includes(type)) throw error("Invalid task type.");
    if (!text) throw error("Task text is required.");
    return { id, type, text, observationsRequired: item.observationsRequired === true };
  });
  if (!items.length) throw error("At least one task is required.");
  return { recipients, items };
}
function validateNightReportItems(items, submitting = false) {
  if (!Array.isArray(items) || !items.length) throw error("At least one task is required.");
  return items.map(item => {
    if (submitting && item?.checked !== true) throw error("Every task must be checked.");
    const observations = clean(item?.observations);
    if (submitting && item?.observationsRequired && !observations) throw error("Required observations are missing.");
    return { ...item, checked: item?.checked === true, observations };
  });
}
function lisbonDate(date = new Date()) {
  const parts = new Intl.DateTimeFormat("en-CA", { timeZone: "Europe/Lisbon", year: "numeric", month: "2-digit", day: "2-digit" }).formatToParts(date);
  return ["year", "month", "day"].map(type => parts.find(part => part.type === type)?.value).join("-");
}
function validateReportDate(value) {
  const date = clean(value);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw error("Invalid report date.");
  const parsed = new Date(`${date}T00:00:00Z`);
  if (Number.isNaN(parsed.getTime()) || parsed.toISOString().slice(0, 10) !== date) throw error("Invalid report date.");
  return date;
}
function mergeNightReportAnswers(snapshot, answers, submitting = false) {
  if (!Array.isArray(snapshot) || !Array.isArray(answers) || answers.length !== snapshot.length) throw error("All tasks are required.");
  const map = new Map(answers.map(item => [clean(item?.id), item]));
  if (map.size !== snapshot.length || snapshot.some(item => !map.has(clean(item.id)))) throw error("Task list does not match the report.");
  return validateNightReportItems(snapshot.map(item => ({ ...item, checked: map.get(item.id).checked, observations: map.get(item.id).observations })), submitting);
}
module.exports = { DEFAULT_NIGHT_REPORT_SETTINGS, normalizeNightReportSettings, validateNightReportItems, lisbonDate, validateReportDate, mergeNightReportAnswers };
