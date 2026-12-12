const PROPERTY_FIELDS = ['establishmentId', 'cae', 'activity', 'category', 'noGuestMovement', 'seasonalOperation', 'roomsAvailable', 'individualBeds', 'doubleBeds', 'roomsUsed', 'personnel'];

function sanitizeIneSettings(source = {}) {
  const properties = {};
  for (const property of ['H', 'A']) {
    const raw = source?.properties?.[property] || {};
    properties[property] = Object.fromEntries(PROPERTY_FIELDS.map((field) => [field, raw[field] ?? null]));
  }
  return { properties, payrollAllocation: { H: source?.payrollAllocation?.H ?? 50, A: source?.payrollAllocation?.A ?? 50 } };
}

function validateIneSettings(settings) {
  const { H, A } = settings.payrollAllocation;
  if ([H, A].some((value) => value === '' || !Number.isFinite(Number(value)) || Number(value) < 0 || Number(value) > 100) || Math.abs(Number(H) + Number(A) - 100) > 1e-8) throw new Error('Payroll allocation must add up to 100%.');
  for (const property of Object.values(settings.properties)) {
    for (const field of ['roomsAvailable', 'individualBeds', 'doubleBeds', 'roomsUsed', 'personnel']) {
      const value = property[field];
      if (value !== null && value !== '' && (!Number.isInteger(Number(value)) || Number(value) < 0)) throw new Error(`${field} must be a non-negative integer.`);
    }
  }
}

function buildIneReportValues({settings, month, property, openingDays, accommodationGross, drinksGross, payroll}) {
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(month) || !['H','A'].includes(property)) throw new Error('Invalid month or property.');
  const [year, monthNumber] = month.split('-').map(Number);
  const days = new Date(Date.UTC(year, monthNumber, 0)).getUTCDate();
  const chosenDays = openingDays == null || openingDays === '' ? days : Number(openingDays);
  if (!Number.isInteger(chosenDays) || chosenDays < 0 || chosenDays > days) throw new Error('Invalid opening days.');
  const net = (value, vat) => value == null || value === '' ? null : Number(value) / vat;
  const accommodation = net(accommodationGross, 1.06);
  const drinks = property === 'A' ? 0 : net(drinksGross, 1.23);
  const fraction = Number(settings.payrollAllocation[property]) / 100;
  const allocated = (value) => value == null || value === '' ? null : Number(value) * fraction;
  const remuneration = allocated(payroll?.remuneration), charges = allocated(payroll?.charges), other = allocated(payroll?.other);
  return { propertySettings: settings.properties[property], openingDays: chosenDays, accommodation, drinks,
    revenueTotal: accommodation == null || drinks == null ? null : accommodation + drinks,
    payroll: { remuneration, charges, other, total: [remuneration, charges, other].every((v) => v == null) ? null : (remuneration ?? 0) + (charges ?? 0) + (other ?? 0) } };
}

module.exports = { sanitizeIneSettings, validateIneSettings, buildIneReportValues };
