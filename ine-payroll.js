(function (root, factory) {
  const api = factory();
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.InePayroll = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  const keys = ['remuneration', 'charges', 'other'];
  function validatePayrollMonths(months) {
    if (!Array.isArray(months) || !months.length) throw new Error('No payroll months found.');
    const seen = new Set();
    return months.map((row) => {
      if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(row.month || '')) throw new Error('Invalid month.');
      if (seen.has(row.month)) throw new Error('Duplicate month.');
      seen.add(row.month);
      const clean = { month: row.month };
      for (const key of keys) {
        const value = row[key];
        if (value === null || value === undefined || value === '') clean[key] = null;
        else if (typeof value !== 'number' || !Number.isFinite(value) || value < 0) throw new Error('Invalid payroll value.');
        else clean[key] = value;
      }
      if (keys.every((key) => clean[key] === null)) throw new Error('A month must contain a payroll value.');
      return clean;
    });
  }
  function parseInePayrollGrid(grid) {
    const findRow = (pattern) => {
      const rows = grid.filter((row) => row.some((value) => typeof value === 'string' && pattern.test(value)));
      if (rows.length !== 1) throw new Error(rows.length ? 'Duplicate account label.' : 'Missing account label.');
      return rows[0];
    };
    const rows = [findRow(/631\s*\+\s*632/),findRow(/635\s*\+\s*636/),findRow(/633\s*\+\s*634\s*\+\s*637\s*\+\s*638/)];
    const header = grid[3] || [];
    const allMonths = new Set(), months = [];
    header.forEach((value, col) => {
      let month = null;
      if (value instanceof Date && !Number.isNaN(value.getTime())) month = `${value.getFullYear()}-${String(value.getMonth()+1).padStart(2,'0')}`;
      else if (typeof value === 'string' && /^\d{4}-(0[1-9]|1[0-2])/.test(value)) month = value.slice(0,7);
      if (!month) return;
      if (allMonths.has(month)) throw new Error('Duplicate month header.');
      allMonths.add(month);
      const [remuneration, charges, other] = rows.map((row) => row[col] ?? null);
      if ([remuneration, charges, other].some((v) => v !== null && v !== '')) months.push({month, remuneration, charges, other});
    });
    return validatePayrollMonths(months);
  }
  return { parseInePayrollGrid, validatePayrollMonths };
});
