function extractIncome(rows, month, property, salesComplete, occupancyComplete = true, salesPresent = false) {
  const selected = rows.filter((row) => row.type === 'INCOME' && row.year_month === month && row.cc === property);
  const total = (category) => {
    const matches = selected.filter((row) => String(row.category).toLowerCase() === category);
    return matches.length ? matches.reduce((sum, row) => sum + Number(row.total_amount), 0) : null;
  };
  return {accommodationGross:occupancyComplete ? total('accomodation') : null, drinksGross:property === 'A' ? 0 : (salesComplete ? (total('drinks') ?? (salesPresent ? 0 : null)) : null)};
}
module.exports = {extractIncome};
