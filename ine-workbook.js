(function(root, factory) {
  const api = factory();
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.IneWorkbook = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function() {
  function reportValues(report, openingDays) {
    const [year, month] = report.month.split('-').map(Number);
    const max = new Date(Date.UTC(year, month, 0)).getUTCDate();
    const days = openingDays === '' || openingDays == null ? max : Number(openingDays);
    if (!Number.isInteger(days) || days < 0 || days > max) throw new Error('Opening days must be between 0 and the number of days in the month.');
    const net = (amount, vat) => amount == null ? null : Number(amount) / vat;
    const allocation = Number(report.settings.payrollAllocation[report.ha]) / 100;
    const allocated = (value) => value == null ? null : Number(value) * allocation;
    return { ...report, openingDays:days, propertySettings: report.settings.properties[report.ha],
      accommodation:net(report.accommodationGross,1.06), drinks: report.ha === 'A' ? 0 : net(report.drinksGross,1.23),
      payroll:{remuneration:allocated(report.payroll?.remuneration),charges:allocated(report.payroll?.charges),other:allocated(report.payroll?.other)} };
  }
  function buildIneWorkbookData(report, guests) {
    const p = report.propertySettings || {}, payroll = report.payroll || {};
    const numberOrBlank = (value) => value === '' || value == null ? null : Number(value);
    const totalCell = (values, range, partial = false) => {
      const available = values.filter((value) => value != null);
      const complete = partial ? available.length > 0 : available.length === values.length;
      const condition = partial ? `COUNT(${range})>0` : `COUNT(${range})=${values.length}`;
      return complete ? {t:'n',v:available.reduce((sum,value) => sum + Number(value),0),f:`IF(${condition},SUM(${range}),"")`}
        : {t:'s',v:'',f:`IF(${condition},SUM(${range}),"")`};
    };
    const guestRows = (rows) => (rows || []).map((r) => [r.rowLabel, Number(r.guestsEntered || 0), Number(r.guestsSlept || 0), Number(r.nights || 0)]);
    const countries = [[null,'Nº de Hóspedes que entraram no mês','Nº de Hóspedes que dormiram no mês','Nº de Dormidas (Noites)'],...guestRows(guests.summaryRows),[],['Paises'],...guestRows(guests.detailRows)];
    const financial = [
      [p.establishmentId || null], ['CAE',p.cae === '' || p.cae == null ? null : /^\d+$/.test(String(p.cae)) ? Number(p.cae) : p.cae], ['1. Situação na actividade',p.activity || null], ['1.5 Categoria do estabelecimento',p.category || null], ['1.6 Assinale se não houve movimento de hóspedes durante o período de referência',p.noGuestMovement || null], ['1.7. Nº de dias de abertura ao público no período de referência',report.openingDays], ['1.8. Tem funcionamento sazonal?',p.seasonalOperation || null], [], ['2.1'], ['Total de quartos disponíveis',numberOrBlank(p.roomsAvailable)], ['Total de camas individuais nos quartos',numberOrBlank(p.individualBeds)], ['Total de camas de casal nos quartos',numberOrBlank(p.doubleBeds)], ['Total de quartos utilizados no mes',numberOrBlank(p.roomsUsed)], [], ['2.2Total Pessoal',numberOrBlank(p.personnel)], ['2.3'], ['Total',totalCell([report.accommodation,report.drinks],'B18:B19')], ['Réditos de aposento (sem IVA)',report.accommodation], ['Réditos de restauração (sem IVA)',report.drinks], [], [{t:'s',v:[payroll.remuneration,payroll.charges,payroll.other].some(v => v == null) && [payroll.remuneration,payroll.charges,payroll.other].some(v => v != null) ? 'Total (parcial)' : 'Total',f:'IF(AND(COUNT(B22:B24)>0,COUNT(B22:B24)<3),"Total (parcial)","Total")'},totalCell([payroll.remuneration,payroll.charges,payroll.other],'B22:B24',true)], ['Remunerações (Conta SNC 631+632)',payroll.remuneration ?? null], ['Encargos sobre remunerações e seguros (Contas SNC 635+636)',payroll.charges ?? null], ['Outros gastos com o pessoal (Contas SNC 633+634+637+638)',payroll.other ?? null]
    ];
    return {'Paises':countries,'reditos e remun':financial};
  }
  function formatIneFinancialSheet(sheet) {
    for (const address of ['B17','B18','B19','B21','B22','B23','B24']) {
      if (sheet[address]?.t === 'n') sheet[address].z = '#,##0';
    }
    return sheet;
  }
  function formatIneWorkbookSheet(name, sheet) {
    if (name === 'Paises') {
      sheet['!cols'] = [{wch:36}, {wch:38}, {wch:38}, {wch:27}];
      sheet['!rows'] = [{hpt:24}, {}, {}, {}, {hpt:22}];
    } else if (name === 'reditos e remun') {
      sheet['!cols'] = [{wch:88}, {wch:20}];
      sheet['!rows'] = Array.from({length:21}, (_, i) => [8, 15, 20].includes(i) ? {hpt:22} : {});
      formatIneFinancialSheet(sheet);
    }
    return sheet;
  }
  return {reportValues,buildIneWorkbookData,formatIneFinancialSheet,formatIneWorkbookSheet};
});
