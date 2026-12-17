(function(root, factory) {
  const api = factory();
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.BankReconciliationWorkbook = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function() {
  function buildBankReconciliationWorkbook(ExcelJS, title, columns, rows) {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet(title.slice(0,31), {views:[{state:'frozen',ySplit:1}]});
    sheet.columns = [...columns.map(column => ({width:column.type === 'money' ? 16 : column.type === 'date' ? 16 : 42})),
      {width:18},{width:24},{width:18},{width:48},{width:24}];
    const headings = [...columns.map(column => column.label),'Reconciliation','Rec. Source','Rec. Date','Rec. Description','Rec. Amount'];
    const header = sheet.addRow(headings);
    header.height = 24;
    header.eachCell(cell => {cell.font={bold:true,color:{argb:'FFFFFFFF'}};cell.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF24645F'}};cell.alignment={vertical:'middle',wrapText:true};});
    sheet.autoFilter = {from:{row:1,column:1},to:{row:1,column:headings.length}};
    const safeText = value => String(value ?? '').replace(/[\r\n]+/g,' ').trim();
    const overflow = [];
    const wrap = (value, limit) => {
      const text = safeText(value), lines = [];
      for (let i=0; i<text.length; i+=limit) lines.push(text.slice(i,i+limit));
      return lines.length ? lines : [''];
    };
    for (const [recordIndex, record] of rows.entries()) {
      const matches = Array.isArray(record.matches) ? record.matches : [];
      const bank = columns.map(column => {
        const value = record[column.key];
        if (value === '' || value == null) return null;
        if (column.type === 'money') return Number(value);
        if (column.type === 'date' && /^\d{4}-\d{2}-\d{2}/.test(String(value))) return new Date(`${String(value).slice(0,10)}T00:00:00Z`);
        return safeText(value);
      });
      const amounts = matches.map(match => match.amount === '' || match.amount == null ? '' : Number(match.amount).toFixed(2));
      const aligned = [[],[],[],[]];
      matches.forEach((match,index) => {
        const parts = [wrap(match.source,20),wrap(match.date,14),wrap(match.description,36),wrap(amounts[index],20)];
        const length = Math.max(...parts.map(part => part.length));
        parts.forEach((part,i) => { while (part.length < length) part.push(''); aligned[i].push(...part); });
      });
      const amountValue = matches.length === 1 && amounts[0] !== '' && aligned[3].length === 1 ? Number(matches[0].amount) : aligned[3].join('\n');
      const values = [...bank, record.reconciliationId ? (record.reconciliationStatus === 'complete' ? 'Complete' : 'Started') : '', aligned[0].join('\n'),aligned[1].join('\n'),aligned[2].join('\n'),amountValue];
      if (values.some(value => typeof value === 'string' && value.length > 32767)) throw new Error('A transaction has more reconciliation text than Excel can store in one cell.');
      const row = sheet.addRow(values);
      const bankLines = Math.max(1,...bank.map(value => typeof value === 'string' ? Math.ceil(value.length/36) : 1));
      const lineCount = Math.max(bankLines, aligned[0].length);
      row.height = Math.min(409, Math.max(20, lineCount * 16));
      row.eachCell(cell => {cell.alignment={vertical:'top',wrapText:true};});
      for (let i=columns.length+2; i<=headings.length; i++) row.getCell(i).font={name:'Courier New',size:10};
      columns.forEach((column, i) => {if (column.type === 'money') row.getCell(i+1).numFmt='#,##0.00;[Red]-#,##0.00'; if (column.type === 'date') row.getCell(i+1).numFmt='dd/mm/yyyy';});
      if (typeof amountValue === 'number') row.getCell(headings.length).numFmt='#,##0.00;[Red]-#,##0.00';
      if (lineCount > 25 && matches.length) overflow.push({row:recordIndex+2,matches});
    }
    if (overflow.length) {
      const detail = workbook.addWorksheet('Reconciliation details', {views:[{state:'frozen',ySplit:1}]});
      detail.columns=[{width:15},{width:24},{width:18},{width:60},{width:18}];
      const detailHeader=detail.addRow(['Bank row','Rec. Source','Rec. Date','Rec. Description','Rec. Amount']);
      detailHeader.eachCell(cell => {cell.font={bold:true,color:{argb:'FFFFFFFF'}};cell.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF24645F'}};});
      overflow.forEach(group => group.matches.forEach(match => {
        const amount=match.amount == null || match.amount === '' ? null : Number(match.amount);
        const row=detail.addRow([group.row,safeText(match.source),safeText(match.date),safeText(match.description),amount]);
        row.height=Math.min(409,Math.max(20,Math.ceil(safeText(match.description).length/48)*16));
        row.eachCell(cell => {cell.alignment={vertical:'top',wrapText:true};});
        row.getCell(5).numFmt='#,##0.00;[Red]-#,##0.00';
      }));
      workbook.hasOverflowDetails=true;
    }
    return workbook;
  }
  return {buildBankReconciliationWorkbook};
});
