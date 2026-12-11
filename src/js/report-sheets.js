/* Antic add-in: the report sheets (P&L, Income & expenditure, Cash flow, Balance sheet).
 * T.reportSheets(ledgerRows, values, stamp) returns one spec per sheet for store.writeSheet. Every figure
 * is a live formula over the Ledger table through two workbook names (T.REPORT_NAMES):
 *   LSUM(values, dates, case, scenario, version, section, line, account, from, to, currency)   "" section/line/account = all
 *   LBAL(values, dates, case, scenario, version, balance, to, currency)                         rows of one balance sheet line
 * Rows with no version count in every version. Scenario, version and case are picked on each sheet (C4:C8), and the
 * currency in E4: each Ledger amount stays in its own currency and is converted here, at the FX rates. */
window.T = window.T || {};

(function (T) {
  'use strict';

  // each Ledger row converted from its own currency into the sheet's currency (cur), through the FX rates to GBP
  const RATE = c => `XLOOKUP(${c},AppliedFx[Curr],AppliedFx[RatetoGBP],1)`;
  const FXF = `(${RATE('Ledger[Currency]')}/${RATE('cur')})`;
  const CUR_CELL = '$E$4';
  /** OPENING_BANK is in the reporting currency */
  const OB = `(OPENING_BANK*${RATE('ReportingCurrency')}/${RATE(CUR_CELL)})`;
  const SCEN = "((Ledger[Case]=cs)*(Ledger[Scenario]=scen)*(((Ledger[Version]=\"\")+(ver<>\"\")*(Ledger[Version]=ver))>0))";
  T.REPORT_NAMES = {
    LSUM: `=LAMBDA(vals,dates,cs,scen,ver,sec,line,acct,from,to,cur,SUM(vals*${FXF}*${SCEN}*IF(sec="",1,Ledger[Section]=sec)*IF(line="",1,Ledger[Line]=line)*IF(acct="",1,Ledger[Account]=acct)*(dates>=from)*(dates<=to)))`,
    LBAL: `=LAMBDA(vals,dates,cs,scen,ver,bal,to,cur,SUM(vals*${FXF}*${SCEN}*(Ledger[Balance]=bal)*(dates<=to)))`
  };

  const FIRST_ROW = 10, HEAD_ROW = 9, FIRST_COL = 3;    // data starts at C10; month headers in row 9
  const NUM = '#,##0;[Red]-#,##0;"–"', PCT = '0.0%;[Red]-0.0%;"–"';
  const LINE_ORDER = {
    Revenue: ['Sales', 'Returns'],
    'Cost of sales': ['Product cost', 'Import duty', 'Stock adjustments', 'Customer fees', 'Licence fees'],
    Payroll: ['Salaries', 'Employer NI', 'Employer pension', 'Bonus and benefits'],
    Funding: ['Share capital', 'Loans received', 'Loan repayments']
  };
  const q = s => '"' + String(s).replace(/"/g, '""') + '"';

  let cogsOrder = [];   // the cost of sales types in the account groups' order (set by T.reportSheets)
  function sortLines(section, lines) {
    const order = section === 'Cost of sales' ? cogsOrder.concat(LINE_ORDER[section]) : LINE_ORDER[section] || [];
    return lines.sort((a, b) => {
      const ia = order.indexOf(a), ib = order.indexOf(b);
      if (ia >= 0 || ib >= 0) return (ia < 0 ? 99 : ia) - (ib < 0 ? 99 : ib);
      return a.localeCompare(b);
    });
  }
  /** distinct lines per section (optionally only rows where `field` is non-zero) */
  function linesBySection(rows, field) {
    const m = new Map();
    for (const r of rows) {
      if (field && !Number(r[field])) continue;
      if (!m.has(r.Section)) m.set(r.Section, new Set());
      m.get(r.Section).add(r.Line);
    }
    return m;
  }

  /** Column plan: months, then a total per calendar year, then plan total, compare, variance */
  function columns(values) {
    const months = T.monthsBetween(values._PlanStart, values.Plan_End);
    const first = months[0], last = months[months.length - 1];
    const cols = months.map(m => ({ kind: 'month', head: m, from: null, to: null, label: m }));
    const years = [...new Set(months.map(m => T.serialToDate(m).getUTCFullYear()))];
    for (const y of years) {
      const ms = months.filter(m => T.serialToDate(m).getUTCFullYear() === y);
      cols.push({ kind: 'year', head: `Year ${y}`, from: ms[0], to: ms[ms.length - 1] });
    }
    cols.push({ kind: 'total', head: 'Plan total', from: first, to: last });
    cols.push({ kind: 'compare', head: '="vs "&$C$6&IF($C$7="",""," "&$C$7)', from: first, to: last });
    cols.push({ kind: 'variance', head: 'Variance' });
    cols.forEach((c, i) => { c.col = FIRST_COL + i; c.letter = T.colLetter(c.col); });
    return { cols, months, first, last };
  }

  /** from/to/scenario/version arguments for a column */
  function args(c) {
    if (c.kind === 'month') return { from: `${c.letter}$${HEAD_ROW}`, to: `${c.letter}$${HEAD_ROW}`, s: '$C$4', v: '$C$5', k: '$C$8', c: CUR_CELL };
    if (c.kind === 'compare') return { from: c.from, to: c.to, s: '$C$6', v: '$C$7', k: '$C$8', c: CUR_CELL };
    return { from: c.from, to: c.to, s: '$C$4', v: '$C$5', k: '$C$8', c: CUR_CELL };
  }

  /** builds one sheet spec from rows: [{ label, kind: 'title'|'section'|'line'|'total'|'pct'|'blank'|'check', f(col) -> formula }] */
  function sheet(name, title, note, layout, plan, versions, opts = {}) {
    const { cols } = plan;
    const lastCol = cols[cols.length - 1];
    const grid = [];
    const styles = [];
    const put = (row, col, v) => { const r = row - 2, c = col - 2; while (grid.length <= r) grid.push([]); while (grid[r].length <= c) grid[r].push(''); grid[r][c] = v; };
    put(2, 2, title);
    put(3, 2, note + (versions.length ? ' Versions in use: ' + versions.join(', ') + '.' : ' No versions in use: leave the version blank.'));
    put(4, 2, 'Scenario'); put(4, 3, opts.scenario || 'Forecast');
    put(5, 2, 'Version'); put(5, 3, '');
    put(6, 2, 'Compare with'); put(6, 3, 'Budget');
    put(7, 2, 'Compare version'); put(7, 3, '');
    put(8, 2, 'Case'); put(8, 3, T.BASE_CASE);
    put(4, 4, 'Currency'); put(4, 5, opts.currency || 'GBP');
    put(HEAD_ROW, 2, opts.headLabel || '=$E$4');
    for (const c of cols) put(HEAD_ROW, c.col, c.head);
    let row = FIRST_ROW;
    const rowOf = {};
    for (const item of layout) {
      if (item.key) rowOf[item.key] = row;
      put(row, 2, item.label || '');
      if (item.kind !== 'section' && item.kind !== 'blank') {
        for (const c of cols) {
          if (c.kind === 'variance') {
            put(row, c.col, item.kind === 'pct' ? '' : `=${T.colLetter(c.col - 2)}${row}-${T.colLetter(c.col - 1)}${row}`);
          } else put(row, c.col, item.f(c, args(c), rowOf, row));
        }
      }
      const span = `B${row}:${lastCol.letter}${row}`;
      if (item.kind === 'section') styles.push({ address: `B${row}`, bold: true, color: '#1F4E79' });
      if (item.kind === 'total') styles.push({ address: span, bold: true, borderTop: true });
      if (item.kind === 'grand') styles.push({ address: span, bold: true, fill: '#DDEBF7', borderTop: true });
      if (item.kind === 'check') styles.push({ address: span, italic: true, color: '#7F7F7F' });
      if (item.kind === 'line' && item.indent !== false) styles.push({ address: `B${row}`, indent: 1 });
      styles.push({ address: `C${row}:${lastCol.letter}${row}`, numberFormat: item.kind === 'pct' ? PCT : NUM });
      row++;
    }
    // header styles
    styles.unshift(
      { address: 'B2', bold: true, size: 16 },
      { address: 'B3', italic: true, color: '#595959' },
      { address: 'B4:B8', bold: true },
      { address: 'C4:C8', fill: '#FFF2CC' }, { address: 'D4', bold: true, align: 'Right' }, { address: 'E4', fill: '#FFF2CC' },
      { address: `B${HEAD_ROW}:${lastCol.letter}${HEAD_ROW}`, bold: true, fill: '#1F4E79', color: '#FFFFFF', align: 'Right' },
      { address: `C${HEAD_ROW}:${cols.filter(c => c.kind === 'month').pop().letter}${HEAD_ROW}`, numberFormat: 'mmm yy' });
    // Office.js column widths are in points (Excel's own "column width" is in characters: 1 character is about 7 points)
    const widths = { A: 12, B: 230 };
    for (const c of cols) widths[c.letter] = c.kind === 'month' ? 72 : 86;
    const validations = [{ address: 'C4', source: '=_Scenarios' }, { address: 'C6', source: '=_Scenarios' }, { address: 'E4', source: '=_Currencies' }];
    if (versions.length) validations.push({ address: 'C5', source: versions.join(',') }, { address: 'C7', source: versions.join(',') });
    return { sheet: name, grid, styles: styles.filter(s => !s.indent), widths, validations, keep: 'C4:E8', freeze: { rows: HEAD_ROW, columns: 2 },
      autofit: `C${HEAD_ROW}:${lastCol.letter}${row}`, after: { B: 230 } };   // figures fitted; labels fixed (row 3's long note would widen B)
  }

  T.reportSheets = function (ledger, values, stamp, opts = {}) {
    cogsOrder = opts.cogsOrder || [];
    const plan = columns(values);
    const versions = [...new Set(ledger.map(r => r.Version).filter(Boolean))].sort();
    const note = s => `${s} Built by Antic ${stamp}: change the scenario and version in the yellow cells; rebuild from the Antic panel (Reports) after changing data.`;
    const lsum = (val, dates, a, sec, line, acct) => `=LSUM(Ledger[${val}],Ledger[${dates}],${a.k},${a.s},${a.v},${q(sec)},${q(line)},${q(acct || '')},${a.from},${a.to},${a.c})`;
    const sumRows = (rows, c) => (rows.length ? `=SUM(${c.letter}${rows[0]}:${c.letter}${rows[rows.length - 1]})` : '=0');

    // ------------------------------------------------------------ P&L and I&E
    function profitLayout(detail) {
      const lines = linesBySection(ledger.filter(r => T.SECTIONS_PL.includes(r.Section)), 'Amount');
      const layout = [];
      const totals = {};
      const addSection = sec => {
        layout.push({ kind: 'section', label: sec });
        const start = layout.length;
        for (const line of sortLines(sec, [...(lines.get(sec) || [])])) {
          const accts = detail && sec !== 'Payroll'
            ? [...new Set(ledger.filter(r => r.Section === sec && r.Line === line && r.Account && Number(r.Amount)).map(r => r.Account))].sort() : [];
          if (accts.length) {
            for (const acct of accts) layout.push({ kind: 'line', key: `${sec}|${line}|${acct}`, label: `${line} · ${acct}`, f: (c, a) => lsum('Amount', 'Period', a, sec, line, acct) });
            // rows with no account in this line
            if (ledger.some(r => r.Section === sec && r.Line === line && !r.Account && Number(r.Amount))) layout.push({ kind: 'line', label: `${line} · other`, f: (c, a) => `${lsum('Amount', 'Period', a, sec, line, '')}-SUM(${accts.map(x => lsum('Amount', 'Period', a, sec, line, x).slice(1)).join(',')})` });
          } else layout.push({ kind: 'line', key: `${sec}|${line}`, label: line, f: (c, a) => lsum('Amount', 'Period', a, sec, line, '') });
        }
        const span = [start, layout.length];
        const key = 'T:' + sec; totals[sec] = key;
        layout.push({ kind: 'total', key, label: `Total ${sec.toLowerCase()}`, f: (c, a, rowOf, row) => sumRows(span[1] > span[0] ? [row - (span[1] - span[0]), row - 1] : [], c) });
        layout.push({ kind: 'blank' });
      };
      addSection('Revenue');
      addSection('Cost of sales');
      layout.push({ kind: 'grand', key: 'GP', label: 'Gross profit', f: (c, a, rowOf) => `=${c.letter}${rowOf['T:Revenue']}+${c.letter}${rowOf['T:Cost of sales']}` });
      layout.push({ kind: 'pct', label: 'Gross margin', f: (c, a, rowOf) => `=IFERROR(${c.letter}${rowOf.GP}/${c.letter}${rowOf['T:Revenue']},"")` });
      layout.push({ kind: 'blank' });
      for (const sec of ['Payroll', 'Overheads', 'Finance', 'Other income']) addSection(sec);
      layout.push({ kind: 'grand', key: 'NP', label: 'Net profit', f: (c, a, rowOf) => `=${c.letter}${rowOf.GP}+${['Payroll', 'Overheads', 'Finance', 'Other income'].map(s => c.letter + rowOf['T:' + s]).join('+')}` });
      layout.push({ kind: 'pct', label: 'Net margin', f: (c, a, rowOf) => `=IFERROR(${c.letter}${rowOf.NP}/${c.letter}${rowOf['T:Revenue']},"")` });
      return layout;
    }

    // ------------------------------------------------------------ cash flow
    function cashLayout() {
      const lines = linesBySection(ledger, 'Cash');
      const titles = { Revenue: 'Receipts from customers', 'Cost of sales': 'Paid for cost of sales', Stock: 'Paid for stock', Payroll: 'Payroll paid', Overheads: 'Overheads paid', Finance: 'Finance costs paid', 'Other income': 'Other income received', VAT: 'VAT (to) / from HMRC', Funding: 'Funding' };
      const layout = [];
      const opening = (c, a) => `=${OB}+LSUM(Ledger[Cash],Ledger[CashPeriod],${a.k},${a.s},${a.v},"","","",0,${a.from}-1,${a.c})`;
      layout.push({ kind: 'total', key: 'OPEN', label: 'Opening bank', f: (c, a) => (c.kind === 'month' ? `=${OB}+LSUM(Ledger[Cash],Ledger[CashPeriod],${a.k},${a.s},${a.v},"","","",0,${a.from}-1,${a.c})` : opening(c, a)) });
      layout.push({ kind: 'blank' });
      const sectionTotals = [];
      for (const sec of ['Revenue', 'Cost of sales', 'Stock', 'Payroll', 'Overheads', 'Finance', 'Other income', 'VAT', 'Funding']) {
        const ls = sortLines(sec, [...(lines.get(sec) || [])]);
        if (!ls.length) continue;
        layout.push({ kind: 'section', label: titles[sec] });
        const n = ls.length;
        for (const line of ls) layout.push({ kind: 'line', label: line, f: (c, a) => lsum('Cash', 'CashPeriod', a, sec, line, '') });
        const key = 'C:' + sec; sectionTotals.push(key);
        layout.push({ kind: 'total', key, label: `Net ${titles[sec].toLowerCase()}`, f: (c, a, rowOf, row) => sumRows([row - n, row - 1], c) });
        layout.push({ kind: 'blank' });
      }
      layout.push({ kind: 'grand', key: 'NET', label: 'Net cash flow', f: (c, a, rowOf) => (sectionTotals.length ? '=' + sectionTotals.map(k => c.letter + rowOf[k]).join('+') : '=0') });
      layout.push({ kind: 'grand', key: 'CLOSE', label: 'Closing bank', f: (c, a, rowOf) => `=${c.letter}${rowOf.OPEN}+${c.letter}${rowOf.NET}` });
      layout.push({ kind: 'check', label: 'Lowest month-end bank in the period', f: (c, a) => c.kind === 'month' || c.kind === 'compare' ? '' : `=MIN(${plan.cols.filter(m => m.kind === 'month' && m.head >= c.from && m.head <= c.to).map(m => m.letter + '{CLOSE}').join(',')})` });
      return layout;
    }

    // ------------------------------------------------------------ balance sheet
    function balanceLayout() {
      const bal = (b, a, kind) => {
        const acc = `LBAL(Ledger[Amount]+Ledger[VAT],Ledger[Period],${a.k},${a.s},${a.v},"${b}",${a.to},${a.c})`, cash = `LBAL(Ledger[Cash],Ledger[CashPeriod],${a.k},${a.s},${a.v},"${b}",${a.to},${a.c})`;
        return kind === 'asset' ? `=${acc}-${cash}` : `=-(${acc}-${cash})`;
      };
      // stock (since 08/12/2026): only when the Ledger has any, so other workbooks' sheets look as before
      const hasStock = ledger.some(r => r.Balance === 'Stock');
      const hasOpening = ledger.some(r => T.isOpeningStock(r));
      const openStock = a => `LSUM(Ledger[Amount],Ledger[Period],${a.k},${a.s},${a.v},"Stock","Opening stock","",0,${a.to},${a.c})`;
      return [
        { kind: 'section', label: 'Assets' },
        { kind: 'line', key: 'BANK', label: 'Bank', f: (c, a) => `=${OB}+LSUM(Ledger[Cash],Ledger[CashPeriod],${a.k},${a.s},${a.v},"","","",0,${a.to},${a.c})` },
        { kind: 'line', key: 'DEBT', label: 'Debtors (owed by customers)', f: (c, a) => bal('Debtors', a, 'asset') },
        hasStock ? { kind: 'line', key: 'STOCK', label: 'Stock (at cost)', f: (c, a) => bal('Stock', a, 'asset') } : null,
        { kind: 'total', key: 'TA', label: 'Total assets', f: (c, a, r) => `=${c.letter}${r.BANK}+${c.letter}${r.DEBT}` + (hasStock ? `+${c.letter}${r.STOCK}` : '') },
        { kind: 'blank' },
        { kind: 'section', label: 'Liabilities' },
        { kind: 'line', key: 'CRED', label: 'Creditors (owed to suppliers)', f: (c, a) => bal('Creditors', a, 'liability') },
        { kind: 'line', key: 'VAT', label: 'VAT owed to HMRC', f: (c, a) => `=LSUM(Ledger[VAT],Ledger[Period],${a.k},${a.s},${a.v},"","","",0,${a.to},${a.c})+LBAL(Ledger[Cash],Ledger[CashPeriod],${a.k},${a.s},${a.v},"VAT",${a.to},${a.c})` },
        { kind: 'line', key: 'LOAN', label: 'Loans', f: (c, a) => `=LBAL(Ledger[Cash],Ledger[CashPeriod],${a.k},${a.s},${a.v},"Loans",${a.to},${a.c})` },
        { kind: 'total', key: 'TL', label: 'Total liabilities', f: (c, a, r) => `=${c.letter}${r.CRED}+${c.letter}${r.VAT}+${c.letter}${r.LOAN}` },
        { kind: 'blank' },
        { kind: 'grand', key: 'NA', label: 'Net assets', f: (c, a, r) => `=${c.letter}${r.TA}-${c.letter}${r.TL}` },
        { kind: 'blank' },
        { kind: 'section', label: 'Equity' },
        { kind: 'line', key: 'OB', label: 'Opening funds (opening bank)', f: () => '=' + OB },
        hasOpening ? { kind: 'line', key: 'OS', label: 'Opening stock', f: (c, a) => '=' + openStock(a) } : null,
        { kind: 'line', key: 'SC', label: 'Share capital', f: (c, a) => `=LBAL(Ledger[Cash],Ledger[CashPeriod],${a.k},${a.s},${a.v},"Equity",${a.to},${a.c})` },
        { kind: 'line', key: 'RP', label: 'Retained profit', f: (c, a) => `=LSUM(Ledger[Amount],Ledger[Period],${a.k},${a.s},${a.v},"","","",0,${a.to},${a.c})` + (hasOpening ? '-' + openStock(a) : '') },
        { kind: 'grand', key: 'TE', label: 'Total equity', f: (c, a, r) => `=${c.letter}${r.OB}+${c.letter}${r.SC}+${c.letter}${r.RP}` + (hasOpening ? `+${c.letter}${r.OS}` : '') },
        { kind: 'check', label: 'Check (net assets less equity, should be 0)', f: (c, a, r) => `=ROUND(${c.letter}${r.NA}-${c.letter}${r.TE},2)` }
      ].filter(Boolean);
    }

    const sheets = [
      sheet('P&L', 'Profit and loss', note('Income +, costs -, by month.'), profitLayout(false), plan, versions),
      sheet('Income & expenditure', 'Income and expenditure in full', note('Every account, by month.'), profitLayout(true), plan, versions),
      sheet('Cash flow', 'Cash flow', note('Money in +, money out -, in the month it moves.'), cashLayout(), plan, versions),
      sheet('Balance sheet', 'Balance sheet', note('At the end of each month; year and plan columns are at the end of the period.'), balanceLayout(), plan, versions, { headLabel: '=$E$4&" at month end"' })
    ];
    const cases = [...new Set(ledger.map(r => r.Case || T.BASE_CASE))].sort((a, b) => (a === T.BASE_CASE ? -1 : b === T.BASE_CASE ? 1 : a.localeCompare(b)));
    for (const s of sheets) {
      s.validations.push({ address: 'C8', source: cases.join(',') });
      s.grid[2][3] = values.ReportingCurrency || 'GBP';   // E4, the currency picker: starts in the reporting currency
    }
    // balance sheet columns are point-in-time: year/total columns already use their 'to' date; fix headings
    const bs = sheets[3];
    for (const c of plan.cols) {
      if (c.kind === 'year') bs.grid[HEAD_ROW - 2][c.col - 2] = c.head.replace('Year', 'End');
      if (c.kind === 'total') bs.grid[HEAD_ROW - 2][c.col - 2] = 'Plan end';
    }
    // cash flow: fill the {CLOSE} placeholder in the lowest-bank row
    const cf = sheets[2];
    const closeRow = cf.grid.findIndex(r => r[0] === 'Closing bank') + 2;
    cf.grid = cf.grid.map(r => r.map(v => (typeof v === 'string' ? v.replace(/\{CLOSE\}/g, closeRow) : v)));
    return sheets;
  };
})(window.T);
