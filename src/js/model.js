/* Tacheter add-in: what the screens know about the workbook (see docs/data-model-proposal.md). */
window.T = window.T || {};

(function (T) {
  'use strict';

  const DASH = "'Model Parameters Dashboard'!";

  /** Business parameters, grouped as on the Model Parameters Dashboard.
   *  ref: defined name or sheet address. kind: pct | days | money | number | date | yesno | currency */
  T.PARAMETER_GROUPS = [
    {
      title: 'Plan', items: [
        { ref: '_PlanStart', label: 'Plan start', kind: 'date' },
        { ref: DASH + 'D6', label: 'Plan end', kind: 'date' },
        { ref: '_RepDate', label: 'Current report date', kind: 'date', help: 'Months before this date are reported as actuals' },
        { ref: DASH + 'D9', label: 'Budget mode', kind: 'yesno', help: 'Yes treats every month as budget' },
        { ref: DASH + 'D10', label: 'Opening bank', kind: 'money' }
      ]
    },
    {
      title: 'Trading (revenue and cost of sales)', items: [
        { ref: 'SP_Adjust', label: 'Sell price adjust', kind: 'pct', signed: true, help: 'Adjusts all product sell prices: changes revenue and gross margin' },
        { ref: 'CP_Adjust', label: 'Cost price adjust', kind: 'pct', signed: true, help: 'Adjusts all product costs: changes direct costs and gross margin' }
      ]
    },
    {
      title: 'Overheads', items: [
        { ref: 'OOC_Adjust', label: 'Overheads adjust', kind: 'pct', signed: true, help: 'General adjustment to other operating costs' },
        { ref: 'Mktg_Adjust', label: 'Marketing adjust', kind: 'pct', signed: true, help: 'Adjustment to marketing costs' },
        { ref: 'MarketingSpendPct', label: 'Marketing spend', kind: 'pct', help: 'Share of revenue spent on marketing' }
      ]
    },
    {
      title: 'Payroll', items: [
        { ref: 'Pay_Adjust', label: 'Pay review', kind: 'pct', signed: true, help: 'Annual salary review' },
        { ref: '_NILower', label: 'NI primary threshold (weekly)', kind: 'money', pair: '_NILowerRate' },
        { ref: '_NIUpper', label: 'NI upper threshold (weekly)', kind: 'money', pair: '_NIUpperRate' },
        { ref: '_NIEmployer', label: 'Employer NI threshold (weekly)', kind: 'money', pair: '_NIEmployerRate' }
      ]
    },
    {
      title: 'Cash flow', items: [
        { ref: '_DebtorDelay', label: 'Debtor delay', kind: 'days', help: "Added to each customer's contract payment days" },
        { ref: '_CreditorDelay', label: 'Creditor delay', kind: 'days', help: "Added to each supplier's contract payment days" },
        { ref: 'Factor_OnDelivery', label: 'Factored on delivery', kind: 'pct', help: 'Share of revenue received when the customer is invoiced' },
        { ref: 'Factor_OnSettlement', label: 'Factored on settlement', kind: 'pct', help: 'Further share received when the customer pays' }
      ]
    },
    {
      title: 'General', items: [
        { ref: 'ReportingCurrency', label: 'Reporting currency', kind: 'currency' },
        { ref: 'VatRate', label: 'VAT rate', kind: 'pct' }
      ]
    }
  ];

  /** Parameters a case can override - the ones the model (ledger.js) reads. ref = defined name. */
  T.CASE_PARAMS = [
    { ref: 'SP_Adjust', label: 'Sell price adjust', kind: 'pct', group: 'Trading' },
    { ref: 'CP_Adjust', label: 'Cost price adjust', kind: 'pct', group: 'Trading' },
    { ref: 'OOC_Adjust', label: 'Overheads adjust', kind: 'pct', group: 'Overheads' },
    { ref: 'Mktg_Adjust', label: 'Marketing adjust', kind: 'pct', group: 'Overheads' },
    { ref: 'MarketingSpendPct', label: 'Marketing spend (% of revenue)', kind: 'pct', group: 'Overheads' },
    { ref: 'Pay_Adjust', label: 'Pay review', kind: 'pct', group: 'Payroll' },
    { ref: '_NIEmployer', label: 'Employer NI threshold (weekly)', kind: 'money', group: 'Payroll' },
    { ref: '_NIEmployerRate', label: 'Employer NI rate', kind: 'pct', group: 'Payroll' },
    { ref: '_DebtorDelay', label: 'Debtor delay', kind: 'days', group: 'Cash flow' },
    { ref: '_CreditorDelay', label: 'Creditor delay', kind: 'days', group: 'Cash flow' },
    { ref: 'Factor_OnDelivery', label: 'Factored on delivery', kind: 'pct', group: 'Cash flow' },
    { ref: 'Factor_OnSettlement', label: 'Factored on settlement', kind: 'pct', group: 'Cash flow' },
    { ref: 'OPENING_BANK', label: 'Opening bank', kind: 'money', group: 'Cash flow' },
    { ref: 'VatRate', label: 'VAT rate (sales and product cost)', kind: 'pct', group: 'General' }
  ];
  T.CASE_TABLES = {
    Cases: ['CaseID', 'Name', 'Description', 'Active'],
    CaseValues: ['CaseValueID', 'CaseID', 'Parameter', 'Value']
  };

  /** Rate partners of the NI thresholds, read and written with them */
  T.PARAMETER_PAIRS = { _NILowerRate: 'pct', _NIUpperRate: 'pct', _NIEmployerRate: 'pct' };

  /** ID formats */
  T.IDS = {
    customer: { prefix: 'C', width: 3 },
    supplier: { prefix: 'V', width: 3 },
    contractTerm: { prefix: 'ET', width: 4 },
    term: { prefix: 'CT', width: 3 },
    termParam: { prefix: 'TP', width: 4 },
    product: { prefix: 'P', width: 3 },
    productElement: { prefix: 'PE', width: 3 },
    element: { prefix: 'E', width: 3 },
    source: { prefix: 'ES', width: 3 },
    order: { prefix: 'O', width: 3 },
    overhead: { prefix: 'OH', width: 4 },
    account: { prefix: 'A', width: 3 },
    group: { prefix: 'G', width: 2 },
    employee: { prefix: 'EM', width: 3 },
    funding: { prefix: 'F', width: 3 },
    caseSet: { prefix: 'CS', width: 2 },
    caseValue: { prefix: 'CV', width: 3 }
  };

  /** Parameters the workbook reads by name (Entities[Currency] and Entities[PaymentDays] use TERMVALUE),
   *  so terms of these types must have them: [name, unit] */
  T.REQUIRED_TERM_PARAMS = {
    Payment: [['Days to pay', 'days']],
    Currency: [['Currency', 'text']]
  };

  /** Term types where an entity can only have one term at a time */
  T.SINGLE_TERM_TYPES = ['Payment', 'Currency', 'Returns'];
})(window.T);
