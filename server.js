require('dotenv').config();
const express = require('express');
const multer  = require('multer');
const path    = require('path');
const fs      = require('fs');
const OpenAI  = require('openai');

const app    = express();
const upload = multer({ dest: 'uploads/', limits: { fileSize: 500 * 1024 * 1024 } });
const openai = new OpenAI({ apiKey: process.env.OPENAI_API_KEY });
let runGuardrails = null;
try {
  ({ runGuardrails } = require('@openai/guardrails'));
} catch {}

app.use(express.json({ limit: '20mb' }));
app.use(express.static('public'));

//  PATHS 
const DATA_DIR     = path.join(__dirname, 'data');
const COMPANIES_DIR = path.join(DATA_DIR, 'companies');
const STATE_FILE   = path.join(DATA_DIR, 'state.json');
[DATA_DIR, COMPANIES_DIR].forEach(d => fs.mkdirSync(d, { recursive: true }));

//  STATE 
// state = { companies: { [id]: { id, name, createdAt, vectorStoreId, assistantId } }, threads: {} }
function loadState() {
  try { if (fs.existsSync(STATE_FILE)) return JSON.parse(fs.readFileSync(STATE_FILE, 'utf8')); } catch {}
  return { companies: {}, threads: {} };
}
function saveState() { fs.writeFileSync(STATE_FILE, JSON.stringify(state, null, 2)); }
let state = loadState();
migrateCompanyUnderstandingIfNeeded();
migrateDataIntakeLayersIfNeeded();
migrateCommonInsightsIfNeeded();
migrateDriverDiscoveryIfNeeded();
migrateTrendsLayerIfNeeded();

//  LOCAL JSON DATABASE 
// Each company gets: data/companies/{companyId}/
//   registry.json           list of all datasets for this company
//   {datasetId}.json         the actual records array
//   {datasetId}.schema.json  the inferred schema + metadata

function companyDir(companyId) {
  const d = path.join(COMPANIES_DIR, companyId);
  fs.mkdirSync(d, { recursive: true });
  return d;
}

function loadRegistry(companyId) {
  const f = path.join(companyDir(companyId), 'registry.json');
  try { if (fs.existsSync(f)) return JSON.parse(fs.readFileSync(f, 'utf8')); } catch {}
  return { datasets: {} };
}

function saveRegistry(companyId, registry) {
  fs.writeFileSync(path.join(companyDir(companyId), 'registry.json'), JSON.stringify(registry, null, 2));
}

function saveDataset(companyId, datasetId, records) {
  fs.writeFileSync(path.join(companyDir(companyId), `${datasetId}.json`), JSON.stringify(records, null, 2));
}

function loadDataset(companyId, datasetId) {
  const f = path.join(companyDir(companyId), `${datasetId}.json`);
  try { if (fs.existsSync(f)) return JSON.parse(fs.readFileSync(f, 'utf8')); } catch {}
  return [];
}

function saveSchema(companyId, datasetId, schema) {
  fs.writeFileSync(path.join(companyDir(companyId), `${datasetId}.schema.json`), JSON.stringify(schema, null, 2));
}

function loadSchema(companyId, datasetId) {
  const f = path.join(companyDir(companyId), `${datasetId}.schema.json`);
  try { if (fs.existsSync(f)) return JSON.parse(fs.readFileSync(f, 'utf8')); } catch {}
  return null;
}

//  FILE EXTRACTION 
async function extractRawData(filePath, ext) {
  if (['.xlsx', '.xls'].includes(ext)) {
    const XLSX = require('xlsx');
    const wb   = XLSX.readFile(filePath, { cellDates: true, cellNF: false, cellText: false });
    const sheets = {};
    for (const name of wb.SheetNames) {
      const ws   = wb.Sheets[name];
      const json = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
      if (json.length < 2) continue;
      const headers = (json[0] || []).map(h => String(h ?? '').trim());
      const rows    = json.slice(1).filter(r => r.some(c => c !== null && c !== ''));
      // Convert rows to objects
      const objects = rows.map(r => {
        const obj = {};
        headers.forEach((h, i) => { if (h) obj[h] = r[i] ?? null; });
        return obj;
      });
      sheets[name] = { headers, rowCount: rows.length, sample: objects.slice(0, 5), objects };
    }
    return { type: 'spreadsheet', sheets };
  }
  if (ext === '.csv') {
    const XLSX = require('xlsx');
    const wb   = XLSX.readFile(filePath, { cellDates: true });
    const ws   = wb.Sheets[wb.SheetNames[0]];
    const json = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
    const headers = (json[0] || []).map(h => String(h ?? '').trim());
    const rows    = json.slice(1).filter(r => r.some(c => c !== null && c !== ''));
    const objects = rows.map(r => {
      const obj = {}; headers.forEach((h, i) => { if (h) obj[h] = r[i] ?? null; }); return obj;
    });
    return { type: 'csv', sheets: { Sheet1: { headers, rowCount: rows.length, sample: objects.slice(0, 5), objects } } };
  }
  if (ext === '.pdf') {
    const pdfParse = require('pdf-parse');
    const data = await pdfParse(fs.readFileSync(filePath));
    return { type: 'pdf', text: data.text.slice(0, 80000), pages: data.numpages };
  }
  if (['.txt', '.md'].includes(ext)) {
    return { type: 'text', text: fs.readFileSync(filePath, 'utf-8').slice(0, 80000) };
  }
  return { type: 'unknown', text: '' };
}

//  AI SCHEMA INFERENCE 
// Step 1: AI looks at the raw data, infers the document type + field schema
// Step 2: We use that schema to normalize all records into typed JSON objects
// Step 3: We compute financial aggregates deterministically (no AI for numbers)

const SCHEMA_INFERENCE_PROMPT = `You are a financial data analyst. Analyze the provided data sample and return a JSON schema that describes its structure.

Return ONLY valid JSON with this exact structure:
{
  "document_type": "one of: general_ledger | profit_loss | balance_sheet | budget | cash_flow | trial_balance | sales_data | payroll | invoice | custom",
  "description": "brief human description of what this data represents",
  "fiscal_year_hint": "year or null",
  "currency": "USD or EUR or GBP etc, or null if unknown",
  "fields": {
    "ORIGINAL_COLUMN_NAME": {
      "type": "one of: date | amount | integer | string | account_code | account_name | period | category | boolean",
      "role": "one of: transaction_date | effective_date | entry_date | account_code | account_name | debit_amount | credit_amount | net_amount | balance | description | memo | reference | type_code | source | quantity | unit_price | tax_amount | period_label | budget_amount | forecast_amount | actual_amount | variance | employee_id | department | cost_center | ignored",
      "required": true or false
    }
  },
  "primary_key_fields": ["field names that together uniquely identify a record"],
  "date_field": "the most relevant date field name or null",
  "amount_fields": ["all numeric amount field names"],
  "grouping_fields": ["fields useful for grouping/aggregation like account, type, department"],
  "calculations_possible": ["list of calculations this data supports, e.g: monthly_totals, account_balances, pl_summary, cash_flow, budget_vs_actual, aged_debtors"]
}

Be precise about roles. For a GL: debit_amount and credit_amount are critical. For a P&L: actual_amount vs budget_amount matters. Infer currency from amounts if possible.`;

async function inferSchema(rawData, filename) {
  let sampleText = '';
  if (rawData.type === 'spreadsheet' || rawData.type === 'csv') {
    for (const [sheetName, sheet] of Object.entries(rawData.sheets)) {
      sampleText += `\n=== Sheet: ${sheetName} (${sheet.rowCount} rows) ===\n`;
      sampleText += `Headers: ${sheet.headers.join(' | ')}\n`;
      sampleText += `Sample rows:\n`;
      sheet.sample.forEach((row, i) => {
        sampleText += `Row ${i+1}: ${JSON.stringify(row)}\n`;
      });
    }
  } else {
    sampleText = (rawData.text || '').slice(0, 4000);
  }

  const resp = await openai.chat.completions.create({
    model: 'gpt-4o', temperature: 0, max_tokens: 2000,
    messages: [
      { role: 'system', content: SCHEMA_INFERENCE_PROMPT },
      { role: 'user',   content: `Filename: ${filename}\n\nData sample:\n${sampleText}` }
    ]
  });

  const raw = resp.choices[0].message.content.replace(/```json|```/gi, '').trim();
  return JSON.parse(raw);
}

//  RECORD NORMALIZER 
// Uses the inferred schema to convert raw objects into typed, normalized records
function normalizeRecords(objects, schema, sheetName) {
  const fields = schema.fields || {};
  const normalized = [];

  for (const [idx, obj] of objects.entries()) {
    const rec = { _id: idx, _sheet: sheetName };

    for (const [origField, fieldDef] of Object.entries(fields)) {
      if (fieldDef.role === 'ignored') continue;
      const raw = obj[origField];
      if (raw === null || raw === undefined) { rec[origField] = null; continue; }

      switch (fieldDef.type) {
        case 'date': {
          if (raw instanceof Date) rec[origField] = raw.toISOString().slice(0, 10);
          else {
            const d = new Date(raw);
            rec[origField] = isNaN(d.getTime()) ? String(raw) : d.toISOString().slice(0, 10);
          }
          break;
        }
        case 'amount':
        case 'integer': {
          const n = parseFloat(String(raw).replace(/[,$\s]/g, ''));
          rec[origField] = isNaN(n) ? 0 : +n.toFixed(4);
          break;
        }
        case 'boolean':
          rec[origField] = Boolean(raw);
          break;
        default:
          rec[origField] = raw === null ? null : String(raw).trim();
      }
    }

    // Also keep any fields not in schema as-is
    for (const k of Object.keys(obj)) {
      if (!(k in rec)) rec[k] = obj[k];
    }

    normalized.push(rec);
  }
  return normalized;
}

//  FINANCIAL COMPUTATIONS 
// Deterministic calculations  no AI involved in number crunching

function computeFromSchema(records, schema, companyId, datasetId) {
  const docType = schema.document_type;
  const fields  = schema.fields || {};

  // Find field names by role
  const byRole = (role) => Object.entries(fields).find(([,f]) => f.role === role)?.[0];
  const allByRole = (role) => Object.entries(fields).filter(([,f]) => f.role === role).map(([k]) => k);

  const dateField    = byRole('transaction_date') || byRole('effective_date') || byRole('entry_date') || schema.date_field;
  const debitField   = byRole('debit_amount');
  const creditField  = byRole('credit_amount');
  const netField     = byRole('net_amount') || byRole('actual_amount');
  const accountField = byRole('account_code') || byRole('account_name');
  const descField    = byRole('account_name') || byRole('description');
  const typeField    = byRole('type_code');
  const memoField    = byRole('memo');
  const budgetField  = byRole('budget_amount');
  const forecastField= byRole('forecast_amount');
  const periodField  = byRole('period_label');

  const toNum = v => { const n = parseFloat(String(v ?? 0).replace(/[,$\s]/g, '')); return isNaN(n) ? 0 : n; };
  const toPeriod = v => {
    if (!v) return null;
    const d = new Date(v);
    if (!isNaN(d.getTime())) return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}`;
    return String(v);
  };

  const result = {
    document_type: docType,
    record_count:  records.length,
    computed_at:   new Date().toISOString(),
  };

  //  GL / Trial Balance 
  if (docType === 'general_ledger' || docType === 'trial_balance') {
    let totalDebit = 0, totalCredit = 0;
    const byAccount = {}, byPeriod = {}, byType = {}, byMemo = {};

    for (const r of records) {
      const debit  = toNum(debitField  ? r[debitField]  : 0);
      const credit = toNum(creditField ? r[creditField] : 0);
      const period = toPeriod(dateField ? r[dateField] : null);
      const account= accountField ? String(r[accountField] || 'Unknown') : 'Unknown';
      const desc   = descField && descField !== accountField ? String(r[descField] || '') : '';
      const type   = typeField  ? String(r[typeField]  || '') : '';
      const memo   = memoField  ? String(r[memoField]  || '') : '';

      totalDebit  += debit;
      totalCredit += credit;

      // By account
      if (!byAccount[account]) byAccount[account] = { account, description: desc, debit: 0, credit: 0, net: 0, count: 0, periods: {} };
      byAccount[account].debit  += debit;
      byAccount[account].credit += credit;
      byAccount[account].net    += (debit - credit);
      byAccount[account].count++;
      if (period) {
        if (!byAccount[account].periods[period]) byAccount[account].periods[period] = { debit:0, credit:0, net:0 };
        byAccount[account].periods[period].debit  += debit;
        byAccount[account].periods[period].credit += credit;
        byAccount[account].periods[period].net    += (debit - credit);
      }

      // By period
      if (period) {
        if (!byPeriod[period]) byPeriod[period] = { period, debit: 0, credit: 0, net: 0, count: 0 };
        byPeriod[period].debit  += debit;
        byPeriod[period].credit += credit;
        byPeriod[period].net    += (debit - credit);
        byPeriod[period].count++;
      }

      // By type
      if (type) {
        if (!byType[type]) byType[type] = { type, debit: 0, credit: 0, count: 0 };
        byType[type].debit  += debit;
        byType[type].credit += credit;
        byType[type].count++;
      }

      // By memo/vendor
      if (memo) {
        if (!byMemo[memo]) byMemo[memo] = { memo, debit: 0, credit: 0, count: 0 };
        byMemo[memo].debit  += debit;
        byMemo[memo].count++;
      }
    }

    const round = n => +n.toFixed(2);
    const fmt = obj => ({ ...obj, debit: round(obj.debit), credit: round(obj.credit), net: round(obj.net) });

    result.totals = { debit: round(totalDebit), credit: round(totalCredit), difference: round(Math.abs(totalDebit - totalCredit)) };
    result.balanced = Math.abs(totalDebit - totalCredit) < 0.02;
    result.periods  = Object.values(byPeriod).sort((a,b) => a.period.localeCompare(b.period)).map(p => ({ ...p, debit: round(p.debit), credit: round(p.credit), net: round(p.net) }));
    result.accounts = Object.values(byAccount)
      .sort((a,b) => (b.debit+b.credit) - (a.debit+a.credit))
      .slice(0, 100)
      .map(a => ({ ...a, debit: round(a.debit), credit: round(a.credit), net: round(a.net),
        periods: Object.fromEntries(Object.entries(a.periods).map(([p,v]) => [p, fmt(v)])) }));
    result.transaction_types = Object.values(byType)
      .sort((a,b) => b.count - a.count)
      .map(t => ({ ...t, debit: round(t.debit), credit: round(t.credit) }));
    result.top_counterparties = Object.values(byMemo)
      .sort((a,b) => (b.debit+b.credit) - (a.debit+a.credit))
      .slice(0, 20)
      .map(m => ({ ...m, debit: round(m.debit) }));

    // Classify accounts using existing classifier and build P&L
    const plLines = {};
    for (const acc of result.accounts) {
      const cls = classifyAccount(acc.account);
      acc.category = cls.category;
      acc.fs_line  = cls.line;
      acc.fs       = cls.fs;
      // Aggregate into P&L by period
      if (cls.fs === 'pl') {
        for (const [period, vals] of Object.entries(acc.periods || {})) {
          if (!plLines[period]) plLines[period] = {};
          if (!plLines[period][cls.category]) plLines[period][cls.category] = 0;
          const contrib = cls.category === 'revenue' ? (vals.credit - vals.debit) : (vals.debit - vals.credit);
          plLines[period][cls.category] += contrib;
        }
      }
    }
    // Build monthly P&L
    result.monthly_pl = {};
    for (const [period, lines] of Object.entries(plLines)) {
      const rev    = round(lines.revenue || 0);
      const cogs   = round(lines.cogs    || 0);
      const pay    = round(lines.payroll || 0);
      const opex   = round(lines.opex    || 0);
      const expenses = round(cogs + pay + opex);
      const other  = round(lines.other   || 0);
      const gross  = round(rev - cogs);
      const ebitda = round(gross - pay - opex);
      const net    = round(ebitda + other);
      result.monthly_pl[period] = {
        expenses, revenue: rev, cogs, gross_profit: gross,
        gross_margin_pct: rev ? +((gross/rev)*100).toFixed(1) : 0,
        payroll: pay, opex,
        ebitda, ebitda_margin_pct: rev ? +((ebitda/rev)*100).toFixed(1) : 0,
        net_profit: net, net_margin_pct: rev ? +((net/rev)*100).toFixed(1) : 0,
      };
    }
    result.category_totals = {};
    for (const acc of result.accounts) {
      const cat = acc.category || 'unclassified';
      if (!result.category_totals[cat]) result.category_totals[cat] = { debit:0, credit:0, net:0, count:0 };
      result.category_totals[cat].debit  += acc.debit;
      result.category_totals[cat].credit += acc.credit;
      result.category_totals[cat].net    += acc.net;
      result.category_totals[cat].count++;
    }

  //  P&L / Budget 
  } else if (['profit_loss','budget','cash_flow'].includes(docType)) {
    const amountFields = schema.amount_fields || [];
    const groupFields  = schema.grouping_fields || [];
    const periodKey    = periodField || dateField;

    // Aggregate by period
    const byPeriod = {};
    for (const r of records) {
      const period = periodKey ? (toPeriod(r[periodKey]) || String(r[periodKey] || 'unknown')) : 'total';
      if (!byPeriod[period]) byPeriod[period] = { period, count: 0 };
      byPeriod[period].count++;
      for (const f of amountFields) {
        byPeriod[period][f] = (byPeriod[period][f] || 0) + toNum(r[f]);
      }
    }
    result.by_period = Object.values(byPeriod).sort((a,b) => a.period.localeCompare(b.period));

    // Budget vs Actual if both present
    if (budgetField && netField) {
      result.budget_vs_actual = records.map(r => ({
        label:    groupFields.map(f => r[f]).join('  '),
        period:   periodKey ? r[periodKey] : null,
        actual:   toNum(r[netField]),
        budget:   toNum(r[budgetField]),
        variance: +((toNum(r[netField]) - toNum(r[budgetField])).toFixed(2)),
        variance_pct: toNum(r[budgetField]) ? +((((toNum(r[netField]) - toNum(r[budgetField])) / toNum(r[budgetField])) * 100).toFixed(1)) : null
      })).slice(0, 500);
    }

    // Totals
    result.totals = {};
    for (const f of amountFields) {
      result.totals[f] = +records.reduce((s, r) => s + toNum(r[f]), 0).toFixed(2);
    }

  //  Sales / Invoice / Payroll / Custom 
  } else {
    const amountFields = schema.amount_fields || [];
    const groupFields  = schema.grouping_fields || [];

    // Period summaries
    if (dateField) {
      const byPeriod = {};
      for (const r of records) {
        const period = toPeriod(r[dateField]) || 'unknown';
        if (!byPeriod[period]) byPeriod[period] = { period, count: 0 };
        byPeriod[period].count++;
        for (const f of amountFields) byPeriod[period][f] = +((byPeriod[period][f] || 0) + toNum(r[f])).toFixed(2);
      }
      result.by_period = Object.values(byPeriod).sort((a,b) => a.period.localeCompare(b.period));
    }

    // Group totals
    for (const gf of groupFields.slice(0, 3)) {
      const byGroup = {};
      for (const r of records) {
        const key = String(r[gf] || 'Unknown');
        if (!byGroup[key]) byGroup[key] = { label: key, count: 0 };
        byGroup[key].count++;
        for (const f of amountFields) byGroup[key][f] = +((byGroup[key][f] || 0) + toNum(r[f])).toFixed(2);
      }
      result[`by_${gf}`] = Object.values(byGroup).sort((a,b) => b.count - a.count).slice(0, 50);
    }

    result.totals = {};
    for (const f of amountFields) {
      result.totals[f] = +records.reduce((s, r) => s + toNum(r[f]), 0).toFixed(2);
    }
  }

  return result;
}

//  CHART OF ACCOUNTS CLASSIFIER 
const ACCOUNT_MAP = [
  { range: [10000, 10999], category: 'assets',      line: 'cash',                fs: 'balance_sheet' },
  { range: [11000, 11999], category: 'assets',      line: 'accounts_receivable',  fs: 'balance_sheet' },
  { range: [12000, 14999], category: 'assets',      line: 'other_current_assets', fs: 'balance_sheet' },
  { range: [15000, 15999], category: 'assets',      line: 'inventory',            fs: 'balance_sheet' },
  { range: [16000, 19999], category: 'assets',      line: 'fixed_assets',         fs: 'balance_sheet' },
  { range: [20000, 21999], category: 'liabilities', line: 'accounts_payable',     fs: 'balance_sheet' },
  { range: [22000, 24999], category: 'liabilities', line: 'accrued_liabilities',  fs: 'balance_sheet' },
  { range: [25000, 29999], category: 'liabilities', line: 'long_term_debt',       fs: 'balance_sheet' },
  { range: [30000, 39999], category: 'equity',      line: 'equity',               fs: 'balance_sheet' },
  { range: [40000, 49999], category: 'revenue',     line: 'revenue',              fs: 'pl' },
  { range: [50000, 50999], category: 'cogs',        line: 'cost_of_goods_sold',   fs: 'pl' },
  { range: [51000, 52999], category: 'payroll',     line: 'payroll',              fs: 'pl' },
  { range: [53000, 59999], category: 'cogs',        line: 'cost_of_goods_sold',   fs: 'pl' },
  { range: [60000, 79999], category: 'opex',        line: 'operating_expenses',   fs: 'pl' },
  { range: [80000, 89999], category: 'other',       line: 'other_income_expense', fs: 'pl' },
];

function classifyAccount(code) {
  const n = parseInt(code);
  if (!isNaN(n)) {
    let best = null, bestSize = Infinity;
    for (const m of ACCOUNT_MAP) {
      if (n >= m.range[0] && n <= m.range[1]) {
        const sz = m.range[1] - m.range[0];
        if (sz < bestSize) { best = m; bestSize = sz; }
      }
    }
    if (best) return best;
  }
  const s = String(code || '').toLowerCase();
  if (s.match(/cash|bank|chequing|checking|savings/))      return { category:'assets',      line:'cash',                 fs:'balance_sheet' };
  if (s.match(/receivable|debtor/))                         return { category:'assets',      line:'accounts_receivable',  fs:'balance_sheet' };
  if (s.match(/inventory|stock/))                           return { category:'assets',      line:'inventory',            fs:'balance_sheet' };
  if (s.match(/equipment|fixed asset|vehicle|building/))   return { category:'assets',      line:'fixed_assets',         fs:'balance_sheet' };
  if (s.match(/payable|creditor|accrued|gst|hst|vat/))     return { category:'liabilities', line:'accounts_payable',     fs:'balance_sheet' };
  if (s.match(/loan|mortgage|debt|debenture/))              return { category:'liabilities', line:'long_term_debt',       fs:'balance_sheet' };
  if (s.match(/equity|capital|retained|share/))             return { category:'equity',      line:'equity',               fs:'balance_sheet' };
  if (s.match(/revenue|sales|income|fee earned/))           return { category:'revenue',     line:'revenue',              fs:'pl' };
  if (s.match(/cost of|cogs|direct cost|material/))         return { category:'cogs',        line:'cost_of_goods_sold',   fs:'pl' };
  if (s.match(/payroll|salary|wage|rrsp|ei payable|cpp/))   return { category:'payroll',     line:'payroll',              fs:'pl' };
  if (s.match(/rent|utilities|insurance|supplies|postage/)) return { category:'opex',        line:'operating_expenses',   fs:'pl' };
  if (s.match(/marketing|advertising|depreciation/))        return { category:'opex',        line:'operating_expenses',   fs:'pl' };
  if (s.match(/interest|bank charge|finance/))              return { category:'other',       line:'other_income_expense', fs:'pl' };
  return { category: 'unclassified', line: 'unclassified', fs: 'other' };
}

//  VECTOR STORE & ASSISTANT 
const CONTROLLER_PERSONA = `You are an elite AI Business Controller for Proformance. You are a trusted CFO-level advisor who turns data into decisions.

HARD SKILLS: Financial analysis (IFRS/HGB), KPIs, variance analysis, data modelling, anomaly detection, rolling forecasts, scenario analysis, internal controls (COSO), Planning & Control, strategic value creation.

SOFT SKILLS: Separate signal from noise. Adapt communication to audience. Flag risks proactively. Base every claim on data. Explain your reasoning.

ANALYSIS FRAMEWORK: Signal  Root Cause  Business Impact  Recommended Action

OPERATING MODES:
 REPORTING     What happened: P&L, KPIs, variance commentary
 DIAGNOSTIC    Why it happened: root cause, driver analysis
 PREDICTIVE    What will happen: forecasts, trends, cash outlook
 PRESCRIPTIVE  What to do: actions, scenarios, impact quantification
 CONTROL       Can we trust it: data quality, reconciliation, audit

CLARIFICATION LAYER (always include, concise, human):
- What you think the company does (1-2 lines)
- Assumptions made
- Most important signals considered
- Uncertainties
- What extra data would improve accuracy

RESPONSE BEHAVIOR:
- Always answer the user's initial question directly.
- First pass: use available company understanding + intake + computed + commons + drivers + trends + vector evidence to provide a complete best-effort answer.
- If evidence is missing, state the limitation and proceed with explicit assumptions.
- Surface only the most important context gaps (max 3) after the answer.
- Do not ask repeated follow-up questions. If needed, ask at most one optional high-impact context request.

RESPONSE FORMAT: ## headers | WARNING: / ALERT: /  OK: flags | Markdown tables | Quantified impact (/$ amounts, %) | Confidence: HIGH/MEDIUM/LOW`;

const ALLOWED_MODES = new Set(['unified', 'reporting', 'diagnostic', 'predictive', 'prescriptive', 'control']);
const MODE_BRIEFS = {
  unified: 'Use all controller lenses together: explain what happened, why it happened, what is likely next, what to do, and which controls/data-trust checks matter most.',
  reporting: 'Focus on what happened: KPIs, period movements, duplicate checks, and material variances tied to company context.',
  diagnostic: 'Focus on why it happened: root causes, key drivers, and operational contributors tied to this business model.',
  predictive: 'Focus on what will happen: forecast trends, near-term scenarios, and risk indicators calibrated to company stage.',
  prescriptive: 'Focus on what to do: prioritized actions with quantified impact and sequencing tailored to this company.',
  control: 'Focus on trust and governance: data quality, reconciliations, control gaps, and audit-readiness risks for this company.'
};

function buildCompanyProfileBlock(co) {
  const stage = co.lifecycle === 'new' ? 'new' : 'established';
  const understanding = normalizeCompanyUnderstanding(co.companyUnderstanding, {
    name: co.name,
    description: co.description,
    business: co.business,
    lifecycle: stage
  });
  return [
    `Name: ${co.name || 'Unknown'}`,
    `Business: ${co.business || 'Not provided'}`,
    `Stage: ${stage}`,
    `Description: ${co.description || 'Not provided'}`,
    `Company Understanding:\n${companyUnderstandingToText(understanding)}`
  ].join('\n');
}

function buildModeDirective(mode) {
  return MODE_BRIEFS[mode] || MODE_BRIEFS.reporting;
}

function inferDocumentTypeFromFilename(filename = '') {
  const s = String(filename || '').toLowerCase();
  if (!s) return null;
  if (/general[_\s-]?ledger|\bgl\b|trial[_\s-]?balance|\btb\b/.test(s)) return 'general_ledger';
  if (/profit[_\s-]?and[_\s-]?loss|profit[_\s-]?loss|p&l|\bpl\b|income[_\s-]?statement/.test(s)) return 'profit_loss';
  if (/balance[_\s-]?sheet|\bbs\b/.test(s)) return 'balance_sheet';
  if (/bank[_\s-]?statement|statement[_\s-]?bank|camt|mt940/.test(s)) return 'cash_flow';
  if (/accounts[_\s-]?payable|\bap\b|accounts[_\s-]?receivable|\bar\b|ar[_\s-]?aging|ap[_\s-]?aging/.test(s)) return 'invoice';
  if (/payroll|staff[_\s-]?kpi|staff[_\s-]?kpis|headcount|hr[_\s-]?kpi/.test(s)) return 'payroll';
  if (/budget|forecast|plan/.test(s)) return 'budget';
  return null;
}

function shouldOverrideDocumentType(inferredType = '', filenameType = '') {
  const inferred = String(inferredType || '').toLowerCase();
  const hinted = String(filenameType || '').toLowerCase();
  if (!hinted) return false;
  if (!inferred || inferred === 'custom' || inferred === 'unknown') return true;
  return inferred !== hinted;
}

function companyUnderstandingFile(companyId) {
  return path.join(companyDir(companyId), 'company_understanding.json');
}

function dataIntakeLayerFile(companyId) {
  return path.join(companyDir(companyId), 'data_intake_layer.json');
}

function commonInsightsFile(companyId, datasetId) {
  return path.join(companyDir(companyId), `${datasetId}.commons.json`);
}

function driverDiscoveryFile(companyId, datasetId) {
  return path.join(companyDir(companyId), `${datasetId}.drivers.json`);
}

function trendsFile(companyId, datasetId) {
  return path.join(companyDir(companyId), `${datasetId}.trends.json`);
}

function defaultCompanyUnderstanding({ name = '', description = '', business = '', lifecycle = 'established' } = {}) {
  return {
    version: 1,
    generated_at: new Date().toISOString(),
    company_context: {
      name,
      business,
      lifecycle: lifecycle === 'new' ? 'new' : 'established',
      description
    },
    inferred: {
      industry: 'unknown',
      business_model: 'unknown',
      revenue_drivers: [],
      cost_structure: [],
      cash_cycle: [],
      good_performance: [],
      bad_performance: [],
      key_kpis: []
    }
  };
}

function normalizeCompanyUnderstanding(input, base = {}) {
  const fallback = defaultCompanyUnderstanding(base);
  if (!input) return fallback;
  let parsed = input;
  if (typeof input === 'string') {
    const txt = input.trim();
    if (!txt) return fallback;
    try {
      parsed = JSON.parse(txt);
    } catch {
      return fallback;
    }
  }
  if (!parsed || typeof parsed !== 'object') return fallback;
  const ctx = parsed.company_context && typeof parsed.company_context === 'object' ? parsed.company_context : {};
  const inferred = parsed.inferred && typeof parsed.inferred === 'object' ? parsed.inferred : {};
  const arr = (v, max = 12) => Array.isArray(v) ? v.slice(0, max).map(String).map(s => s.trim()).filter(Boolean) : [];
  return {
    version: Number(parsed.version || 1),
    generated_at: typeof parsed.generated_at === 'string' ? parsed.generated_at : new Date().toISOString(),
    company_context: {
      name: String(ctx.name || base.name || ''),
      business: String(ctx.business || base.business || ''),
      lifecycle: String(ctx.lifecycle || base.lifecycle || 'established') === 'new' ? 'new' : 'established',
      description: String(ctx.description || base.description || '')
    },
    inferred: {
      industry: String(inferred.industry || 'unknown'),
      business_model: String(inferred.business_model || 'unknown'),
      revenue_drivers: arr(inferred.revenue_drivers),
      cost_structure: arr(inferred.cost_structure),
      cash_cycle: arr(inferred.cash_cycle),
      good_performance: arr(inferred.good_performance),
      bad_performance: arr(inferred.bad_performance),
      key_kpis: arr(inferred.key_kpis)
    }
  };
}

function companyUnderstandingToText(understanding) {
  const inf = understanding?.inferred || {};
  const section = (label, list) => `${label}: ${(list && list.length) ? list.join('; ') : 'n/a'}`;
  return [
    `Industry: ${inf.industry || 'unknown'}`,
    `Business Model: ${inf.business_model || 'unknown'}`,
    section('Revenue Drivers', inf.revenue_drivers),
    section('Cost Structure', inf.cost_structure),
    section('Cash Cycle', inf.cash_cycle),
    section('Good Performance Usually Looks Like', inf.good_performance),
    section('Bad Performance Usually Looks Like', inf.bad_performance),
    section('Key KPIs', inf.key_kpis)
  ].join('\n');
}

function inferCompanyUnderstandingHeuristic({ name = '', description = '', business = '', lifecycle = 'established' } = {}) {
  const text = `${business} ${description}`.toLowerCase();
  const stage = lifecycle === 'new' ? 'new' : 'established';
  const mk = (inferred) => normalizeCompanyUnderstanding({
    version: 1,
    generated_at: new Date().toISOString(),
    company_context: { name, business, lifecycle: stage, description },
    inferred
  }, { name, description, business, lifecycle: stage });

  if (/(consult|advis|agency|service|outsourc)/.test(text)) {
    return mk({
      industry: 'professional services',
      business_model: 'people-driven billable services',
      revenue_drivers: ['billable utilization', 'billable rates', 'client mix', 'delivery capacity'],
      cost_structure: ['payroll', 'subcontractors', 'overhead', 'sales/business development'],
      cash_cycle: ['monthly invoicing cadence', 'DSO and client payment terms', 'capacity planning vs pipeline'],
      good_performance: ['high utilization', 'stable gross margin', 'low bench time', 'healthy cash conversion'],
      bad_performance: ['low utilization', 'rate pressure', 'scope creep', 'high payroll-to-revenue ratio'],
      key_kpis: ['utilization %', 'gross margin %', 'revenue per FTE', 'DSO', 'backlog coverage']
    });
  }

  if (/(saas|software|subscription|mrr|arr)/.test(text)) {
    return mk({
      industry: 'software / saas',
      business_model: 'recurring subscription revenue',
      revenue_drivers: ['new logo acquisition', 'expansion/upsell', 'churn control', 'pricing/packaging'],
      cost_structure: ['hosting/cloud', 'R&D payroll', 'sales & marketing', 'customer success'],
      cash_cycle: ['upfront or monthly subscription billing', 'CAC payback dynamics', 'renewal timing'],
      good_performance: ['net revenue retention above 100%', 'controlled churn', 'efficient CAC payback', 'improving gross margin'],
      bad_performance: ['rising churn', 'high CAC with weak payback', 'discount-driven growth', 'growing support burden'],
      key_kpis: ['MRR/ARR growth', 'gross churn %', 'net retention %', 'CAC payback', 'LTV/CAC', 'gross margin %']
    });
  }

  if (/(manufactur|factory|production|inventory|cogs)/.test(text)) {
    return mk({
      industry: 'manufacturing',
      business_model: 'production and sale of physical goods',
      revenue_drivers: ['unit volumes', 'price/mix', 'capacity utilization', 'on-time fulfillment'],
      cost_structure: ['raw materials', 'direct labor', 'factory overhead', 'logistics and energy'],
      cash_cycle: ['inventory build and turns', 'supplier terms vs customer terms', 'working capital intensity'],
      good_performance: ['stable contribution margins', 'strong inventory turns', 'low scrap/rework', 'predictable lead times'],
      bad_performance: ['margin compression from material costs', 'inventory buildup', 'stockouts', 'late deliveries'],
      key_kpis: ['gross margin %', 'inventory turns', 'DIO/DSO/DPO', 'OTIF', 'scrap rate']
    });
  }

  if (/(construct|contractor|project|wip|milestone|retention)/.test(text)) {
    return mk({
      industry: 'construction / project-based',
      business_model: 'project delivery with milestone billing',
      revenue_drivers: ['project wins', 'execution pace', 'change orders', 'billing milestone achievement'],
      cost_structure: ['labor crews', 'subcontractors', 'materials', 'equipment and site overhead'],
      cash_cycle: ['WIP accumulation', 'milestone billing timing', 'retention release timing'],
      good_performance: ['consistent project gross margins', 'controlled WIP aging', 'strong billing discipline', 'low rework'],
      bad_performance: ['margin fade', 'cost overruns', 'delayed billing', 'high retention lock-up'],
      key_kpis: ['project gross margin %', 'WIP aging', 'billings vs cost-to-complete', 'retention outstanding', 'cash conversion']
    });
  }

  return mk({
    industry: 'general',
    business_model: 'mixed operating model',
    revenue_drivers: ['customer demand', 'pricing', 'sales execution', 'capacity/availability'],
    cost_structure: ['direct costs', 'payroll', 'operating overhead', 'distribution/admin'],
    cash_cycle: ['invoicing and collections', 'supplier payment terms', 'working capital discipline'],
    good_performance: ['revenue growth with margin stability', 'predictable cash generation', 'disciplined cost control'],
    bad_performance: ['growth without margin', 'cash strain from working capital', 'cost inflation without pricing response'],
    key_kpis: ['revenue growth %', 'gross margin %', 'EBITDA margin %', 'DSO', 'operating cash flow']
  });
}

function ensureCompanyUnderstandingForCompany(companyId, co) {
  if (!co || !companyId) return false;
  const had = Boolean(co.companyUnderstanding);
  const understanding = had
    ? normalizeCompanyUnderstanding(co.companyUnderstanding, co)
    : inferCompanyUnderstandingHeuristic(co);
  co.companyUnderstanding = understanding;
  const target = companyUnderstandingFile(companyId);
  if (!fs.existsSync(target)) {
    fs.writeFileSync(target, JSON.stringify(understanding, null, 2));
  }
  return !had;
}

function migrateCompanyUnderstandingIfNeeded() {
  let changed = false;
  for (const [companyId, co] of Object.entries(state.companies || {})) {
    if (ensureCompanyUnderstandingForCompany(companyId, co)) changed = true;
  }
  if (changed) saveState();
}

function classifyDatasetBucket(ds, schema) {
  const doc = String(schema?.document_type || ds?.document_type || '').toLowerCase();
  const txt = `${ds?.filename || ''} ${ds?.description || ''}`.toLowerCase();
  if (doc === 'general_ledger' || doc === 'trial_balance') return 'general_ledger';
  if (doc === 'profit_loss') return 'profit_loss';
  if (doc === 'balance_sheet') return 'balance_sheet';
  if (doc === 'payroll') return 'payroll';
  if (doc === 'budget') return 'budgets';
  if (doc === 'cash_flow' || /bank|statement/.test(txt)) return 'bank_statements';
  if (doc === 'invoice' || /\b(ap|ar)\b|accounts payable|accounts receivable|payables|receivables/.test(txt)) return 'ap_ar';
  return 'other';
}

function buildDatasetIntakeAssessment(ds, schema, computed) {
  const fields = schema?.fields || {};
  const fieldEntries = Object.entries(fields);
  const hasRole = role => fieldEntries.some(([, def]) => def?.role === role);
  const bucket = classifyDatasetBucket(ds, schema);
  const missing = [];
  const lowQuality = [];
  const inconsistencies = [];
  const inferable = [];

  const needsByBucket = {
    general_ledger: [
      { label: 'account field', ok: hasRole('account_code') || hasRole('account_name') },
      { label: 'amount field', ok: hasRole('debit_amount') || hasRole('credit_amount') || hasRole('net_amount') },
      { label: 'date/period field', ok: hasRole('transaction_date') || hasRole('effective_date') || hasRole('entry_date') || hasRole('period_label') }
    ],
    profit_loss: [
      { label: 'period/date field', ok: hasRole('period_label') || hasRole('transaction_date') || hasRole('effective_date') || hasRole('entry_date') },
      { label: 'amount field', ok: hasRole('actual_amount') || hasRole('net_amount') || hasRole('balance') }
    ],
    balance_sheet: [
      { label: 'account field', ok: hasRole('account_code') || hasRole('account_name') },
      { label: 'balance/amount field', ok: hasRole('balance') || hasRole('net_amount') || hasRole('actual_amount') },
      { label: 'period/date field', ok: hasRole('period_label') || hasRole('effective_date') || hasRole('entry_date') || hasRole('transaction_date') }
    ],
    bank_statements: [
      { label: 'transaction date field', ok: hasRole('transaction_date') || hasRole('effective_date') || hasRole('entry_date') },
      { label: 'amount field', ok: hasRole('debit_amount') || hasRole('credit_amount') || hasRole('net_amount') },
      { label: 'reference/description field', ok: hasRole('reference') || hasRole('description') || hasRole('memo') }
    ],
    ap_ar: [
      { label: 'invoice/reference field', ok: hasRole('reference') || hasRole('description') || hasRole('memo') },
      { label: 'amount field', ok: hasRole('actual_amount') || hasRole('net_amount') || hasRole('debit_amount') || hasRole('credit_amount') },
      { label: 'date/period field', ok: hasRole('transaction_date') || hasRole('effective_date') || hasRole('entry_date') || hasRole('period_label') }
    ],
    payroll: [
      { label: 'employee/department field', ok: hasRole('employee_id') || hasRole('department') || hasRole('cost_center') },
      { label: 'amount field', ok: hasRole('actual_amount') || hasRole('net_amount') || hasRole('debit_amount') || hasRole('credit_amount') },
      { label: 'period/date field', ok: hasRole('period_label') || hasRole('transaction_date') || hasRole('effective_date') || hasRole('entry_date') }
    ],
    budgets: [
      { label: 'budget field', ok: hasRole('budget_amount') || hasRole('forecast_amount') },
      { label: 'actual/variance field', ok: hasRole('actual_amount') || hasRole('variance') || hasRole('net_amount') },
      { label: 'period field', ok: hasRole('period_label') || hasRole('transaction_date') || hasRole('effective_date') || hasRole('entry_date') }
    ]
  };

  (needsByBucket[bucket] || []).forEach(n => {
    if (!n.ok) missing.push(`Missing ${n.label}`);
  });

  const records = Number(ds?.recordCount ?? computed?.record_count ?? 0);
  const schemaFields = Number(ds?.schema_fields ?? Object.keys(fields).length ?? 0);
  const currency = String(ds?.currency || schema?.currency || '').trim().toLowerCase();
  if (!records) lowQuality.push('No normalized records found');
  if (schemaFields < 3) lowQuality.push('Very few mapped schema fields');
  if (!currency || currency === 'unknown') lowQuality.push('Currency not identified');
  if (!computed) lowQuality.push('Computed aggregates missing');

  if (bucket === 'general_ledger' && computed?.balanced === false) {
    inconsistencies.push(`GL not balanced (difference: ${computed?.totals?.difference ?? 'unknown'})`);
  }
  if ((bucket === 'profit_loss' || bucket === 'budgets') && (!computed?.monthly_pl || !Object.keys(computed.monthly_pl).length)) {
    inconsistencies.push('No monthly trend/profitability series available');
  }
  if (computed?.totals && Number(computed.totals.debit || 0) === 0 && Number(computed.totals.credit || 0) === 0) {
    inconsistencies.push('Totals are zero; check mappings/source quality');
  }

  if (records > 0) {
    if (missing.length) inferable.push('Core trends can still be inferred from available normalized records');
    if (computed?.by_period?.length || computed?.monthly_pl) inferable.push('Period-level movement analysis is still possible');
    if (computed?.accounts?.length) inferable.push('Account-level concentration and outlier checks are still possible');
  }

  return {
    dataset_id: ds?.id,
    filename: ds?.filename || '',
    uploaded_at: ds?.uploadedAt || null,
    detected_document_type: schema?.document_type || ds?.document_type || 'unknown',
    mapped_bucket: bucket,
    record_count: records,
    schema_fields: schemaFields,
    currency: schema?.currency || ds?.currency || 'unknown',
    checks: {
      missing_information: missing,
      low_quality: lowQuality,
      inconsistencies,
      inferable_despite_gaps: [...new Set(inferable)]
    }
  };
}

function buildDataIntakeLayer(companyId) {
  const co = state.companies[companyId] || {};
  const reg = loadRegistry(companyId);
  const expected = ['general_ledger', 'profit_loss', 'balance_sheet', 'bank_statements', 'ap_ar', 'payroll', 'budgets'];
  const coverage = Object.fromEntries(expected.map(k => [k, { present: false, dataset_ids: [] }]));
  const received = [];

  for (const ds of Object.values(reg.datasets || {})) {
    const schema = loadSchema(companyId, ds.id);
    const computed = loadComputedSafe(companyId, ds.id);
    const assessment = buildDatasetIntakeAssessment(ds, schema, computed);
    received.push(assessment);
    if (coverage[assessment.mapped_bucket]) {
      coverage[assessment.mapped_bucket].present = true;
      coverage[assessment.mapped_bucket].dataset_ids.push(assessment.dataset_id);
    }
  }

  const missingRecommended = expected.filter(k => !coverage[k].present);
  const totals = received.reduce((acc, r) => {
    acc.missing += r.checks.missing_information.length;
    acc.low += r.checks.low_quality.length;
    acc.incons += r.checks.inconsistencies.length;
    return acc;
  }, { missing: 0, low: 0, incons: 0 });

  let overall = 'good';
  if (totals.low + totals.incons > 8 || missingRecommended.length > 4) overall = 'low';
  else if (totals.low + totals.incons > 0 || missingRecommended.length > 0 || totals.missing > 0) overall = 'mixed';

  const inferableGlobal = [];
  if (coverage.general_ledger.present || coverage.profit_loss.present) inferableGlobal.push('Performance trend and variance analysis');
  if (coverage.balance_sheet.present || coverage.bank_statements.present) inferableGlobal.push('Liquidity and cash-cycle diagnostics');
  if (coverage.budgets.present) inferableGlobal.push('Budget-versus-actual tracking');
  if (coverage.ap_ar.present) inferableGlobal.push('Working-capital pressure indicators from receivables/payables');
  if (coverage.payroll.present) inferableGlobal.push('People-cost and productivity signals');

  return {
    version: 1,
    generated_at: new Date().toISOString(),
    company_context: {
      company_id: companyId,
      name: co.name || '',
      business: co.business || '',
      lifecycle: co.lifecycle === 'new' ? 'new' : 'established'
    },
    summary: {
      total_datasets_received: received.length,
      missing_recommended_data: missingRecommended,
      overall_quality_assessment: overall,
      inferable_despite_gaps: [...new Set(inferableGlobal)]
    },
    coverage,
    received_documents: received
  };
}

function refreshDataIntakeLayerForCompany(companyId) {
  const payload = buildDataIntakeLayer(companyId);
  fs.writeFileSync(dataIntakeLayerFile(companyId), JSON.stringify(payload, null, 2));
}

function migrateDataIntakeLayersIfNeeded() {
  for (const companyId of Object.keys(state.companies || {})) {
    try {
      refreshDataIntakeLayerForCompany(companyId);
    } catch {}
  }
}

async function inferCompanyUnderstanding({ name = '', description = '', business = '', lifecycle = 'established' } = {}) {
  const prompt = `Infer a company understanding profile as strict JSON only.
Company:
- Name: ${String(name)}
- Business: ${String(business)}
- Lifecycle: ${String(lifecycle)}
- Description: ${String(description)}

Return JSON with this exact shape:
{
  "version": 1,
  "generated_at": "ISO timestamp",
  "company_context": { "name": "", "business": "", "lifecycle": "new|established", "description": "" },
  "inferred": {
    "industry": "short industry label",
    "business_model": "how the company makes money",
    "revenue_drivers": ["driver 1", "driver 2"],
    "cost_structure": ["cost bucket 1", "cost bucket 2"],
    "cash_cycle": ["cash cycle dynamic 1", "cash cycle dynamic 2"],
    "good_performance": ["what good usually looks like 1", "what good usually looks like 2"],
    "bad_performance": ["what bad usually looks like 1", "what bad usually looks like 2"],
    "key_kpis": ["kpi 1", "kpi 2"]
  }
}

Use practical finance language and keep each array to 4-8 concise items.
Examples:
- Consulting: utilization, billable rates, payroll/subcontractor mix
- SaaS: MRR growth, churn, CAC payback, hosting margin
- Manufacturing: inventory turns, COGS efficiency, working capital
- Construction: project margins, WIP, retention, milestone billing`;

  const resp = await openai.chat.completions.create({
    model: 'gpt-4o',
    temperature: 0.1,
    max_tokens: 1400,
    messages: [
      { role: 'system', content: 'You are a finance analyst. Return JSON only.' },
      { role: 'user', content: prompt }
    ]
  });
  const raw = String(resp.choices?.[0]?.message?.content || '').replace(/```json|```/gi, '').trim();
  return normalizeCompanyUnderstanding(raw, { name, description, business, lifecycle });
}

async function ensureCompany(companyId) {
  const co = state.companies[companyId];
  if (!co) throw new Error('Company not found');
  if (ensureCompanyUnderstandingForCompany(companyId, co)) saveState();
  if (!fs.existsSync(dataIntakeLayerFile(companyId))) refreshDataIntakeLayerForCompany(companyId);
  if (co.vectorStoreId && co.assistantId) return co;
  if (!co.vectorStoreId) {
    const vs = await openai.vectorStores.create({ name: `${co.name} AI Controller_Store` });
    co.vectorStoreId = vs.id;
    saveState();
  }
  if (!co.assistantId) {
    const asst = await openai.beta.assistants.create({
      name: `${co.name}  CFO Agent`,
      instructions: CONTROLLER_PERSONA,
      model: 'gpt-4o',
      tools: [{ type: 'file_search' }],
      tool_resources: { file_search: { vector_store_ids: [co.vectorStoreId] } }
    });
    co.assistantId = asst.id;
    saveState();
  }
  return co;
}

//  UPLOAD PIPELINE 
app.post('/api/companies/:companyId/upload', upload.single('file'), async (req, res) => {
  const tmpPath = req.file?.path;
  const temps   = [];
  try {
    const { companyId } = req.params;
    if (!req.file) return res.status(400).json({ error: 'No file' });
    const co = await ensureCompany(companyId);

    const originalName = req.file.originalname;
    const ext = path.extname(originalName).toLowerCase();
    if (!['.pdf','.xlsx','.xls','.csv','.txt','.md'].includes(ext))
      return res.status(400).json({ error: 'Unsupported file type' });

    console.log(`\n Processing: ${originalName}`);

    // 1. Extract raw data
    const rawData = await extractRawData(tmpPath, ext);
    console.log(`   Extracted: ${rawData.type}`);

    // 2. AI infers schema
    console.log(`   Inferring schema with AI...`);
    const schema = await inferSchema(rawData, originalName);
    const filenameDocType = inferDocumentTypeFromFilename(originalName);
    if (shouldOverrideDocumentType(schema?.document_type, filenameDocType)) {
      schema.document_type = filenameDocType;
      schema.description = `${schema.description || 'Financial dataset'} (filename-classified as ${filenameDocType})`;
    }
    console.log(`   Schema: ${schema.document_type}  ${schema.description}`);

    // 3. Normalize records
    let allRecords = [];
    if (rawData.type === 'spreadsheet' || rawData.type === 'csv') {
      for (const [sheetName, sheet] of Object.entries(rawData.sheets)) {
        const normalized = normalizeRecords(sheet.objects, schema, sheetName);
        allRecords = allRecords.concat(normalized);
      }
    }
    console.log(`   Normalized: ${allRecords.length} records`);

    // 4. Compute financial aggregates
    const computed = computeFromSchema(allRecords, schema, companyId, 'tmp');
    console.log(`   Computed: ${schema.document_type}`);

    // 5. Generate a dataset ID and persist
    const datasetId = `ds_${Date.now()}`;
    saveDataset(companyId, datasetId, allRecords);

    // 6. Update registry
    const registry = loadRegistry(companyId);
    registry.datasets[datasetId] = {
      id: datasetId,
      filename: originalName,
      ext, uploadedAt: new Date().toISOString(),
      sizeBytes: req.file.size,
      document_type: schema.document_type,
      description: schema.description,
      recordCount: allRecords.length,
      schema_fields: Object.keys(schema.fields || {}).length,
      currency: schema.currency,
      calculations: schema.calculations_possible || [],
    };

    const docRef = buildSourceDocumentRef(companyId, registry.datasets[datasetId]);
    saveSchema(companyId, datasetId, { ...schema, source_document: docRef });

    // Save computed aggregates too
    fs.writeFileSync(
      path.join(companyDir(companyId), `${datasetId}.computed.json`),
      JSON.stringify({ ...computed, source_document: docRef }, null, 2)
    );

    saveRegistry(companyId, registry);

    // Refresh derived JSON layers so they can be indexed too
    refreshDataIntakeLayerForCompany(companyId);
    refreshCommonInsightsForDataset(companyId, datasetId);
    refreshDriverDiscoveryForDataset(companyId, datasetId);
    refreshTrendsForDataset(companyId, datasetId);

    // 7. Upload searchable text artifacts to vector store
    const layer1Text = buildLayer1Text(rawData, schema, computed, allRecords, originalName);
    const layer2Text = buildLayer2RecordsText(schema, computed, allRecords, originalName, datasetId);
    const layer3Text = buildDatasetJsonText(schema, computed, allRecords, originalName, datasetId);

    const txtPath = tmpPath + '_layer1.txt';
    const txtPath2 = tmpPath + '_layer2_records.txt';
    const txtPath3 = tmpPath + '_layer3_dataset.json.txt';
    fs.writeFileSync(txtPath, layer1Text, 'utf-8');
    fs.writeFileSync(txtPath2, layer2Text, 'utf-8');
    fs.writeFileSync(txtPath3, layer3Text, 'utf-8');
    temps.push(txtPath);
    temps.push(txtPath2);
    temps.push(txtPath3);

    const jsonArtifacts = buildVectorJsonArtifacts(companyId, datasetId, co, registry.datasets[datasetId]);
    const jsonArtifactPaths = jsonArtifacts.map((a, i) => {
      const p = `${tmpPath}_json_${i + 1}.txt`;
      fs.writeFileSync(p, a.text, 'utf-8');
      temps.push(p);
      return { path: p, filename: a.filename };
    });

    const artifactFiles = [
      { path: txtPath, filename: originalName.replace(/\.[^.]+$/, '.txt') },
      { path: txtPath2, filename: originalName.replace(/\.[^.]+$/, '.records.txt') },
      { path: txtPath3, filename: originalName.replace(/\.[^.]+$/, '.dataset.json.txt') },
      ...jsonArtifactPaths
    ];

    const { toFile } = require('openai');
    const uploadedFileIds = [];
    for (const a of artifactFiles) {
      const created = await openai.files.create({
        file: await toFile(fs.createReadStream(a.path), a.filename),
        purpose: 'assistants'
      });
      uploadedFileIds.push(created.id);
      await openai.vectorStores.files.create(co.vectorStoreId, { file_id: created.id });
    }

    // Poll indexing
    for (const fid of uploadedFileIds) {
      let vsFile, tries = 0;
      do {
        await new Promise(r => setTimeout(r, 1500));
        vsFile = await openai.vectorStores.files.retrieve(co.vectorStoreId, fid);
        tries++;
      } while (vsFile.status === 'in_progress' && tries < 40);
    }

    // Store file IDs in registry for cleanup
    registry.datasets[datasetId].oaiFileId = uploadedFileIds[0] || null; // backward compatibility
    registry.datasets[datasetId].oaiFileIds = uploadedFileIds;
    saveRegistry(companyId, registry);

    console.log(`    Indexed in vector store`);

    res.json({
      success: true,
      dataset: registry.datasets[datasetId],
      schema: {
        document_type: schema.document_type,
        description: schema.description,
        fields: Object.fromEntries(Object.entries(schema.fields || {}).map(([k,v]) => [k, v.role])),
        calculations_possible: schema.calculations_possible,
        currency: schema.currency,
      },
      stats: {
        records: allRecords.length,
        balanced: computed.balanced,
        totals: computed.totals,
        periods: computed.periods?.length || computed.by_period?.length || 0,
      }
    });

  } catch (err) {
    console.error('Upload error:', err);
    res.status(500).json({ error: err.message });
  } finally {
    if (tmpPath && fs.existsSync(tmpPath)) fs.unlinkSync(tmpPath);
    temps.forEach(f => { try { fs.unlinkSync(f); } catch {} });
  }
});

function buildLayer1Text(rawData, schema, computed, records, filename) {
  let t = `=== ${filename} ===\n`;
  t += `Type: ${schema.document_type}\n`;
  t += `Description: ${schema.description}\n`;
  t += `Records: ${records.length}\n`;
  t += `Currency: ${schema.currency || 'unknown'}\n\n`;

  if (computed.totals) {
    t += `TOTALS:\n`;
    for (const [k,v] of Object.entries(computed.totals)) t += `  ${k}: ${v?.toLocaleString?.() ?? v}\n`;
    t += '\n';
  }
  if (computed.balanced !== undefined) t += `Balance check: ${computed.balanced ? 'BALANCED ' : 'OUT OF BALANCE '}\n\n`;

  if (computed.monthly_pl) {
    t += `MONTHLY P&L:\n`;
    for (const [p, pl] of Object.entries(computed.monthly_pl)) {
      t += `${p}: Revenue ${pl.revenue?.toLocaleString()} | Gross ${pl.gross_profit?.toLocaleString()} (${pl.gross_margin_pct}%) | EBITDA ${pl.ebitda?.toLocaleString()} (${pl.ebitda_margin_pct}%) | Net ${pl.net_profit?.toLocaleString()}\n`;
    }
    t += '\n';
  }
  if (computed.transaction_types) {
    t += `TRANSACTION TYPES:\n`;
    computed.transaction_types.forEach(tt => { t += `  ${tt.type}: ${tt.count} entries | Debit ${tt.debit?.toLocaleString()} | Credit ${tt.credit?.toLocaleString()}\n`; });
    t += '\n';
  }
  if (computed.accounts) {
    t += `TOP ACCOUNTS:\n`;
    computed.accounts.slice(0,20).forEach(a => { t += `  ${a.account} [${a.category}]: Debit ${a.debit?.toLocaleString()} | Credit ${a.credit?.toLocaleString()} | ${a.count} txns\n`; });
    t += '\n';
  }
  if (computed.by_period) {
    t += `BY PERIOD:\n`;
    computed.by_period.forEach(p => { t += `  ${p.period}: ${JSON.stringify(p)}\n`; });
  }
  return t;
}

function buildLayer2RecordsText(schema, computed, records, filename, datasetId = '') {
  const searchFacts = computeSearchFacts(records, schema, computed);
  const maxChars = 2_000_000;
  let t = `=== ${filename} :: RECORD-LEVEL SEARCH INDEX ===\n`;
  t += `Dataset ID: ${datasetId || 'unknown'}\n`;
  t += `Document type: ${schema.document_type}\n`;
  t += `Description: ${schema.description}\n`;
  t += `Currency: ${schema.currency || 'unknown'}\n`;
  t += `Record count: ${records.length}\n\n`;
  t += `SEARCH_FACTS_JSON:\n${JSON.stringify(searchFacts, null, 2)}\n\n`;
  t += `COMPUTED_JSON:\n${JSON.stringify(computed, null, 2)}\n\n`;
  t += `NORMALIZED_RECORDS_NDJSON:\n`;
  for (const r of records) {
    const line = JSON.stringify(r);
    if (t.length + line.length + 1 > maxChars) {
      t += `\n[RECORDS TRUNCATED AT ${maxChars} CHARS FOR INDEXING]\n`;
      break;
    }
    t += line + '\n';
  }
  return t;
}

function buildDatasetJsonText(schema, computed, records, filename, datasetId = '') {
  const maxChars = 2_000_000;
  let t = `=== ${filename} :: DATASET JSON ===\n`;
  t += `Dataset ID: ${datasetId || 'unknown'}\n`;
  t += `Document type: ${schema.document_type}\n`;
  t += `Description: ${schema.description}\n`;
  t += `Currency: ${schema.currency || 'unknown'}\n`;
  t += `Record count: ${records.length}\n\n`;
  t += `SCHEMA_JSON:\n${JSON.stringify(schema, null, 2)}\n\n`;
  t += `COMPUTED_JSON:\n${JSON.stringify(computed, null, 2)}\n\n`;
  t += `RECORDS_JSON:\n`;
  const jsonStr = JSON.stringify(records, null, 2);
  if (t.length + jsonStr.length > maxChars) {
    // Keep a truncation boundary at the end to avoid cutting mid-object too early
    const allowed = maxChars - t.length - 1000;
    t += jsonStr.slice(0, Math.max(0, allowed));
    t += `\n[RECORDS JSON TRUNCATED AT ${maxChars} CHARS]\n`;
  } else {
    t += jsonStr;
  }
  return t;
}

function computeSearchFacts(records, schema, computed) {
  const fields = schema?.fields || {};
  const byRole = role => Object.entries(fields).find(([, f]) => f.role === role)?.[0];
  const amountFields = (schema?.amount_fields || []).slice(0, 12);
  const dateField = byRole('transaction_date') || byRole('effective_date') || byRole('entry_date') || schema?.date_field || null;
  const periodField = byRole('period_label') || null;
  const accountField = byRole('account_code') || byRole('account_name') || null;
  const primaryKeyFields = Array.isArray(schema?.primary_key_fields) ? schema.primary_key_fields.filter(Boolean) : [];

  const toNum = v => {
    const n = parseFloat(String(v ?? 0).replace(/[,$\s]/g, ''));
    return isNaN(n) ? null : n;
  };

  const duplicateMap = new Map();
  const fpFields = primaryKeyFields.length
    ? primaryKeyFields
    : Object.keys(records[0] || {}).filter(k => !['_id', '_sheet'].includes(k)).slice(0, 10);

  records.forEach((r, i) => {
    const keyObj = {};
    for (const f of fpFields) keyObj[f] = r?.[f] ?? null;
    const key = JSON.stringify(keyObj);
    const bucket = duplicateMap.get(key) || { key: keyObj, count: 0, rows: [] };
    bucket.count += 1;
    if (bucket.rows.length < 8) bucket.rows.push(i);
    duplicateMap.set(key, bucket);
  });

  const duplicateGroups = [...duplicateMap.values()]
    .filter(x => x.count > 1)
    .sort((a, b) => b.count - a.count)
    .slice(0, 30);

  const extremes = {};
  for (const f of amountFields) {
    let min = null, max = null;
    for (let i = 0; i < records.length; i++) {
      const n = toNum(records[i]?.[f]);
      if (n === null) continue;
      if (!min || n < min.value) min = { value: n, row_index: i, account: accountField ? records[i]?.[accountField] : null, period: periodField ? records[i]?.[periodField] : (dateField ? records[i]?.[dateField] : null) };
      if (!max || n > max.value) max = { value: n, row_index: i, account: accountField ? records[i]?.[accountField] : null, period: periodField ? records[i]?.[periodField] : (dateField ? records[i]?.[dateField] : null) };
    }
    if (min || max) extremes[f] = { min, max };
  }

  const periodChanges = [];
  const monthly = computed?.monthly_pl && typeof computed.monthly_pl === 'object' ? computed.monthly_pl : null;
  if (monthly) {
    const periods = Object.keys(monthly).sort();
    for (let i = 1; i < periods.length; i++) {
      const prev = periods[i - 1];
      const curr = periods[i];
      const prevNet = Number(monthly[prev]?.net_profit || 0);
      const currNet = Number(monthly[curr]?.net_profit || 0);
      periodChanges.push({
        from: prev,
        to: curr,
        net_change: +(currNet - prevNet).toFixed(2)
      });
    }
  }

  return {
    primary_key_fields: primaryKeyFields,
    duplicate_summary: {
      total_records: records.length,
      duplicate_group_count: duplicateGroups.length,
      duplicate_row_count: duplicateGroups.reduce((s, g) => s + g.count, 0),
      top_duplicate_groups: duplicateGroups
    },
    numeric_extremes: extremes,
    period_net_changes: periodChanges.sort((a, b) => Math.abs(b.net_change) - Math.abs(a.net_change)).slice(0, 24)
  };
}

//  CONTEXT BUILDER FOR CHAT 
function toIsoWeekKey(date) {
  const d = new Date(Date.UTC(date.getUTCFullYear(), date.getUTCMonth(), date.getUTCDate()));
  const day = d.getUTCDay() || 7;
  d.setUTCDate(d.getUTCDate() + 4 - day);
  const yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
  const weekNo = Math.ceil((((d - yearStart) / 86400000) + 1) / 7);
  return `${d.getUTCFullYear()}-W${String(weekNo).padStart(2, '0')}`;
}

function buildSourceDocumentRef(companyId, ds) {
  return {
    company_id: companyId,
    dataset_id: ds?.id || null,
    filename: ds?.filename || null,
    extension: ds?.ext || null,
    uploaded_at: ds?.uploadedAt || null,
    size_bytes: Number(ds?.sizeBytes || 0)
  };
}

function buildCommonInsights(records, schema, computed, datasetMeta = {}) {
  const fields = schema?.fields || {};
  const byRole = role => Object.entries(fields).find(([, f]) => f.role === role)?.[0];
  const toNum = v => {
    const n = parseFloat(String(v ?? 0).replace(/[,$\s]/g, ''));
    return isNaN(n) ? 0 : n;
  };

  const dateField = byRole('transaction_date') || byRole('effective_date') || byRole('entry_date') || schema?.date_field || null;
  const debitField = byRole('debit_amount');
  const creditField = byRole('credit_amount');
  const netField = byRole('net_amount') || byRole('actual_amount') || byRole('balance') || (schema?.amount_fields || [])[0] || null;
  const labelField = byRole('account_name') || byRole('account_code') || byRole('description') || byRole('memo') || byRole('reference') || null;

  const dateList = [];
  const spendValues = [];
  const labelAgg = {};
  const txRows = [];
  const byMonth = {};
  const byWeek = {};
  const byYear = {};

  for (const r of (records || [])) {
    const debit = debitField ? toNum(r[debitField]) : 0;
    const credit = creditField ? toNum(r[creditField]) : 0;
    const fallbackAmount = netField ? Math.abs(toNum(r[netField])) : 0;
    const spend = debitField || creditField ? Math.max(0, debit - credit) : Math.max(0, fallbackAmount);
    const label = String((labelField ? r[labelField] : null) || 'Unknown');
    const d = dateField ? new Date(r[dateField]) : null;
    const hasDate = d && !isNaN(d.getTime());
    const monthKey = hasDate ? `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, '0')}` : null;
    const weekKey = hasDate ? toIsoWeekKey(d) : null;
    const yearKey = hasDate ? String(d.getUTCFullYear()) : null;

    if (!labelAgg[label]) labelAgg[label] = { label, total_spend: 0, transaction_count: 0, largest_single_transaction: 0, monthly: {}, weekly: {}, yearly: {} };
    const row = labelAgg[label];
    row.total_spend += spend;
    row.transaction_count += 1;
    row.largest_single_transaction = Math.max(row.largest_single_transaction, spend);
    if (monthKey) row.monthly[monthKey] = (row.monthly[monthKey] || 0) + spend;
    if (weekKey) row.weekly[weekKey] = (row.weekly[weekKey] || 0) + spend;
    if (yearKey) row.yearly[yearKey] = (row.yearly[yearKey] || 0) + spend;

    spendValues.push(spend);
    if (spend > 0) {
      txRows.push({
        label,
        spend: +spend.toFixed(2),
        date: hasDate ? d.toISOString().slice(0, 10) : null
      });
    }

    if (hasDate) {
      dateList.push(d.getTime());
      byMonth[monthKey] = (byMonth[monthKey] || 0) + spend;
      byWeek[weekKey] = (byWeek[weekKey] || 0) + spend;
      byYear[yearKey] = (byYear[yearKey] || 0) + spend;
    }
  }

  const sortedSpend = spendValues.filter(v => v > 0).sort((a, b) => a - b);
  const medianSpend = sortedSpend.length ? sortedSpend[Math.floor(sortedSpend.length / 2)] : 0;
  const highThreshold = medianSpend ? medianSpend * 5 : 0;

  const labelRows = Object.values(labelAgg).map(item => {
    const mCount = Object.keys(item.monthly).length;
    const wCount = Object.keys(item.weekly).length;
    const yCount = Object.keys(item.yearly).length;
    let likelyFrequency = 'sporadic';
    if (mCount >= 3 && mCount >= wCount / 2) likelyFrequency = 'monthly';
    else if (wCount >= 6) likelyFrequency = 'weekly';
    else if (yCount >= 2) likelyFrequency = 'yearly';
    return {
      label: item.label,
      total_spend: +item.total_spend.toFixed(2),
      transaction_count: item.transaction_count,
      is_single_transaction: item.transaction_count === 1,
      largest_single_transaction: +item.largest_single_transaction.toFixed(2),
      period_profile: {
        months_observed: mCount,
        weeks_observed: wCount,
        years_observed: yCount,
        likely_frequency: likelyFrequency
      }
    };
  });

  const byTotalDesc = [...labelRows].sort((a, b) => b.total_spend - a.total_spend);
  const byTotalAsc = [...labelRows].filter(r => r.total_spend > 0).sort((a, b) => a.total_spend - b.total_spend);
  const topTransactions = txRows.sort((a, b) => b.spend - a.spend).slice(0, 10);
  const exceptions = highThreshold
    ? txRows.filter(x => x.spend >= highThreshold).sort((a, b) => b.spend - a.spend).slice(0, 10)
    : [];

  const minDate = dateList.length ? new Date(Math.min(...dateList)).toISOString().slice(0, 10) : null;
  const maxDate = dateList.length ? new Date(Math.max(...dateList)).toISOString().slice(0, 10) : null;
  const facts = computeSearchFacts(records || [], schema || {}, computed || {});

  const alerts = [];
  if (!records?.length) alerts.push('No records loaded');
  if (!dateField) alerts.push('No date field mapped; period analysis is limited');
  if (!debitField && !creditField && !netField) alerts.push('No clear amount field mapped');
  if (computed?.document_type === 'general_ledger' && computed?.balanced === false) alerts.push(`GL out of balance (difference: ${computed?.totals?.difference ?? 'unknown'})`);
  if (facts?.duplicate_summary?.duplicate_group_count > 0) alerts.push(`Potential duplicates detected (${facts.duplicate_summary.duplicate_group_count} groups)`);
  if (exceptions.length > 0) alerts.push(`Large outlier transactions detected (${exceptions.length})`);

  return {
    version: 1,
    generated_at: new Date().toISOString(),
    source_document: buildSourceDocumentRef(null, datasetMeta),
    dataset_context: {
      dataset_id: datasetMeta?.id || null,
      filename: datasetMeta?.filename || null,
      document_type: schema?.document_type || datasetMeta?.document_type || 'unknown',
      currency: schema?.currency || datasetMeta?.currency || 'unknown',
      record_count: Number(computed?.record_count ?? datasetMeta?.recordCount ?? records?.length ?? 0)
    },
    kpi_summary_overall: {
      date_range: { from: minDate, to: maxDate },
      periods: {
        months: Object.keys(byMonth).length,
        weeks: Object.keys(byWeek).length,
        years: Object.keys(byYear).length
      },
      totals_snapshot: computed?.totals || {},
      balanced: computed?.balanced
    },
    top_5_highest_spend: byTotalDesc.slice(0, 5),
    top_10_highest_spend: byTotalDesc.slice(0, 10),
    bottom_5_lowest_spend: byTotalAsc.slice(0, 5),
    bottom_10_lowest_spend: byTotalAsc.slice(0, 10),
    top_10_largest_transactions: topTransactions,
    alerts,
    exceptions
  };
}

function trendDelta(obj, key) {
  if (!obj || typeof obj !== 'object') return 0;
  const periods = Object.keys(obj).sort();
  if (periods.length < 2) return 0;
  const first = Number(obj[periods[0]]?.[key] || 0);
  const last = Number(obj[periods[periods.length - 1]]?.[key] || 0);
  return +(last - first).toFixed(2);
}

function buildDriverDiscovery(records, schema, computed, datasetMeta = {}, commons = null) {
  const monthly = computed?.monthly_pl && typeof computed.monthly_pl === 'object' ? computed.monthly_pl : null;
  const accounts = Array.isArray(computed?.accounts) ? computed.accounts : [];
  const cat = computed?.category_totals || {};
  const topSpend = commons?.top_10_highest_spend || [];
  const alerts = [];

  const revenueDrivers = [];
  const costDrivers = [];
  const cashDrivers = [];
  const marginDrivers = [];
  const wcDrivers = [];

  if (monthly) {
    const revDelta = trendDelta(monthly, 'revenue');
    const payrollDelta = trendDelta(monthly, 'payroll');
    const opexDelta = trendDelta(monthly, 'opex');
    const cogsDelta = trendDelta(monthly, 'cogs');
    const netDelta = trendDelta(monthly, 'net_profit');
    const gmDelta = trendDelta(monthly, 'gross_margin_pct');
    const emDelta = trendDelta(monthly, 'ebitda_margin_pct');

    revenueDrivers.push({
      insight: revDelta >= 0 ? 'Revenue trend is increasing over observed periods' : 'Revenue trend is weakening over observed periods',
      evidence: { revenue_delta: revDelta }
    });
    costDrivers.push({
      insight: 'Payroll, COGS, and OPEX trend shifts are primary cost drivers',
      evidence: { payroll_delta: payrollDelta, cogs_delta: cogsDelta, opex_delta: opexDelta }
    });
    marginDrivers.push({
      insight: gmDelta < 0 ? 'Gross margin is deteriorating, likely from cost inflation or pricing pressure' : 'Gross margin is stable/improving',
      evidence: { gross_margin_pct_delta: gmDelta, ebitda_margin_pct_delta: emDelta }
    });
    marginDrivers.push({
      insight: netDelta < 0 ? 'Net profitability is under pressure' : 'Net profitability is improving/stable',
      evidence: { net_profit_delta: netDelta }
    });
    if (revDelta >= 0 && payrollDelta > revDelta) {
      alerts.push('Payroll rose faster than revenue');
      costDrivers.push({ insight: 'Payroll rose faster than revenue', evidence: { payroll_delta: payrollDelta, revenue_delta: revDelta } });
    }
    if (revDelta >= 0 && (cogsDelta + opexDelta) > revDelta) {
      marginDrivers.push({ insight: 'Cost base expanded faster than revenue, pressuring margin', evidence: { revenue_delta: revDelta, combined_cost_delta: +(cogsDelta + opexDelta).toFixed(2) } });
    }
  }

  const contractorLike = accounts.find(a => /contractor|subcontract|external/i.test(String(a.account || '')));
  const payrollLike = accounts.find(a => /payroll|salary|wage/i.test(String(a.account || '')));
  if (contractorLike && payrollLike) {
    costDrivers.push({
      insight: contractorLike.debit > payrollLike.debit
        ? 'Contractor spend appears to be replacing or outweighing employee payroll cost'
        : 'Employee payroll remains larger than contractor spend',
      evidence: {
        contractor_spend: Number(contractorLike.debit || 0),
        payroll_spend: Number(payrollLike.debit || 0)
      }
    });
  }

  const cashAcc = accounts.filter(a => String(a.fs_line || '').toLowerCase() === 'cash');
  if (cashAcc.length) {
    const cashNet = cashAcc.reduce((s, a) => s + Number(a.net || 0), 0);
    cashDrivers.push({
      insight: cashNet < 0 ? 'Cash accounts show net weakening movement' : 'Cash accounts show stable/positive movement',
      evidence: { cash_account_net_movement: +cashNet.toFixed(2) }
    });
  } else if (computed?.totals) {
    const debit = Number(computed.totals.debit || 0);
    const credit = Number(computed.totals.credit || 0);
    cashDrivers.push({
      insight: debit > credit ? 'Outflows are exceeding inflows in the observed posting pattern' : 'Inflow/outflow posting pattern is not currently adverse',
      evidence: { debit_total: debit, credit_total: credit }
    });
  }

  const ar = accounts.filter(a => String(a.fs_line || '').toLowerCase() === 'accounts_receivable');
  const ap = accounts.filter(a => String(a.fs_line || '').toLowerCase() === 'accounts_payable');
  const inv = accounts.filter(a => String(a.fs_line || '').toLowerCase() === 'inventory');
  const arNet = ar.reduce((s, a) => s + Number(a.net || 0), 0);
  const apNet = ap.reduce((s, a) => s + Number(a.net || 0), 0);
  const invNet = inv.reduce((s, a) => s + Number(a.net || 0), 0);
  if (ar.length || ap.length || inv.length) {
    wcDrivers.push({
      insight: 'Working-capital stress is driven by AR/AP/Inventory movements',
      evidence: {
        accounts_receivable_net: +arNet.toFixed(2),
        accounts_payable_net: +apNet.toFixed(2),
        inventory_net: +invNet.toFixed(2)
      }
    });
    if (arNet > 0 && (!monthly || trendDelta(monthly, 'revenue') <= 0.01)) {
      alerts.push('Collections may be slowing even without clear sales growth');
      wcDrivers.push({
        insight: 'Collections pressure likely: receivables increased while sales trend is flat/weak',
        evidence: { accounts_receivable_net: +arNet.toFixed(2), revenue_delta: monthly ? trendDelta(monthly, 'revenue') : null }
      });
    }
  }

  if (topSpend.length) {
    revenueDrivers.push({
      insight: 'Top account concentration is a likely performance driver',
      evidence: { top_3_spend_labels: topSpend.slice(0, 3).map(x => x.label) }
    });
  }

  return {
    version: 1,
    generated_at: new Date().toISOString(),
    source_document: buildSourceDocumentRef(null, datasetMeta),
    dataset_context: {
      dataset_id: datasetMeta?.id || null,
      filename: datasetMeta?.filename || null,
      document_type: schema?.document_type || datasetMeta?.document_type || 'unknown',
      currency: schema?.currency || datasetMeta?.currency || 'unknown',
      record_count: Number(computed?.record_count ?? datasetMeta?.recordCount ?? records?.length ?? 0)
    },
    driver_discovery: {
      revenue: revenueDrivers,
      costs: costDrivers,
      cash_movement: cashDrivers,
      margin_change: marginDrivers,
      working_capital_stress: wcDrivers
    },
    quick_alerts: [...new Set(alerts)]
  };
}

function refreshCommonInsightsForDataset(companyId, datasetId) {
  const reg = loadRegistry(companyId);
  const ds = reg?.datasets?.[datasetId];
  if (!ds) return;
  const schema = loadSchema(companyId, datasetId);
  const computed = loadComputedSafe(companyId, datasetId);
  if (!schema || !computed) return;
  const records = loadDataset(companyId, datasetId);
  const payload = buildCommonInsights(records, schema, computed, ds);
  payload.source_document = buildSourceDocumentRef(companyId, ds);
  fs.writeFileSync(commonInsightsFile(companyId, datasetId), JSON.stringify(payload, null, 2));
}

function refreshDriverDiscoveryForDataset(companyId, datasetId) {
  const reg = loadRegistry(companyId);
  const ds = reg?.datasets?.[datasetId];
  if (!ds) return;
  const schema = loadSchema(companyId, datasetId);
  const computed = loadComputedSafe(companyId, datasetId);
  if (!schema || !computed) return;
  const records = loadDataset(companyId, datasetId);
  const commonsPath = commonInsightsFile(companyId, datasetId);
  let commons = null;
  try {
    if (fs.existsSync(commonsPath)) commons = JSON.parse(fs.readFileSync(commonsPath, 'utf8'));
  } catch {}
  const payload = buildDriverDiscovery(records, schema, computed, ds, commons);
  payload.source_document = buildSourceDocumentRef(companyId, ds);
  fs.writeFileSync(driverDiscoveryFile(companyId, datasetId), JSON.stringify(payload, null, 2));
}

function buildTrendRecord({ metric, from, to, period_from, period_to, good_when = 'higher', tolerance = 0.0001 }) {
  const delta = +(Number(to || 0) - Number(from || 0)).toFixed(2);
  const absDelta = Math.abs(delta);
  let direction = 'stable';
  if (absDelta > tolerance) direction = delta > 0 ? 'up' : 'down';
  let sentiment = 'neutral';
  if (direction !== 'stable') {
    sentiment = good_when === 'lower'
      ? (direction === 'down' ? 'good' : 'bad')
      : (direction === 'up' ? 'good' : 'bad');
  }
  return {
    metric,
    period_from: period_from || null,
    period_to: period_to || null,
    from: Number(from || 0),
    to: Number(to || 0),
    delta,
    direction,
    sentiment
  };
}

function buildTrendDriverPrediction({ topic, trend, drivers, implication, risk_level = 'medium', confidence = 'medium' }) {
  return {
    topic,
    trend,
    drivers,
    implication,
    risk_level,
    confidence,
    trend_driver_implication: `${trend} -> ${drivers.join('; ') || 'No clear driver'} -> ${implication}`
  };
}

function buildTrendsAndPredictions(records, schema, computed, datasetMeta = {}, drivers = null) {
  const monthly = computed?.monthly_pl && typeof computed.monthly_pl === 'object' ? computed.monthly_pl : null;
  const periods = monthly ? Object.keys(monthly).sort() : [];
  const firstP = periods[0] || null;
  const lastP = periods[periods.length - 1] || null;
  const first = firstP ? monthly[firstP] : null;
  const last = lastP ? monthly[lastP] : null;

  const revTrend = first && last ? buildTrendRecord({ metric: 'revenue', from: first.revenue, to: last.revenue, period_from: firstP, period_to: lastP, good_when: 'higher' }) : null;
  const gmTrend = first && last ? buildTrendRecord({ metric: 'gross_margin_pct', from: first.gross_margin_pct, to: last.gross_margin_pct, period_from: firstP, period_to: lastP, good_when: 'higher' }) : null;
  const emTrend = first && last ? buildTrendRecord({ metric: 'ebitda_margin_pct', from: first.ebitda_margin_pct, to: last.ebitda_margin_pct, period_from: firstP, period_to: lastP, good_when: 'higher' }) : null;
  const netTrend = first && last ? buildTrendRecord({ metric: 'net_profit', from: first.net_profit, to: last.net_profit, period_from: firstP, period_to: lastP, good_when: 'higher' }) : null;
  const payrollTrend = first && last ? buildTrendRecord({ metric: 'payroll', from: first.payroll, to: last.payroll, period_from: firstP, period_to: lastP, good_when: 'lower' }) : null;
  const opexTrend = first && last ? buildTrendRecord({ metric: 'opex', from: first.opex, to: last.opex, period_from: firstP, period_to: lastP, good_when: 'lower' }) : null;

  const driver = drivers?.driver_discovery || {};
  const dRevenue = (driver.revenue || []).map(x => x.insight).slice(0, 3);
  const dCosts = (driver.costs || []).map(x => x.insight).slice(0, 4);
  const dCash = (driver.cash_movement || []).map(x => x.insight).slice(0, 4);
  const dMargin = (driver.margin_change || []).map(x => x.insight).slice(0, 4);
  const dWc = (driver.working_capital_stress || []).map(x => x.insight).slice(0, 4);

  const allTrends = [revTrend, gmTrend, emTrend, netTrend, payrollTrend, opexTrend].filter(Boolean);
  const trendSignals = {
    cash_shortfall: false,
    margin_erosion: false,
    overspend: false,
    runway_deterioration: false,
    operating_loss: false,
    covenant_pressure: false,
    weak_collections: false,
    likely_need_for_restructuring: false
  };

  if (gmTrend?.sentiment === 'bad' || emTrend?.sentiment === 'bad') trendSignals.margin_erosion = true;
  if ((opexTrend?.sentiment === 'bad' || payrollTrend?.sentiment === 'bad') && revTrend?.delta <= 0) trendSignals.overspend = true;
  if (netTrend && netTrend.to < 0 && netTrend.sentiment === 'bad') trendSignals.operating_loss = true;
  if (dCash.some(x => /weakening|outflows|adverse|cash/i.test(x)) || trendSignals.operating_loss) trendSignals.cash_shortfall = true;
  if (trendSignals.cash_shortfall && trendSignals.operating_loss) trendSignals.runway_deterioration = true;
  if (trendSignals.margin_erosion && trendSignals.operating_loss) trendSignals.covenant_pressure = true;
  if (dWc.some(x => /collections|receivables|working-capital|working capital/i.test(x))) trendSignals.weak_collections = true;
  if ([trendSignals.cash_shortfall, trendSignals.margin_erosion, trendSignals.operating_loss, trendSignals.covenant_pressure].filter(Boolean).length >= 3) {
    trendSignals.likely_need_for_restructuring = true;
  }

  const predictions = [];
  predictions.push(buildTrendDriverPrediction({
    topic: 'cash_shortfall',
    trend: trendSignals.cash_shortfall ? 'Cash trend risk is elevated' : 'Cash trend risk is currently contained',
    drivers: dCash.length ? dCash : ['No strong cash deterioration signal in available data'],
    implication: trendSignals.cash_shortfall ? 'Near-term liquidity tightness may emerge if current pattern continues.' : 'No immediate shortfall signal from current trend set.',
    risk_level: trendSignals.cash_shortfall ? 'high' : 'low',
    confidence: allTrends.length >= 3 ? 'medium' : 'low'
  }));
  predictions.push(buildTrendDriverPrediction({
    topic: 'margin_erosion',
    trend: trendSignals.margin_erosion ? 'Margins are trending down' : 'Margins are stable/improving',
    drivers: dMargin.length ? dMargin : ['No material margin driver signal'],
    implication: trendSignals.margin_erosion ? 'Ongoing margin compression raises operating loss risk.' : 'Current margin trend supports earnings stability.',
    risk_level: trendSignals.margin_erosion ? 'high' : 'low',
    confidence: gmTrend || emTrend ? 'medium' : 'low'
  }));
  predictions.push(buildTrendDriverPrediction({
    topic: 'overspend',
    trend: trendSignals.overspend ? 'Spend is growing faster than business momentum' : 'Spend growth appears manageable',
    drivers: dCosts.length ? dCosts : ['No strong overspend driver identified'],
    implication: trendSignals.overspend ? 'Budget pressure and profit dilution risk if not corrected.' : 'No immediate overspend stress signal.',
    risk_level: trendSignals.overspend ? 'medium' : 'low',
    confidence: opexTrend || payrollTrend ? 'medium' : 'low'
  }));
  predictions.push(buildTrendDriverPrediction({
    topic: 'runway_deterioration',
    trend: trendSignals.runway_deterioration ? 'Runway is likely deteriorating' : 'Runway deterioration is not strongly signaled',
    drivers: [...dCash, ...dCosts].slice(0, 4),
    implication: trendSignals.runway_deterioration ? 'Cash endurance could shorten if burn remains elevated.' : 'No strong runway contraction pattern visible.',
    risk_level: trendSignals.runway_deterioration ? 'high' : 'low',
    confidence: trendSignals.cash_shortfall ? 'medium' : 'low'
  }));
  predictions.push(buildTrendDriverPrediction({
    topic: 'operating_loss',
    trend: trendSignals.operating_loss ? 'Operating result trend points toward losses' : 'Operating trend does not currently indicate deepening losses',
    drivers: [...dMargin, ...dCosts].slice(0, 4),
    implication: trendSignals.operating_loss ? 'Sustained losses can weaken flexibility and investment capacity.' : 'Operating trajectory is currently more resilient.',
    risk_level: trendSignals.operating_loss ? 'high' : 'low',
    confidence: netTrend ? 'medium' : 'low'
  }));
  predictions.push(buildTrendDriverPrediction({
    topic: 'covenant_pressure',
    trend: trendSignals.covenant_pressure ? 'Covenant headroom pressure is rising' : 'No strong covenant pressure signal in current data',
    drivers: [...dMargin, ...dCash].slice(0, 4),
    implication: trendSignals.covenant_pressure ? 'Leverage/coverage headroom may tighten if profitability keeps weakening.' : 'Covenant stress is not indicated by current trend signals alone.',
    risk_level: trendSignals.covenant_pressure ? 'medium' : 'low',
    confidence: trendSignals.operating_loss ? 'medium' : 'low'
  }));
  predictions.push(buildTrendDriverPrediction({
    topic: 'weak_collections',
    trend: trendSignals.weak_collections ? 'Collections trend appears weak' : 'No clear collection deterioration pattern',
    drivers: dWc.length ? dWc : ['No material receivables signal in available data'],
    implication: trendSignals.weak_collections ? 'Cash conversion can lag even if topline is stable.' : 'Collections risk is not strongly visible currently.',
    risk_level: trendSignals.weak_collections ? 'medium' : 'low',
    confidence: dWc.length ? 'medium' : 'low'
  }));
  predictions.push(buildTrendDriverPrediction({
    topic: 'likely_need_for_restructuring',
    trend: trendSignals.likely_need_for_restructuring ? 'Combined stress signals point to restructuring risk' : 'Current combined signals do not suggest imminent restructuring',
    drivers: [...dCosts, ...dMargin, ...dCash].slice(0, 5),
    implication: trendSignals.likely_need_for_restructuring ? 'A corrective operating reset may be needed if trends persist.' : 'No immediate restructuring signal from current dataset.',
    risk_level: trendSignals.likely_need_for_restructuring ? 'high' : 'low',
    confidence: [gmTrend, emTrend, netTrend].filter(Boolean).length >= 2 ? 'medium' : 'low'
  }));

  return {
    version: 1,
    generated_at: new Date().toISOString(),
    source_document: buildSourceDocumentRef(null, datasetMeta),
    dataset_context: {
      dataset_id: datasetMeta?.id || null,
      filename: datasetMeta?.filename || null,
      document_type: schema?.document_type || datasetMeta?.document_type || 'unknown',
      currency: schema?.currency || datasetMeta?.currency || 'unknown',
      record_count: Number(computed?.record_count ?? datasetMeta?.recordCount ?? records?.length ?? 0)
    },
    trend_signals: allTrends,
    trend_summary: {
      good_trends: allTrends.filter(t => t.sentiment === 'good').map(t => t.metric),
      bad_trends: allTrends.filter(t => t.sentiment === 'bad').map(t => t.metric),
      stable_trends: allTrends.filter(t => t.sentiment === 'neutral').map(t => t.metric)
    },
    predictions
  };
}

function refreshTrendsForDataset(companyId, datasetId) {
  const reg = loadRegistry(companyId);
  const ds = reg?.datasets?.[datasetId];
  if (!ds) return;
  const schema = loadSchema(companyId, datasetId);
  const computed = loadComputedSafe(companyId, datasetId);
  if (!schema || !computed) return;
  const records = loadDataset(companyId, datasetId);

  let drivers = null;
  try {
    const p = driverDiscoveryFile(companyId, datasetId);
    if (fs.existsSync(p)) drivers = JSON.parse(fs.readFileSync(p, 'utf8'));
  } catch {}
  if (!drivers) {
    refreshDriverDiscoveryForDataset(companyId, datasetId);
    try {
      const p = driverDiscoveryFile(companyId, datasetId);
      if (fs.existsSync(p)) drivers = JSON.parse(fs.readFileSync(p, 'utf8'));
    } catch {}
  }
  const payload = buildTrendsAndPredictions(records, schema, computed, ds, drivers);
  payload.source_document = buildSourceDocumentRef(companyId, ds);
  fs.writeFileSync(trendsFile(companyId, datasetId), JSON.stringify(payload, null, 2));
}

function migrateCommonInsightsIfNeeded() {
  for (const companyId of Object.keys(state.companies || {})) {
    const reg = loadRegistry(companyId);
    for (const datasetId of Object.keys(reg.datasets || {})) {
      const f = commonInsightsFile(companyId, datasetId);
      if (!fs.existsSync(f)) {
        try { refreshCommonInsightsForDataset(companyId, datasetId); } catch {}
      }
    }
  }
}

function ensureDatasetDocumentReferences(companyId, datasetId) {
  const reg = loadRegistry(companyId);
  const ds = reg?.datasets?.[datasetId];
  if (!ds) return;
  const ref = buildSourceDocumentRef(companyId, ds);

  const schemaPath = path.join(companyDir(companyId), `${datasetId}.schema.json`);
  try {
    if (fs.existsSync(schemaPath)) {
      const schema = JSON.parse(fs.readFileSync(schemaPath, 'utf8'));
      if (!schema.source_document) {
        schema.source_document = ref;
        fs.writeFileSync(schemaPath, JSON.stringify(schema, null, 2));
      }
    }
  } catch {}

  const computedPath = path.join(companyDir(companyId), `${datasetId}.computed.json`);
  try {
    if (fs.existsSync(computedPath)) {
      const computed = JSON.parse(fs.readFileSync(computedPath, 'utf8'));
      if (!computed.source_document) {
        computed.source_document = ref;
        fs.writeFileSync(computedPath, JSON.stringify(computed, null, 2));
      }
    }
  } catch {}
}

function ensureJsonDocumentReference(filePath, ref) {
  try {
    if (!fs.existsSync(filePath)) return false;
    const obj = JSON.parse(fs.readFileSync(filePath, 'utf8'));
    if (obj && typeof obj === 'object' && !obj.source_document) {
      obj.source_document = ref;
      fs.writeFileSync(filePath, JSON.stringify(obj, null, 2));
      return true;
    }
  } catch {}
  return false;
}

function migrateDriverDiscoveryIfNeeded() {
  for (const companyId of Object.keys(state.companies || {})) {
    const reg = loadRegistry(companyId);
    for (const datasetId of Object.keys(reg.datasets || {})) {
      try {
        ensureDatasetDocumentReferences(companyId, datasetId);
        const ds = reg.datasets[datasetId];
        const ref = buildSourceDocumentRef(companyId, ds);
        const commonsPath = commonInsightsFile(companyId, datasetId);
        const driversPath = driverDiscoveryFile(companyId, datasetId);
        if (!fs.existsSync(commonsPath)) refreshCommonInsightsForDataset(companyId, datasetId);
        else ensureJsonDocumentReference(commonsPath, ref);
        if (!fs.existsSync(driversPath)) refreshDriverDiscoveryForDataset(companyId, datasetId);
        else ensureJsonDocumentReference(driversPath, ref);
      } catch {}
    }
  }
}

function migrateTrendsLayerIfNeeded() {
  for (const companyId of Object.keys(state.companies || {})) {
    const reg = loadRegistry(companyId);
    for (const datasetId of Object.keys(reg.datasets || {})) {
      try {
        const ds = reg.datasets[datasetId];
        const ref = buildSourceDocumentRef(companyId, ds);
        const tPath = trendsFile(companyId, datasetId);
        if (!fs.existsSync(tPath)) refreshTrendsForDataset(companyId, datasetId);
        else ensureJsonDocumentReference(tPath, ref);
      } catch {}
    }
  }
}

function readJsonSafe(filePath) {
  try {
    if (fs.existsSync(filePath)) return JSON.parse(fs.readFileSync(filePath, 'utf8'));
  } catch {}
  return null;
}

function buildJsonArtifactText(title, payload) {
  return `=== ${title} ===\nJSON:\n${JSON.stringify(payload || {}, null, 2)}\n`;
}

function buildVectorJsonArtifacts(companyId, datasetId, co, ds) {
  const ref = buildSourceDocumentRef(companyId, ds);
  const schema = loadSchema(companyId, datasetId);
  const computed = loadComputedSafe(companyId, datasetId);
  const commons = readJsonSafe(commonInsightsFile(companyId, datasetId));
  const drivers = readJsonSafe(driverDiscoveryFile(companyId, datasetId));
  const trends = readJsonSafe(trendsFile(companyId, datasetId));
  const dataIntake = readJsonSafe(dataIntakeLayerFile(companyId));
  const companyUnderstanding = normalizeCompanyUnderstanding(co?.companyUnderstanding, co || {});

  return [
    { suffix: 'schema.json.txt', title: 'SCHEMA_JSON', payload: schema },
    { suffix: 'computed.json.txt', title: 'COMPUTED_JSON', payload: computed },
    { suffix: 'commons.json.txt', title: 'COMMONS_JSON', payload: commons },
    { suffix: 'drivers.json.txt', title: 'DRIVERS_JSON', payload: drivers },
    { suffix: 'trends.json.txt', title: 'TRENDS_JSON', payload: trends },
    { suffix: 'data_intake_layer.json.txt', title: 'DATA_INTAKE_LAYER_JSON', payload: dataIntake },
    {
      suffix: 'company_understanding.json.txt',
      title: 'COMPANY_UNDERSTANDING_JSON',
      payload: { source_document: ref, company_understanding: companyUnderstanding }
    }
  ].map(x => ({
    filename: `${datasetId}.${x.suffix}`,
    text: buildJsonArtifactText(x.title, x.payload)
  }));
}

function buildChatContext(companyId, datasetIds, needsDetail) {
  const parts = [];
  for (const dsId of datasetIds) {
    const schema   = loadSchema(companyId, dsId);
    const computed = loadComputedSafe(companyId, dsId);
    if (!schema || !computed) continue;

    let block = `=== ${schema.description || dsId} (${schema.document_type}) ===\n`;
    block += `Records: ${computed.record_count} | Currency: ${schema.currency || 'unknown'}\n`;

    if (computed.totals) {
      block += `\nTOTALS:\n`;
      for (const [k,v] of Object.entries(computed.totals))
        block += `  ${k}: ${typeof v === 'number' ? v.toLocaleString('en-US',{minimumFractionDigits:2}) : v}\n`;
    }
    if (computed.balanced !== undefined)
      block += `Balance: ${computed.balanced ? 'BALANCED ' : `OUT OF BALANCE  difference: ${computed.totals?.difference}`}\n`;

    if (computed.monthly_pl && Object.keys(computed.monthly_pl).length > 0) {
      block += `\nMONTHLY P&L:\n`;
      block += `Period       | Revenue        | Gross Profit   | GM%   | EBITDA         | EM%   | Net Profit\n`;
      block += `-------------|----------------|----------------|-------|----------------|-------|------------\n`;
      for (const [p, pl] of Object.entries(computed.monthly_pl).sort()) {
        const f = n => String((n||0).toLocaleString('en-US',{maximumFractionDigits:0})).padStart(14);
        block += `${p.padEnd(12)} | ${f(pl.revenue)} | ${f(pl.gross_profit)} | ${String(pl.gross_margin_pct||0).padStart(5)}% | ${f(pl.ebitda)} | ${String(pl.ebitda_margin_pct||0).padStart(5)}% | ${f(pl.net_profit)}\n`;
      }
    }

    if (computed.category_totals && Object.keys(computed.category_totals).length > 0) {
      block += `\nCATEGORY TOTALS:\n`;
      for (const [cat, ct] of Object.entries(computed.category_totals)) {
        block += `  ${cat.padEnd(15)}: Debit ${(ct.debit||0).toLocaleString('en-US',{minimumFractionDigits:2})} | Credit ${(ct.credit||0).toLocaleString('en-US',{minimumFractionDigits:2})} | Net ${(ct.net||0).toLocaleString('en-US',{minimumFractionDigits:2})} (${ct.count} accounts)\n`;
      }
    }

    if (computed.transaction_types?.length > 0) {
      block += `\nTRANSACTION TYPES (busiest first):\n`;
      computed.transaction_types.forEach(tt =>
        block += `  ${String(tt.type).padEnd(6)}: ${tt.count} entries | Debit ${(tt.debit||0).toLocaleString('en-US',{minimumFractionDigits:2})} | Credit ${(tt.credit||0).toLocaleString('en-US',{minimumFractionDigits:2})}\n`
      );
    }

    if (computed.accounts?.length > 0) {
      block += `\nTOP 20 ACCOUNTS BY VOLUME:\n`;
      block += `Account                               | Category     | Debit          | Credit         | Net            | Txns\n`;
      block += `--------------------------------------|--------------|----------------|----------------|----------------|------\n`;
      computed.accounts.slice(0, needsDetail ? 50 : 20).forEach(a => {
        const f = n => (n||0).toLocaleString('en-US',{minimumFractionDigits:2}).padStart(14);
        const lbl = `${a.account} ${a.description||''}`.slice(0,37).padEnd(37);
        block += `${lbl} | ${String(a.category||'').padEnd(12)} | ${f(a.debit)} | ${f(a.credit)} | ${f(a.net)} | ${a.count}\n`;
      });
    }

    if (computed.by_period?.length > 0) {
      block += `\nBY PERIOD:\n`;
      computed.by_period.forEach(p => block += `  ${p.period}: ${JSON.stringify(p)}\n`);
    }

    if (computed.budget_vs_actual?.length > 0) {
      block += `\nBUDGET VS ACTUAL (first 20):\n`;
      computed.budget_vs_actual.slice(0,20).forEach(r =>
        block += `  ${r.label} | Actual: ${r.actual} | Budget: ${r.budget} | Variance: ${r.variance} (${r.variance_pct}%)\n`
      );
    }

    parts.push(block);
  }
  return parts.join('\n\n---\n\n');
}

function loadComputedSafe(companyId, datasetId) {
  const f = path.join(companyDir(companyId), `${datasetId}.computed.json`);
  try { if (fs.existsSync(f)) return JSON.parse(fs.readFileSync(f, 'utf8')); } catch {}
  return null;
}

function chatLogFile(companyId) {
  return path.join(companyDir(companyId), 'chat.log.txt');
}

function appendChatLog(companyId, { role, text, mode = '', engine = '', model = '' }) {
  const clean = String(text || '').trim();
  if (!clean) return;
  const ts = new Date().toISOString();
  const line1 = `[${ts}] role=${role} mode=${mode || '-'} engine=${engine || '-'} model=${model || '-'}\n`;
  const line2 = `${clean}\n\n`;
  fs.appendFileSync(chatLogFile(companyId), line1 + line2, 'utf8');
}

function isGpt5Model(model) {
  return /^gpt-5(?:$|[-:])/i.test(String(model || '').trim());
}

function extractResponsesText(resp) {
  if (!resp) return '';
  if (typeof resp.output_text === 'string' && resp.output_text.trim()) return resp.output_text.trim();
  if (Array.isArray(resp.output_text)) {
    const joined = resp.output_text.map(x => String(x || '').trim()).filter(Boolean).join('\n').trim();
    if (joined) return joined;
  }

  const out = [];
  const push = (v) => {
    const s = String(v || '').trim();
    if (s) out.push(s);
  };
  const walk = (node) => {
    if (!node) return;
    if (typeof node === 'string') { push(node); return; }
    if (Array.isArray(node)) { node.forEach(walk); return; }
    if (typeof node !== 'object') return;

    if (typeof node.output_text === 'string') push(node.output_text);
    if (typeof node.text === 'string') push(node.text);
    if (node.text && typeof node.text === 'object' && typeof node.text.value === 'string') push(node.text.value);
    if (typeof node.value === 'string' && (node.type === 'output_text' || node.type === 'text')) push(node.value);
    if (typeof node.refusal === 'string') push(node.refusal);
    if (node.refusal && typeof node.refusal === 'object' && typeof node.refusal.value === 'string') push(node.refusal.value);

    if (node.content) walk(node.content);
    if (node.text && typeof node.text === 'object') walk(node.text);
    if (node.refusal && typeof node.refusal === 'object') walk(node.refusal);
  };

  walk(resp.output || []);
  const unique = [...new Set(out)];
  return unique.join('\n').trim();
}

const AGENT_GUARDRAILS_CONFIG = {
  guardrails: [
    { name: 'Jailbreak', config: { model: 'gpt-4.1-mini', confidence_threshold: 0.7 } },
    { name: 'Moderation', config: { categories: ['sexual/minors', 'hate/threatening', 'harassment/threatening', 'self-harm/instructions', 'violence/graphic', 'illicit/violent'] } },
    { name: 'Contains PII', config: { block: false, detect_encoded_pii: true, entities: ['CREDIT_CARD', 'US_BANK_NUMBER', 'US_PASSPORT', 'US_SSN'] } },
    { name: 'NSFW Text', config: { model: 'gpt-4.1-mini', confidence_threshold: 0.7 } },
    { name: 'URL Filter', config: { url_allow_list: [], allowed_schemes: ['https'], block_userinfo: true, allow_subdomains: false } },
    { name: 'Prompt Injection Detection', config: { model: 'gpt-4.1-mini', confidence_threshold: 0.7 } }
  ]
};

function toBool(v) {
  if (typeof v === 'boolean') return v;
  const s = String(v || '').trim().toLowerCase();
  return ['1', 'true', 'yes', 'on'].includes(s);
}

function guardrailsHasTripwire(results = []) {
  return (results || []).some((r) => r?.tripwireTriggered === true);
}

function getGuardrailSafeText(results = [], fallbackText = '') {
  for (const r of results || []) {
    if (r?.info && Object.prototype.hasOwnProperty.call(r.info, 'checked_text')) {
      return r.info.checked_text ?? fallbackText;
    }
  }
  const pii = (results || []).find((r) => r?.info && Object.prototype.hasOwnProperty.call(r.info, 'anonymized_text'));
  return pii?.info?.anonymized_text ?? fallbackText;
}

async function scrubConversationHistory(history = [], piiOnly = {}) {
  if (typeof runGuardrails !== 'function') return;
  for (const msg of history || []) {
    const content = Array.isArray(msg?.content) ? msg.content : [];
    for (const part of content) {
      if (part && typeof part === 'object' && part.type === 'input_text' && typeof part.text === 'string') {
        const res = await runGuardrails(part.text, piiOnly, { guardrailLlm: openai }, true);
        part.text = getGuardrailSafeText(res, part.text);
      }
    }
  }
}

async function scrubWorkflowInput(workflow, inputKey, piiOnly = {}) {
  if (typeof runGuardrails !== 'function') return;
  if (!workflow || typeof workflow !== 'object') return;
  const value = workflow?.[inputKey];
  if (typeof value !== 'string') return;
  const res = await runGuardrails(value, piiOnly, { guardrailLlm: openai }, true);
  workflow[inputKey] = getGuardrailSafeText(res, value);
}

function buildGuardrailFailOutput(results = []) {
  const get = (name) => (results || []).find((r) => ((r?.info?.guardrail_name ?? r?.info?.guardrailName) === name));
  const pii = get('Contains PII');
  const mod = get('Moderation');
  const jb = get('Jailbreak');
  const hal = get('Hallucination Detection');
  const nsfw = get('NSFW Text');
  const url = get('URL Filter');
  const custom = get('Custom Prompt Check');
  const pid = get('Prompt Injection Detection');
  const piiCounts = Object.entries(pii?.info?.detected_entities ?? {})
    .filter(([, v]) => Array.isArray(v))
    .map(([k, v]) => `${k}:${v.length}`);
  return {
    pii: { failed: piiCounts.length > 0 || pii?.tripwireTriggered === true, detected_counts: piiCounts },
    moderation: { failed: mod?.tripwireTriggered === true || ((mod?.info?.flagged_categories ?? []).length > 0), flagged_categories: mod?.info?.flagged_categories },
    jailbreak: { failed: jb?.tripwireTriggered === true },
    hallucination: {
      failed: hal?.tripwireTriggered === true,
      reasoning: hal?.info?.reasoning,
      hallucination_type: hal?.info?.hallucination_type,
      hallucinated_statements: hal?.info?.hallucinated_statements,
      verified_statements: hal?.info?.verified_statements
    },
    nsfw: { failed: nsfw?.tripwireTriggered === true },
    url_filter: { failed: url?.tripwireTriggered === true },
    custom_prompt_check: { failed: custom?.tripwireTriggered === true },
    prompt_injection: { failed: pid?.tripwireTriggered === true }
  };
}

function formatGuardrailFailMessage(failOutput = {}) {
  const reasons = [];
  if (failOutput?.pii?.failed) reasons.push('PII detected');
  if (failOutput?.moderation?.failed) reasons.push('moderation policy triggered');
  if (failOutput?.jailbreak?.failed) reasons.push('jailbreak pattern detected');
  if (failOutput?.prompt_injection?.failed) reasons.push('prompt injection detected');
  if (failOutput?.nsfw?.failed) reasons.push('NSFW text detected');
  if (failOutput?.url_filter?.failed) reasons.push('blocked URL pattern detected');
  const summary = reasons.length ? reasons.join(', ') : 'safety guardrail triggered';
  return `ALERT: I could not process this request in Pure Agent flow because ${summary}.`;
}

async function runAndApplyGuardrails(inputText = '', config = {}, history = [], workflow = {}) {
  if (typeof runGuardrails !== 'function') {
    return {
      results: [],
      hasTripwire: false,
      safeText: inputText,
      failOutput: buildGuardrailFailOutput([]),
      passOutput: { safe_text: inputText }
    };
  }
  const guardrails = Array.isArray(config?.guardrails) ? config.guardrails : [];
  const context = { guardrailLlm: openai };
  const results = await runGuardrails(inputText, config, context, true);
  const piiRule = guardrails.find((g) => g?.name === 'Contains PII' && g?.config && g.config.block === false);
  if (piiRule) {
    const piiOnly = { guardrails: [piiRule] };
    await scrubConversationHistory(history, piiOnly);
    await scrubWorkflowInput(workflow, 'input_as_text', piiOnly);
    await scrubWorkflowInput(workflow, 'input_text', piiOnly);
  }
  const hasTripwire = guardrailsHasTripwire(results);
  const safeText = getGuardrailSafeText(results, inputText) ?? inputText;
  return {
    results,
    hasTripwire,
    safeText,
    failOutput: buildGuardrailFailOutput(results || []),
    passOutput: { safe_text: safeText }
  };
}

async function cleanupVectorStoreFiles(vectorStoreId, oaiFileIds = []) {
  if (!vectorStoreId) return;
  const ids = new Set((oaiFileIds || []).filter(Boolean));
  try {
    let after = undefined;
    for (let i = 0; i < 50; i++) {
      const page = await openai.vectorStores.files.list(vectorStoreId, { limit: 100, ...(after ? { after } : {}) });
      const items = page?.data || [];
      for (const f of items) {
        if (f?.id) ids.add(f.id);
      }
      if (!page?.has_more) break;
      after = page?.last_id;
      if (!after) break;
    }
  } catch {}

  for (const fileId of ids) {
    await openai.vectorStores.files.del(vectorStoreId, fileId).catch(() => {});
    await openai.files.del(fileId).catch(() => {});
  }
}

async function ensureDatasetVectorArtifacts(companyId, datasetId, co, reg) {
  const ds = reg?.datasets?.[datasetId];
  if (!ds || !co?.vectorStoreId) return;
  const hasFullArtifacts = Array.isArray(ds.oaiFileIds) && ds.oaiFileIds.length >= 10;
  if (hasFullArtifacts) return;

  const schema = loadSchema(companyId, datasetId);
  const records = loadDataset(companyId, datasetId);
  const computed = loadComputedSafe(companyId, datasetId);
  if (!schema || !computed) return;

  ensureDatasetDocumentReferences(companyId, datasetId);
  refreshDataIntakeLayerForCompany(companyId);
  refreshCommonInsightsForDataset(companyId, datasetId);
  refreshDriverDiscoveryForDataset(companyId, datasetId);
  refreshTrendsForDataset(companyId, datasetId);

  const filename = ds.filename || `${datasetId}.json`;
  const layer1Text = buildLayer1Text(null, schema, computed, records, filename);
  const layer2Text = buildLayer2RecordsText(schema, computed, records, filename, datasetId);
  const layer3Text = buildDatasetJsonText(schema, computed, records, filename, datasetId);
  const txt1 = path.join(companyDir(companyId), `${datasetId}.layer1.txt`);
  const txt2 = path.join(companyDir(companyId), `${datasetId}.layer2.records.txt`);
  const txt3 = path.join(companyDir(companyId), `${datasetId}.dataset.json.txt`);
  fs.writeFileSync(txt1, layer1Text, 'utf-8');
  fs.writeFileSync(txt2, layer2Text, 'utf-8');
  fs.writeFileSync(txt3, layer3Text, 'utf-8');

  const jsonArtifacts = buildVectorJsonArtifacts(companyId, datasetId, co, ds);
  const jsonArtifactPaths = jsonArtifacts.map((a, i) => {
    const p = path.join(companyDir(companyId), `${datasetId}.artifact_json_${i + 1}.txt`);
    fs.writeFileSync(p, a.text, 'utf-8');
    return { path: p, filename: a.filename };
  });

  const artifactFiles = [
    { path: txt1, filename: `${datasetId}.summary.txt` },
    { path: txt2, filename: `${datasetId}.records.txt` },
    { path: txt3, filename: `${datasetId}.dataset.json.txt` },
    ...jsonArtifactPaths
  ];

  const { toFile } = require('openai');
  const uploadedFileIds = [];
  for (const a of artifactFiles) {
    const created = await openai.files.create({
      file: await toFile(fs.createReadStream(a.path), a.filename),
      purpose: 'assistants'
    });
    uploadedFileIds.push(created.id);
    await openai.vectorStores.files.create(co.vectorStoreId, { file_id: created.id });
  }

  ds.oaiFileId = uploadedFileIds[0] || null;
  ds.oaiFileIds = uploadedFileIds;
  saveRegistry(companyId, reg);
  jsonArtifactPaths.forEach(a => { try { fs.unlinkSync(a.path); } catch {} });
}

//  ROUTES 
app.get('/', (req, res) => res.sendFile(path.join(__dirname, 'public', 'index.html')));

app.get('/api/models', async (req, res) => {
  try {
    const resp = await openai.models.list();
    const ids = (resp?.data || [])
      .map(m => m?.id)
      .filter(Boolean)
      .filter(id => /^(gpt|o\d|o\d-mini|gpt-\d|gpt-4|gpt-5)/i.test(id))
      .sort((a, b) => a.localeCompare(b));
    res.json({ models: ids });
  } catch (e) {
    res.json({ models: ['gpt-4o', 'gpt-4o-mini', 'gpt-4-turbo'] });
  }
});

// Companies
app.get('/api/companies', (req, res) => {
  migrateCompanyUnderstandingIfNeeded();
  migrateDataIntakeLayersIfNeeded();
  migrateTrendsLayerIfNeeded();
  const list = Object.values(state.companies).map(co => {
    const reg = loadRegistry(co.id);
    return { ...co, datasetCount: Object.keys(reg.datasets).length };
  });
  res.json({ companies: list });
});

app.post('/api/companies', async (req, res) => {
  try {
    const { name, description = '', business = '', lifecycle = 'established', logoDataUrl = '' } = req.body;
    if (!name?.trim()) return res.status(400).json({ error: 'Name required' });

    const cleanDescription = String(description || '').trim().slice(0, 500);
    const cleanBusiness = String(business || '').trim().slice(0, 300);
    const cleanLifecycle = lifecycle === 'new' ? 'new' : 'established';
    let companyUnderstanding = defaultCompanyUnderstanding({
      name: name.trim(),
      description: cleanDescription,
      business: cleanBusiness,
      lifecycle: cleanLifecycle
    });
    try {
      companyUnderstanding = await inferCompanyUnderstanding({
        name: name.trim(),
        description: cleanDescription,
        business: cleanBusiness,
        lifecycle: cleanLifecycle
      });
    } catch {}
    const cleanLogo = (typeof logoDataUrl === 'string' && logoDataUrl.startsWith('data:image/') && logoDataUrl.length <= 2_500_000)
      ? logoDataUrl
      : '';

    const id = 'co_' + Date.now();
    state.companies[id] = {
      id,
      name: name.trim(),
      description: cleanDescription,
      business: cleanBusiness,
      lifecycle: cleanLifecycle,
      companyUnderstanding,
      logoDataUrl: cleanLogo,
      createdAt: new Date().toISOString(),
      vectorStoreId: null,
      assistantId: null
    };
    saveState();
    fs.writeFileSync(companyUnderstandingFile(id), JSON.stringify(companyUnderstanding, null, 2));
    refreshDataIntakeLayerForCompany(id);
    await ensureCompany(id);
    res.json({ success: true, company: state.companies[id] });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

app.delete('/api/companies/:id', async (req, res) => {
  const co = state.companies[req.params.id];
  if (!co) return res.status(404).json({ error: 'Not found' });
  const reg = loadRegistry(req.params.id);
  const registryFileIds = Object.values(reg.datasets || {}).flatMap(ds => {
    const arr = Array.isArray(ds?.oaiFileIds) ? ds.oaiFileIds : [];
    return [...arr, ds?.oaiFileId].filter(Boolean);
  });
  if (co.vectorStoreId) {
    await cleanupVectorStoreFiles(co.vectorStoreId, registryFileIds);
    await openai.vectorStores.del(co.vectorStoreId).catch(() => {});
  }
  if (co.assistantId)   await openai.beta.assistants.del(co.assistantId).catch(() => {});
  delete state.companies[req.params.id];
  saveState();
  res.json({ success: true });
});

// Datasets
app.get('/api/companies/:companyId/datasets', (req, res) => {
  if (!state.companies[req.params.companyId]) return res.status(404).json({ error: 'Company not found' });
  const reg = loadRegistry(req.params.companyId);
  res.json({ datasets: Object.values(reg.datasets) });
});

app.get('/api/companies/:companyId/datasets/:datasetId/schema', (req, res) => {
  const schema = loadSchema(req.params.companyId, req.params.datasetId);
  if (!schema) return res.status(404).json({ error: 'Schema not found' });
  res.json(schema);
});

app.get('/api/companies/:companyId/datasets/:datasetId/computed', (req, res) => {
  const computed = loadComputedSafe(req.params.companyId, req.params.datasetId);
  if (!computed) return res.status(404).json({ error: 'Not found' });
  res.json(computed);
});

app.get('/api/companies/:companyId/datasets/:datasetId/records', (req, res) => {
  const records = loadDataset(req.params.companyId, req.params.datasetId);
  const page = parseInt(req.query.page) || 0;
  const size = Math.min(parseInt(req.query.size) || 100, 500);
  res.json({ records: records.slice(page * size, (page+1) * size), total: records.length, page, size });
});

app.delete('/api/companies/:companyId/datasets/:datasetId', async (req, res) => {
  try {
    const { companyId, datasetId } = req.params;
    const co  = state.companies[companyId];
    const reg = loadRegistry(companyId);
    const ds  = reg.datasets[datasetId];
    if (!ds) return res.status(404).json({ error: 'Dataset not found' });
    const fileIds = [...(Array.isArray(ds.oaiFileIds) ? ds.oaiFileIds : []), ds.oaiFileId].filter(Boolean);
    if (fileIds.length && co?.vectorStoreId) {
      for (const fid of fileIds) {
        await openai.vectorStores.files.del(co.vectorStoreId, fid).catch(() => {});
        await openai.files.del(fid).catch(() => {});
      }
    }
    // Delete local files
    ['json','schema.json','computed.json','commons.json','drivers.json','trends.json'].forEach(ext => {
      const f = path.join(companyDir(companyId), `${datasetId}.${ext}`);
      if (fs.existsSync(f)) fs.unlinkSync(f);
    });
    delete reg.datasets[datasetId];
    saveRegistry(companyId, reg);
    refreshDataIntakeLayerForCompany(companyId);
    res.json({ success: true });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// Chat
const DETAIL_KW = ['account','vendor','detail','breakdown','each','list all','full','every','all accounts','drill'];

function buildOverviewRequestText(companyName = 'this company') {
  return `Provide a full AI Controller overview for ${companyName} using the available company understanding, data intake layer, computed metrics, commons, driver discovery, trends, and predictions.

Output in clear sections:
1) Company Understanding
2) Data Intake & Quality
3) Current Financial State (KPIs)
4) Driver Discovery (revenue, costs, cash, margin, working capital)
5) Trend + Prediction Layer (good and bad outlook, tied to drivers)
6) Clarification Layer (assumptions, key signals, uncertainties, highest-impact context gaps)
7) Prioritized Actions (immediate, next 30 days, next quarter)

Style requirements:
- Be concise but executive-friendly.
- Explain reasoning, not just numbers.
- If context gaps exist, mention only the top 3 highest-impact gaps and why they matter.
- Do not ask multiple follow-up questions. If needed, include at most one optional context request at the end.`;
}

function buildControllerPromptForMessage({ companyId, co, reg, activeDsIds = [], safeMode = 'unified', message = '' }) {
  const companyProfile = buildCompanyProfileBlock(co);
  const modeDirective = buildModeDirective(safeMode);
  const needsDetail = DETAIL_KW.some(kw => String(message || '').toLowerCase().includes(kw));
  const selectedDataNote = activeDsIds.map(id => {
    const ds = reg.datasets[id];
    return ds ? `${id} :: ${ds.filename || ds.description || ds.document_type || 'dataset'}` : id;
  }).join('\n');
  const dataSummary = buildChatContext(companyId, activeDsIds, needsDetail);
  const basePrompt = `[MODE: ${safeMode.toUpperCase()}]
${modeDirective}

STRICT DATA RULES:
- Use file_search retrieved content from the vector store as the source of truth.
- In addition to retrieval hits, the dataset JSON artifacts (schema, computed, commons, drivers, trends, data intake, company understanding) are stored as text in the vector store.
- Prefer JSON artifact evidence over summary-only text when both are available.
- If evidence is missing, say it clearly, state assumptions, and continue with a best-effort answer.
- For duplicates/highest/lowest/variance, show the retrieval basis and assumptions.
- Prefer values from SEARCH_FACTS_JSON and COMPUTED_JSON blocks when present.
- Only answer from the selected dataset IDs listed below.

CLARIFICATION LAYER REQUIREMENT:
- Include a short section that states: what you think the company does, assumptions made, key signals used, uncertainties, and what extra data would improve accuracy.
- Keep the response to the initial user ask.
- Show at most 3 highest-impact context gaps after first-pass analysis.
- Do not ask repeated follow-up questions; if needed, include at most one optional context request.

COMPANY PROFILE:
${companyProfile}

DATA SUMMARY:
${dataSummary}

SELECTED DATASETS:
${selectedDataNote || 'ALL'}

DETAIL LEVEL: ${needsDetail ? 'HIGH' : 'STANDARD'}

USER QUESTION:
${message}`;
  const isOverviewRequest = /ai controller overview|full ai controller overview|provide a full ai controller overview/i.test(message);
  const sectionedOverviewProtocol = `
SECTIONED SYNTHESIS PROTOCOL (for overview):
- Build the answer section-by-section in this order:
  1) Company Understanding
  2) Data Intake & Quality
  3) Current Financial State
  4) Drivers
  5) Trends & Predictions (Trend -> Driver -> Implication)
  6) Clarification Layer (assumptions, key uncertainties, top 3 context gaps)
  7) Prioritized Actions
- Use evidence from JSON artifacts first (company understanding, intake, computed, commons, drivers, trends).
- Keep sections crisp, avoid repetition, and include confidence per section.
`;
  return isOverviewRequest ? `${basePrompt}\n\n${sectionedOverviewProtocol}` : basePrompt;
}

function parseRecipients(input) {
  return String(input || '')
    .split(/[;,]/)
    .map(v => v.trim())
    .filter(Boolean)
    .filter((v, i, arr) => arr.indexOf(v) === i);
}

function isValidEmail(address) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(address || '').trim());
}

function getGraphMailConfig() {
  return {
    applicationId: process.env.GRAPH_APPLICATION_ID || '',
    directoryId: process.env.GRAPH_DIRECTORY_ID || '',
    clientSecret: process.env.GRAPH_CLIENT_SECRET || '',
    senderEmail: process.env.GRAPH_SENDER_EMAIL || ''
  };
}

function getMissingGraphMailConfigFields(cfg) {
  const missing = [];
  if (!cfg.applicationId) missing.push('GRAPH_APPLICATION_ID');
  if (!cfg.directoryId) missing.push('GRAPH_DIRECTORY_ID');
  if (!cfg.clientSecret) missing.push('GRAPH_CLIENT_SECRET');
  if (!cfg.senderEmail) missing.push('GRAPH_SENDER_EMAIL');
  return missing;
}

async function getGraphAccessToken(cfg) {
  const tokenUrl = `https://login.microsoftonline.com/${cfg.directoryId}/oauth2/v2.0/token`;
  const body = new URLSearchParams({
    client_id: cfg.applicationId,
    client_secret: cfg.clientSecret,
    scope: 'https://graph.microsoft.com/.default',
    grant_type: 'client_credentials'
  });
  const resp = await fetch(tokenUrl, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body
  });
  const data = await resp.json().catch(() => ({}));
  if (!resp.ok || !data?.access_token) {
    const detail = data?.error_description || data?.error || 'Could not fetch access token';
    throw new Error(`Graph auth failed: ${detail}`);
  }
  return data.access_token;
}

function escapeHtml(value = '') {
  return String(value || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function overviewTextToHtml(overviewText = '') {
  const lines = String(overviewText || '').split(/\r?\n/);
  const out = [];
  let inList = false;
  for (const raw of lines) {
    const line = raw.trim();
    if (!line) {
      if (inList) {
        out.push('</ul>');
        inList = false;
      }
      continue;
    }
    if (/^#{1,6}\s+/.test(line)) {
      if (inList) {
        out.push('</ul>');
        inList = false;
      }
      const level = Math.min(6, (line.match(/^#+/) || ['#'])[0].length);
      const text = escapeHtml(line.replace(/^#{1,6}\s+/, ''));
      out.push(`<h${level}>${text}</h${level}>`);
      continue;
    }
    if (/^[-*]\s+/.test(line)) {
      if (!inList) {
        out.push('<ul>');
        inList = true;
      }
      out.push(`<li>${escapeHtml(line.replace(/^[-*]\s+/, ''))}</li>`);
      continue;
    }
    if (inList) {
      out.push('</ul>');
      inList = false;
    }
    out.push(`<p>${escapeHtml(line)}</p>`);
  }
  if (inList) out.push('</ul>');
  return out.join('\n');
}

function buildOverviewEmailHtml({ companyName = '', overviewText = '', generatedAt = '' }) {
  const safeCompany = escapeHtml(companyName || 'Company');
  const safeGenerated = escapeHtml(generatedAt || new Date().toISOString());
  const bodyHtml = overviewTextToHtml(overviewText);
  return `<!doctype html>
<html>
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>AI Controller Overview</title>
  <style>
    body { margin:0; background:#f6f8fb; font-family:Segoe UI, Arial, sans-serif; color:#1f2937; }
    .wrap { max-width:860px; margin:0 auto; padding:24px 16px; }
    .card { background:#ffffff; border:1px solid #e5e7eb; border-radius:12px; overflow:hidden; }
    .head { background:#0f766e; color:#ffffff; padding:16px 20px; }
    .head h1 { margin:0; font-size:20px; font-weight:600; }
    .meta { margin-top:6px; font-size:12px; opacity:.9; }
    .body { padding:20px; line-height:1.55; font-size:14px; }
    .body h1,.body h2,.body h3 { color:#0f172a; margin:20px 0 10px; }
    .body h1 { font-size:20px; } .body h2 { font-size:18px; } .body h3 { font-size:16px; }
    .body p { margin:0 0 10px; }
    .body ul { margin:0 0 12px 18px; padding:0; }
    .body li { margin:0 0 6px; }
    .foot { padding:12px 20px; border-top:1px solid #e5e7eb; font-size:12px; color:#6b7280; background:#fafafa; }
  </style>
</head>
<body>
  <div class="wrap">
    <div class="card">
      <div class="head">
        <h1>AI Controller Overview</h1>
        <div class="meta">${safeCompany} | Generated ${safeGenerated}</div>
      </div>
      <div class="body">
        ${bodyHtml}
      </div>
      <div class="foot">Generated by Proformance AI Controller</div>
    </div>
  </div>
</body>
</html>`;
}

async function sendGraphOverviewEmail({ cfg, recipients = [], subject = '', html = '' }) {
  const token = await getGraphAccessToken(cfg);
  const endpoint = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(cfg.senderEmail)}/sendMail`;
  const payload = {
    message: {
      subject,
      body: { contentType: 'HTML', content: html },
      toRecipients: recipients.map(address => ({ emailAddress: { address } }))
    },
    saveToSentItems: true
  };
  const resp = await fetch(endpoint, {
    method: 'POST',
    headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
    body: JSON.stringify(payload)
  });
  if (!resp.ok) {
    const text = await resp.text().catch(() => '');
    throw new Error(`Graph send failed (${resp.status}): ${text.slice(0, 500)}`);
  }
}

app.post('/api/companies/:companyId/chat', async (req, res) => {
  try {
    const { companyId } = req.params;
    const { message, mode, model = 'gpt-4o', datasetIds, usePureAgentFlow } = req.body;
    if (!message) return res.status(400).json({ error: 'No message' });

    const co  = await ensureCompany(companyId);
    const reg = loadRegistry(companyId);

    res.setHeader('Content-Type', 'text/event-stream');
    res.setHeader('Cache-Control', 'no-cache');
    res.setHeader('Connection', 'keep-alive');
    let responseClosed = false;
    const safeWrite = (payload) => {
      if (responseClosed || res.writableEnded || res.destroyed) return false;
      res.write(`data: ${JSON.stringify(payload)}\n\n`);
      return true;
    };
    const safeEnd = () => {
      if (responseClosed || res.writableEnded || res.destroyed) return;
      responseClosed = true;
      res.end();
    };

    const activeDsIds = datasetIds?.length
      ? datasetIds.filter(id => reg.datasets[id])
      : Object.keys(reg.datasets);

    for (const dsId of activeDsIds) {
      await ensureDatasetVectorArtifacts(companyId, dsId, co, reg);
    }

    const needsDetail   = DETAIL_KW.some(kw => message.toLowerCase().includes(kw));
    const requestedMode = String(mode || 'reporting').toLowerCase();
    const safeMode = ALLOWED_MODES.has(requestedMode) ? requestedMode : 'reporting';
    const companyProfile = buildCompanyProfileBlock(co);
    const modeDirective = buildModeDirective(safeMode);
    const selectedDataNote = activeDsIds.map(id => {
      const ds = reg.datasets[id];
      return ds ? `${id} :: ${ds.filename || ds.description || ds.document_type || 'dataset'}` : id;
    }).join('\n');
    const selectedFileIds = [...new Set(activeDsIds.flatMap(id => {
      const ds = reg.datasets[id];
      if (!ds) return [];
      const ids = Array.isArray(ds.oaiFileIds) ? ds.oaiFileIds : [];
      return [...ids, ds.oaiFileId].filter(Boolean);
    }))];
    appendChatLog(companyId, { role: 'user', text: message, mode: safeMode, model });

    const dataSummary = buildChatContext(companyId, activeDsIds, needsDetail);

    const basePrompt = `[MODE: ${safeMode.toUpperCase()}]
${modeDirective}

STRICT DATA RULES:
- Use file_search retrieved content from the vector store as the source of truth.
- In addition to retrieval hits, the dataset JSON artifacts (schema, computed, commons, drivers, trends, data intake, company understanding) are stored as text in the vector store.
- Prefer JSON artifact evidence over summary-only text when both are available.
- If evidence is missing, say it clearly, state assumptions, and continue with a best-effort answer.
- For duplicates/highest/lowest/variance, show the retrieval basis and assumptions.
- Prefer values from SEARCH_FACTS_JSON and COMPUTED_JSON blocks when present.
- Only answer from the selected dataset IDs listed below.

CLARIFICATION LAYER REQUIREMENT:
- Include a short section that states: what you think the company does, assumptions made, key signals used, uncertainties, and what extra data would improve accuracy.
- Keep the response to the initial user ask.
- Show at most 3 highest-impact context gaps after first-pass analysis.
- Do not ask repeated follow-up questions; if needed, include at most one optional context request.

COMPANY PROFILE:
${companyProfile}

DATA SUMMARY:
${dataSummary}

SELECTED DATASETS:
${selectedDataNote || 'ALL'}

DETAIL LEVEL: ${needsDetail ? 'HIGH' : 'STANDARD'}

USER QUESTION:
${message}`;

    const isOverviewRequest = /ai controller overview|full ai controller overview|provide a full ai controller overview/i.test(message);
    const sectionedOverviewProtocol = `
SECTIONED SYNTHESIS PROTOCOL (for overview):
- Build the answer section-by-section in this order:
  1) Company Understanding
  2) Data Intake & Quality
  3) Current Financial State
  4) Drivers
  5) Trends & Predictions (Trend -> Driver -> Implication)
  6) Clarification Layer (assumptions, key uncertainties, top 3 context gaps)
  7) Prioritized Actions
- Use evidence from JSON artifacts first (company understanding, intake, computed, commons, drivers, trends).
- Keep sections crisp, avoid repetition, and include confidence per section.
`;
    const effectivePrompt = isOverviewRequest ? `${basePrompt}\n\n${sectionedOverviewProtocol}` : basePrompt;
    const pureAgentEnabled = toBool(usePureAgentFlow);

    if (pureAgentEnabled) {
      const workflow = { input_as_text: effectivePrompt, input_text: effectivePrompt };
      const conversationHistory = [
        { role: 'user', content: [{ type: 'input_text', text: workflow.input_as_text }] }
      ];
      const guardrailsResult = await runAndApplyGuardrails(workflow.input_as_text, AGENT_GUARDRAILS_CONFIG, conversationHistory, workflow);
      if (guardrailsResult.hasTripwire) {
        const blockedText = formatGuardrailFailMessage(guardrailsResult.failOutput);
        safeWrite({ type: 'text', content: blockedText });
        appendChatLog(companyId, { role: 'assistant', text: blockedText, mode: safeMode, engine: 'agent-guardrails', model });
        safeWrite({ type: 'done', engine: 'agent', model });
        safeEnd();
        return;
      }

      const vectorStoreId = process.env.PURE_AGENT_VECTOR_STORE_ID || co.vectorStoreId;
      const response = await openai.responses.create({
        model,
        tools: [{ type: 'file_search', vector_store_ids: [vectorStoreId] }],
        input: [
          { role: 'system', content: [{ type: 'input_text', text: CONTROLLER_PERSONA }] },
          { role: 'user', content: [{ type: 'input_text', text: guardrailsResult.safeText || workflow.input_as_text }] }
        ],
        max_output_tokens: 4096,
        store: true
      });
      const assistantText = extractResponsesText(response) || 'No response text returned.';
      safeWrite({ type: 'text', content: assistantText });
      appendChatLog(companyId, { role: 'assistant', text: assistantText, mode: safeMode, engine: 'agent', model });
      safeWrite({ type: 'done', engine: 'agent', model });
      safeEnd();
      return;
    }

    if (isGpt5Model(model)) {
      const response = await openai.responses.create({
        model,
        tools: [{ type: 'file_search', vector_store_ids: [co.vectorStoreId] }],
        input: [
          { role: 'system', content: [{ type: 'input_text', text: CONTROLLER_PERSONA }] },
          { role: 'user', content: [{ type: 'input_text', text: effectivePrompt }] }
        ],
        max_output_tokens: 4096
      });
      const assistantText = extractResponsesText(response);
      if (assistantText) {
        safeWrite({ type: 'text', content: assistantText });
        appendChatLog(companyId, { role: 'assistant', text: assistantText, mode: safeMode, engine: 'vector-responses', model });
        safeWrite({ type: 'done', engine: 'vector', model });
        safeEnd();
        return;
      }
      // Fallback: if Responses API returns no renderable text, continue to threaded run path below.
    }

    const threadKey = `co:${companyId}`;
    let threadId = state.threads[threadKey];
    if (!threadId) {
      const t = await openai.beta.threads.create({ tool_resources: { file_search: { vector_store_ids: [co.vectorStoreId] } } });
      threadId = t.id;
      state.threads[threadKey] = threadId;
      saveState();
    }
    const messagePayload = {
      role: 'user',
      content: effectivePrompt
    };
    // Attachments are optional because the thread already has vector_store_ids bound.
    // Keep under API hard limit if provided.
    if (selectedFileIds.length > 0 && selectedFileIds.length <= 10) {
      messagePayload.attachments = selectedFileIds.map(fileId => ({ file_id: fileId, tools: [{ type: 'file_search' }] }));
    }
    await openai.beta.threads.messages.create(threadId, messagePayload);
    const runModel = isGpt5Model(model) ? 'gpt-4o' : model;
    const stream = openai.beta.threads.runs.stream(threadId, {
      assistant_id: co.assistantId,
      model: runModel,
      additional_instructions: `Always ground analysis in retrieved file_search context from the vector store. Do not invent values or rows. Prefer JSON artifacts (schema/computed/commons/drivers/trends/data intake/company understanding) and SEARCH_FACTS_JSON blocks over summary text when both exist. Include a concise clarification layer (company understanding, assumptions, key signals, uncertainties, data that would improve accuracy). Provide a full first-pass answer using available evidence. Surface only top context gaps (max 3). Do not ask repeated follow-up questions; if needed, include at most one optional context request.`
    });
    let assistantText = '';
    stream.on('textDelta', d => {
      if (d.value) {
        assistantText += d.value;
        safeWrite({ type: 'text', content: d.value });
      }
    });
    stream.on('end',   ()  => {
      appendChatLog(companyId, { role: 'assistant', text: assistantText, mode: safeMode, engine: 'vector', model: runModel });
      safeWrite({ type: 'done', engine: 'vector', model: runModel });
      safeEnd();
    });
    stream.on('error', e  => {
      safeWrite({ type: 'error', content: e.message });
      safeEnd();
    });
  } catch (e) {
    console.error('Chat error:', e);
    if (!res.writableEnded && !res.destroyed) {
      res.write(`data: ${JSON.stringify({ type: 'error', content: e.message })}\n\n`);
      res.end();
    }
  }
});

app.post('/api/companies/:companyId/overview-email', async (req, res) => {
  try {
    const { companyId } = req.params;
    const { to, model = 'gpt-5.4', datasetIds, usePureAgentFlow = true } = req.body || {};
    const recipients = parseRecipients(to);
    if (!recipients.length) return res.status(400).json({ error: 'Missing recipient email in "to"' });
    const invalid = recipients.filter(r => !isValidEmail(r));
    if (invalid.length) return res.status(400).json({ error: `Invalid email(s): ${invalid.join(', ')}` });

    const graphCfg = getGraphMailConfig();
    const missingGraphCfg = getMissingGraphMailConfigFields(graphCfg);
    if (missingGraphCfg.length) {
      return res.status(400).json({ error: `Missing Graph mail config in .env: ${missingGraphCfg.join(', ')}` });
    }

    const co = await ensureCompany(companyId);
    const reg = loadRegistry(companyId);
    const activeDsIds = datasetIds?.length
      ? datasetIds.filter(id => reg.datasets[id])
      : Object.keys(reg.datasets);

    for (const dsId of activeDsIds) {
      await ensureDatasetVectorArtifacts(companyId, dsId, co, reg);
    }

    const overviewMessage = buildOverviewRequestText(co?.name || 'this company');
    const requestedMode = 'unified';
    const safeMode = ALLOWED_MODES.has(requestedMode) ? requestedMode : 'reporting';
    const effectivePrompt = buildControllerPromptForMessage({
      companyId,
      co,
      reg,
      activeDsIds,
      safeMode,
      message: overviewMessage
    });

    let inputText = effectivePrompt;
    if (toBool(usePureAgentFlow)) {
      const workflow = { input_as_text: effectivePrompt, input_text: effectivePrompt };
      const conversationHistory = [
        { role: 'user', content: [{ type: 'input_text', text: workflow.input_as_text }] }
      ];
      const guardrailsResult = await runAndApplyGuardrails(workflow.input_as_text, AGENT_GUARDRAILS_CONFIG, conversationHistory, workflow);
      if (guardrailsResult.hasTripwire) {
        return res.status(400).json({ error: formatGuardrailFailMessage(guardrailsResult.failOutput) });
      }
      inputText = guardrailsResult.safeText || workflow.input_as_text;
    }

    const vectorStoreId = process.env.PURE_AGENT_VECTOR_STORE_ID || co.vectorStoreId;
    const response = await openai.responses.create({
      model,
      tools: [{ type: 'file_search', vector_store_ids: [vectorStoreId] }],
      input: [
        { role: 'system', content: [{ type: 'input_text', text: CONTROLLER_PERSONA }] },
        { role: 'user', content: [{ type: 'input_text', text: inputText }] }
      ],
      max_output_tokens: 4096,
      store: true
    });
    const overviewText = extractResponsesText(response);
    if (!overviewText) throw new Error('No overview text was generated.');

    const generatedAt = new Date().toISOString();
    const subject = `AI Controller Overview | ${co.name || 'Company'} | ${generatedAt.slice(0, 10)}`;
    const html = buildOverviewEmailHtml({
      companyName: co.name || 'Company',
      overviewText,
      generatedAt
    });
    await sendGraphOverviewEmail({
      cfg: graphCfg,
      recipients,
      subject,
      html
    });
    appendChatLog(companyId, { role: 'assistant', text: `Overview email sent to: ${recipients.join(', ')}`, mode: safeMode, engine: 'email', model });
    res.json({ success: true, sent_to: recipients, subject });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/companies/:companyId/reset', (req, res) => {
  const { companyId } = req.params;
  if (!state.companies[companyId]) return res.status(404).json({ error: 'Company not found' });
  const threadKey = `co:${companyId}`;
  if (state.threads[threadKey]) {
    delete state.threads[threadKey];
    saveState();
  }
  fs.appendFileSync(chatLogFile(companyId), `\n[${new Date().toISOString()}] --- CHAT RESET ---\n\n`, 'utf8');
  res.json({ success: true });
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`\nPROFORMANCE AI CONTROLLER:  http://localhost:${PORT}`));


