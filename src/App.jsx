import { useState, useRef, useEffect, createContext, useContext } from "react";
import * as XLSX from "xlsx";
import { LineChart, Line, BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer, ReferenceLine } from "recharts";
import { createClient } from "@supabase/supabase-js";

const invalidAuthLink = /error=|error_code=/.test(window.location.hash);
const passwordLink = /type=(recovery|invite)/.test(window.location.hash);
const supabase = createClient(
  import.meta.env.VITE_SUPABASE_URL,
  import.meta.env.VITE_SUPABASE_ANON_KEY,
  { auth: { storage: window.sessionStorage } }
);

// ── Utility helpers ──────────────────────────────────────────────────────────
const fmt = (n) =>
  new Intl.NumberFormat("id-ID", { style: "currency", currency: "IDR", maximumFractionDigits: 0 }).format(n || 0);

function localDateKey(d = new Date()) {
  return [d.getFullYear(), String(d.getMonth() + 1).padStart(2, "0"), String(d.getDate()).padStart(2, "0")].join("-");
}
const today = () => localDateKey();
function reportPeriodBounds(key, now = new Date()) {
  const y = now.getFullYear(), m = now.getMonth(), end = localDateKey(now);
  const date = (year, month, day) => localDateKey(new Date(year, month, day));
  if (key === "thisMonth") return { from: date(y,m,1), to: end };
  if (key === "lastMonth") return { from: date(y,m-1,1), to: date(y,m,0) };
  if (key === "thisQuarter") return { from: date(y,Math.floor(m/3)*3,1), to: end };
  if (key === "ytd") return { from: date(y,0,1), to: end };
  if (key === "lastYear") return { from: date(y-1,0,1), to: date(y-1,11,31) };
  return { from: "", to: "" };
}
function recordedCashSummary(kas, from, to) {
  const valid = (k) => /^\d{4}-\d{2}-\d{2}$/.test(k.date || "") && ["in","out"].includes(k.type) && Number.isFinite(Number(k.amount)) && Number(k.amount) >= 0;
  const dated = kas.filter(valid);
  const signed = (k) => (k.type === "in" ? 1 : -1) * Number(k.amount);
  const opening = from ? dated.filter(k => k.date < from).reduce((n,k) => n+signed(k),0) : 0;
  const period = dated.filter(k => (!from || k.date >= from) && (!to || k.date <= to));
  const inflows = period.filter(k => k.type === "in").reduce((n,k) => n+Number(k.amount),0);
  const outflows = period.filter(k => k.type === "out").reduce((n,k) => n+Number(k.amount),0);
  return { opening, inflows, outflows, net: inflows-outflows, closing: opening+inflows-outflows, excluded: kas.length-dated.length };
}
function recordedPosition(assets, capital, loans, loanPayments, kas, asOf) {
  const through = (d) => /^\d{4}-\d{2}-\d{2}$/.test(d || "") && d <= asOf;
  const cash = recordedCashSummary(kas,"",asOf);
  const fleetCost = assets.filter(a => through(a.purchaseDate)).reduce((n,a) => n+Number(a.purchasePrice || 0),0);
  const ownerCapital = capital.filter(c => c.type === "capital" && through(c.date)).reduce((n,c) => n+Number(c.amount || 0),0);
  const activeLoans = loans.filter(l => through(l.startDate));
  const loanRecorded = activeLoans.reduce((n,l) => n+Number(l.principal || 0),0);
  const loanInstallments = loanPayments.filter(p => through(p.date) && activeLoans.some(l => l.id === p.loanId)).reduce((n,p) => n+Number(p.amount || 0),0);
  return { cash: cash.closing, fleetCost, ownerCapital, loanRecorded, loanInstallments, excludedCash: cash.excluded };
}
function scheduledLoanMonth(loan, key) {
  const start = (loan.startDate || "").slice(0,7);
  if (!/^\d{4}-\d{2}$/.test(start) || start > key) return false;
  const [y,m] = start.split("-").map(Number), [ky,km] = key.split("-").map(Number);
  const elapsed = (ky-y)*12+km-m, term = Number(loan.termMonths);
  return !(Number.isFinite(term) && term > 0 && elapsed >= term);
}
function perTripMetrics(revenue, profit, trips) {
  return { revenuePerTrip: trips.length ? revenue/trips.length : null, profitPerTrip: trips.length ? profit/trips.length : null };
}


function genId() {
  return Math.random().toString(36).slice(2, 9);
}

function useIsMobile() {
  const [isMobile, setIsMobile] = useState(() => window.innerWidth < 1024);
  useEffect(() => {
    const handler = () => setIsMobile(window.innerWidth < 1024);
    window.addEventListener("resize", handler);
    return () => window.removeEventListener("resize", handler);
  }, []);
  return isMobile;
}

// ── CSV parser that handles quoted values with commas ─────────────────────────
function parseCSV(text) {
  const rows = [];
  const lines = text.split(/\r?\n/);
  for (const line of lines) {
    if (line === "") { rows.push([]); continue; }
    const cells = [];
    let cur = "";
    let inQuote = false;
    for (let i = 0; i < line.length; i++) {
      const c = line[i];
      if (c === '"') {
        if (inQuote && line[i + 1] === '"') { cur += '"'; i++; }
        else inQuote = !inQuote;
      } else if (c === "," && !inQuote) {
        cells.push(cur);
        cur = "";
      } else {
        cur += c;
      }
    }
    cells.push(cur);
    rows.push(cells);
  }
  return rows;
}

// ── Parse the employee's monthly sheet ────────────────────────────────────────
// The sheet has TWO sections:
//   Section 1: TRIPS (starts after header row "NO,TANGGAL MUAT,...", ends at "TOTAL" row)
//   Section 2: EXPENSES (starts at "PENGELUARAN TAMBAHAN ...", ends at final "TOTAL" row)
// Each trip can span multiple rows (sub-rows for extra LAIN-LAIN charges).
// Returns { trips, expenses, truckPlate } — truckPlate is auto-detected.

const importText = (value) => String(value ?? "").trim().toUpperCase().replace(/\s+/g, " ");
function importTripKey(t) {
  const base = `${t.date}|${importText(t.nopol)}`;
  return t.contNo ? `CONT:${base}|${importText(t.contNo)}` : `ALT:${base}|${importText(t.destination)}|${importText(t.invNo)}`;
}
function importExpenseLabel(e) {
  const label = importText(e.description);
  return /^(DRIVER ALLOWANCE|SANGU)(\s|$)/.test(label) ? "SANGU" : label;
}
function importExpenseKey(e, withAmount = true) {
  const date = e.expenseType === "driver" ? e.date : String(e.date).slice(0, 7);
  return JSON.stringify([e.expenseType, date, importText(e.truck), importExpenseLabel(e), ...(withAmount ? [Number(e.amount)] : [])]);
}
function importTripValues(t) {
  return JSON.stringify([t.date, t.invNo, t.destination, t.nopol, t.contNo, t.sangu, t.jual, t.total, t.profit, t.lainAmt, t.lainLabel, t.lainItems, t.sourceId || ""]);
}
function planMonthlyImport(trips, expenses, parsed) {
  const byTrip = new Map();
  for (const t of trips) {
    const key = importTripKey(t);
    if (!byTrip.has(key)) byTrip.set(key, []);
    byTrip.get(key).push(t);
  }
  const seenTrips = new Set();
  const seenTripIds = new Set();
  const tripPlan = parsed.trips.map((t) => {
    const key = importTripKey(t);
    if (seenTrips.has(key)) throw new Error("Repeated trip in the sheet. Review its date, plate and container before importing.");
    seenTrips.add(key);
    if (t.sourceId && seenTripIds.has(t.sourceId)) throw new Error("Repeated trip ID in the sheet.");
    seenTripIds.add(t.sourceId);
    const byId = t.sourceId ? trips.filter((old) => old.sourceId === t.sourceId) : [];
    const semantic = byTrip.get(key) || [];
    if (t.sourceId && semantic.some((old) => old.sourceId && old.sourceId !== t.sourceId)) throw new Error("Trip identity conflicts with a different permanent ID.");
    if (byId.length && semantic.some((old) => old.id !== byId[0].id)) throw new Error("Trip ID correction collides with another existing trip.");
    const matches = byId.length ? byId : semantic;
    if (matches.length > 1) throw new Error("Multiple existing trips match a sheet trip. Resolve the duplicates before importing.");
    const before = matches[0];
    if (before && before.date.slice(0, 7) !== t.date.slice(0, 7)) throw new Error("A trip ID moved between months. Reconcile both periods before importing.");
    return { incoming: t, before, action: !before ? "add" : importTripValues(before) === importTripValues(t) ? "skip" : "update" };
  });
  const available = new Set(expenses.filter((e) => e.source === "import" || e._fpKey).map((e) => e.id));
  const seenExpenseIds = new Set();
  const expensePlan = parsed.expenses.map((e) => {
    if (e.sourceId && seenExpenseIds.has(e.sourceId)) throw new Error("Repeated expense ID in the sheet.");
    seenExpenseIds.add(e.sourceId);
    const candidates = expenses.filter((old) => available.has(old.id));
    const byId = e.sourceId ? expenses.filter((old) => old.sourceId === e.sourceId) : [];
    const linked = byId.length ? byId : e._importLineKey ? candidates.filter((old) => old._importLineKey === e._importLineKey) : [];
    if (byId.length && !available.has(byId[0].id)) throw new Error("Expense ID is claimed more than once.");
    if (linked.length > 1) throw new Error("Multiple expenses match an imported line. Review duplicates before importing.");
    const before = linked[0] || candidates.find((old) => !old._importLineKey && !old.sourceId && importExpenseKey(old) === importExpenseKey(e));
    if (before) {
      if (before.date.slice(0, 7) !== e.date.slice(0, 7)) throw new Error("An expense ID moved between months. Reconcile both periods before importing.");
      available.delete(before.id);
      return { incoming: e, before, action: expenseImportValues(before) === expenseImportValues(e) ? "skip" : "update" };
    }
    // Legacy keys omit containers and changed format over time. Do not guess which
    // old line a changed amount belongs to, or silently append a second payment.
    if (candidates.some((old) => !old._importLineKey && importExpenseKey(old, false) === importExpenseKey(e, false))) {
      throw new Error(`Changed legacy expense needs review: ${e.date} ${e.truck} ${e.description}. Reconcile it before importing.`);
    }
    return { incoming: e, action: "add" };
  });
  return { tripPlan, expensePlan };
}

function validImportDate(value) {
  return /^\d{4}-\d{2}-\d{2}$/.test(value || "") && Number.isFinite(Date.parse(value)) && new Date(value).toISOString().slice(0, 10) === value;
}
function importNumber(value, label) {
  if (value === "" || value == null || typeof value === "boolean" || !Number.isFinite(Number(value))) throw new Error(`${label} must be a number; blank is not zero.`);
  return Number(value);
}
function importRows(rows, required, name) {
  const headers = (rows[0] || []).map((x) => String(x).trim().toLowerCase());
  if (new Set(headers).size !== headers.length || required.some((h) => !headers.includes(h))) throw new Error(`${name}: missing or duplicate column headers.`);
  return rows.slice(1).map((r, i) => ({ r, i })).filter(({ r }) => r.some((v) => v !== "" && v != null)).map(({ r, i }) => ({ ...Object.fromEntries(headers.map((h, j) => [h, r[j] ?? ""])), _row: i + 2 }));
}
function readImportControls(sheets, month) {
  const normalized = sheets.find((s) => importText(s.name) === "MONTH CONTROL");
  if (normalized) {
    const rows = importRows(normalized.rows, ["month", "holder_id", "coverage_through", "opening", "transfers", "spending", "closing"], "Month Control").filter((r) => r.month === month);
    if (rows.length !== 1) throw new Error("Month Control requires exactly one row for the selected month.");
    const row = rows[0];
    return { month, holderId: row.holder_id, through: row.coverage_through, opening: row.opening, transfers: row.transfers, spending: row.spending, closing: row.closing, sourceRef: `Month Control!${row._row}` };
  }
  const kas = sheets.find((s) => importText(s.name) === "KAS");
  if (!kas) return null;
  const blocks = []; let block = null;
  for (const [i, row] of kas.rows.entries()) {
    if (importText(row[0]) === "TANGGAL" && importText(row[1]) === "KETERANGAN") { block = { rows: [], row: i + 1 }; blocks.push(block); }
    else if (block && (importText(row[1]) === "KAS" || importText(row[1]).startsWith("SISA KAS") || importText(row[1]) === "PENGELUARAN")) block.rows.push({ row, index: i + 1 });
  }
  const date = (v) => typeof v === "number" ? new Date(Math.round((v - 25569) * 86400000)).toISOString().slice(0, 10) : String(v || "").slice(0, 10);
  const matching = blocks.filter((b) => b.rows.some(({ row }) => date(row[0]).slice(0, 7) === month) && date(b.rows[0]?.row[0]).slice(0, 7) === month);
  if (matching.length !== 1) throw new Error("KAS month cannot be identified uniquely from its transaction dates.");
  const b = matching[0]; const opening = b.rows.find(({ row }) => importText(row[1]).startsWith("SISA KAS"));
  const spends = b.rows.filter(({ row }) => importText(row[1]) === "PENGELUARAN");
  if (spends.length !== 1) throw new Error("KAS needs one expense summary for this month.");
  const transfers = b.rows.filter(({ row }) => importText(row[1]) === "KAS");
  if (transfers.some(({ row }) => !validImportDate(date(row[0])) || date(row[0]).slice(0, 7) !== month)) throw new Error("KAS includes a transfer outside its month. Correct the source period before importing.");
  const end = new Date(Number(month.slice(0, 4)), Number(month.slice(5, 7)), 0).getDate();
  return { month, holderId: "", through: `${month}-${end}`, opening: opening ? Number(opening.row[2] || 0) - Number(opening.row[3] || 0) : 0, transfers: transfers.reduce((s, { row }) => s + importNumber(row[2], "KAS transfer"), 0), spending: spends[0].row[3] ?? "", closing: spends[0].row[4] ?? "", sourceRef: `KAS!D${spends[0].index}:E${spends[0].index}`, transferRows: transfers.map(({ row }) => ({ date: date(row[0]), amount: Number(row[2]) })) };
}
function parseStructuredImport(sheets, month) {
  const find = (name) => sheets.find((s) => importText(s.name) === name);
  if (!find("TRIPS") && !find("EXPENSES")) return null;
  if (!find("TRIPS") || !find("EXPENSES")) throw new Error("Structured workbooks require both Trips and Expenses tables.");
  const tripRows = importRows(find("TRIPS").rows, ["trip_id", "date", "invoice", "truck", "container", "destination", "revenue"], "Trips");
  const expenseRows = importRows(find("EXPENSES").rows, ["expense_id", "date", "trip_id", "truck", "description", "category", "amount", "paid_by", "holder_id"], "Expenses");
  for (const [rows, field] of [[tripRows, "trip_id"], [expenseRows, "expense_id"]]) {
    const ids = new Set();
    for (const r of rows) {
      const id = String(r[field]).trim();
      if (!id || ids.has(id)) throw new Error(`Missing or duplicate ${field} at row ${r._row}.`);
      ids.add(id);
      if (!validImportDate(r.date)) throw new Error(`Invalid ISO date at row ${r._row}. Use YYYY-MM-DD text.`);
    }
  }
  const trips = tripRows.filter((r) => r.date.startsWith(month)).map((r) => ({ id: genId(), sourceId: String(r.trip_id).trim(), date: r.date, invNo: r.invoice, nopol: importText(r.truck), contNo: r.container, destination: r.destination, jual: importNumber(r.revenue, "Revenue"), source: "import", sourceRef: `Trips!${r._row}` }));
  const expenses = expenseRows.filter((r) => r.date.startsWith(month)).map((r) => ({ id: genId(), sourceId: String(r.expense_id).trim(), tripSourceId: String(r.trip_id).trim(), date: r.date, truck: importText(r.truck), description: r.description, category: r.category || "Other", amount: importNumber(r.amount, "Expense amount"), paidBy: r.paid_by, holderId: String(r.holder_id).trim(), cashEntryId: r.cash_entry_id || "", expenseType: r.trip_id ? "driver" : r.truck ? "truck" : "overhead", source: "import", sourceRef: `Expenses!${r._row}` }));
  for (const e of expenses) if (e.tripSourceId && !trips.some((t) => t.sourceId === e.tripSourceId)) throw new Error(`Expense ${e.sourceId} references a trip outside this import month or missing from Trips.`);
  for (const t of trips) {
    const linked = expenses.filter((e) => e.tripSourceId === t.sourceId);
    if (linked.some((e) => e.date !== t.date || e.truck !== t.nopol)) throw new Error(`Driver expenses must have the trip date and truck: ${t.sourceId}.`);
    t.sangu = 0; t.lainItems = linked.map((e) => ({ label: e.description, amount: e.amount }));
    t.lainAmt = linked.reduce((s, e) => s + e.amount, 0); t.lainLabel = t.lainItems.map((x) => x.label).join(" + ");
    t.total = t.lainAmt; t.profit = t.jual - t.total;
  }
  return { trips, expenses, structured: true, truckPlate: trips[0]?.nopol || "" };
}
function expenseImportValues(e) {
  return JSON.stringify([importExpenseKey(e), e.date, e.description, e.category, e.sourceId || "", e.paidBy || "", e.holderId || "", e.cashEntryId || "", e.tripSourceId || ""]);
}
function buildImportReview({ trips, expenses, pettyTopups, kas, pettyHolders, assets, parsed, month, controls, holderId, importLogs, reason = "", acknowledged = false }) {
  const errors = [], warnings = [];
  let plan = { tripPlan: [], expensePlan: [] };
  const active = pettyHolders.filter((h) => h.active);
  const selected = holderId || controls?.holderId || (active.length === 1 ? active[0].id : "");
  const prepared = { ...parsed, trips: parsed.trips.map((t) => ({ ...t })), expenses: parsed.expenses.map((e) => ({ ...e, paidBy: e.paidBy || (e.usePettyCash === false ? "main_cash" : "petty_cash"), holderId: e.paidBy === "petty_cash" ? (e.holderId || (!parsed.structured ? selected : "")) : !e.paidBy && e.usePettyCash !== false ? selected : "" })) };
  const knownTrucks = new Set([...assets.filter((a) => a.nopol).map((a) => importText(a.nopol)), ...trips.map((t) => importText(t.nopol))].filter(Boolean));
  if (!knownTrucks.size) errors.push("Configure the fleet before importing; unknown truck plates cannot be approved.");
  if (controls?.holderId && controls.holderId !== selected) errors.push("Selected holder differs from Month Control.");
  if (!active.some((h) => h.id === selected)) errors.push("Select an active petty-cash holder for this reconciliation.");
  for (const t of prepared.trips) {
    if (!validImportDate(t.date) || !t.date.startsWith(month)) errors.push(`Invalid or out-of-month trip date: ${t.date}.`);
    if (!knownTrucks.has(importText(t.nopol))) errors.push(`Unknown truck: ${t.nopol || "blank"}. Correct the source or fleet.`);
    if (![t.jual, t.total, t.profit].every(Number.isFinite) || t.jual < 0 || t.total < 0 || t.profit !== t.jual - t.total) errors.push("Trip revenue, costs and profit must be valid and reconcile.");
  }
  for (const e of prepared.expenses) {
    if (!validImportDate(e.date) || !e.date.startsWith(month)) errors.push(`Invalid or out-of-month expense date: ${e.date}.`);
    if (!Number.isFinite(e.amount) || e.amount <= 0) errors.push(`Expense must have a positive amount: ${e.description}.`);
    if (e.truck && !knownTrucks.has(importText(e.truck))) errors.push(`Unknown truck: ${e.truck}. Correct the source or fleet.`);
    if (!["petty_cash", "main_cash", "personal_advance"].includes(e.paidBy)) errors.push(`Choose paid_by for ${e.description}.`);
    if (e.paidBy === "petty_cash" && e.holderId !== selected) errors.push(`Petty expense must belong to the selected holder: ${e.description}.`);
    if (e.paidBy === "main_cash") {
      const cash = kas.filter((k) => k.id === e.cashEntryId && k.type === "out" && k.amount === e.amount && k.date === e.date);
      if (cash.length !== 1) errors.push(`Link an existing matching main-cash payment for ${e.description}.`);
    }
    if (e.paidBy === "personal_advance") warnings.push("Personal advances require reimbursement review; no petty-cash or main-cash payment will be created.");
  }
  const cashIds = prepared.expenses.filter((e) => e.cashEntryId).map((e) => e.cashEntryId);
  if (new Set(cashIds).size !== cashIds.length) errors.push("A main-cash payment is linked to multiple imported expenses.");
  try { plan = planMonthlyImport(trips, expenses, prepared); } catch (e) { errors.push(e.message); }
  const projectedTrips = [...trips.map((t) => { const p = plan.tripPlan.find((p) => p.before?.id === t.id); return p?.action === "update" ? { ...t, ...p.incoming, id: t.id } : t; }), ...plan.tripPlan.filter((p) => p.action === "add").map((p) => p.incoming)];
  const projectedExpenses = [...expenses.map((e) => { const p = plan.expensePlan.find((p) => p.before?.id === e.id); return p?.action === "update" ? { ...e, ...p.incoming, id: e.id } : e; }), ...plan.expensePlan.filter((p) => p.action === "add").map((p) => p.incoming)];
  for (const p of plan.expensePlan) if (p.incoming.cashEntryId && (pettyTopups.some((t) => t.kasId === p.incoming.cashEntryId) || expenses.some((e) => e.id !== p.before?.id && e.cashEntryId === p.incoming.cashEntryId))) errors.push("Main-cash payment is already allocated to another expense or top-up.");
  let amounts = null;
  if (controls) try {
    if (!validImportDate(controls.through) || !controls.through.startsWith(month)) throw new Error("Enter a coverage-through date within the selected month.");
    const opening = importNumber(controls.opening, "Opening balance"), transfers = importNumber(controls.transfers, "Transfers"), spending = importNumber(controls.spending, "KAS spending"), closing = importNumber(controls.closing, "Closing balance");
    if (transfers < 0 || spending < 0) throw new Error("Transfer and spending totals cannot be negative.");
    const inPeriod = (x) => x.date?.startsWith(month) && x.date <= controls.through;
    if ([...prepared.trips, ...prepared.expenses].some((x) => x.date > controls.through)) errors.push("Source rows extend beyond the declared coverage date.");
    const matchesHolder = (e) => e.holderId === selected;
    const sum = (a) => a.reduce((s, e) => s + Number(e.amount || 0), 0);
    const priorOpening = sum(pettyTopups.filter((t) => t.holderId === selected && t.date < `${month}-01`)) - sum(expenses.filter((e) => matchesHolder(e) && e.date < `${month}-01`));
    const transferRows = pettyTopups.filter((t) => t.holderId === selected && inPeriod(t));
    const actualTransfers = sum(transferRows);
    const beforeSpending = sum(expenses.filter((e) => matchesHolder(e) && inPeriod(e)));
    const afterSpending = sum(projectedExpenses.filter((e) => matchesHolder(e) && inPeriod(e)));
    const sourceSpending = sum(prepared.expenses.filter((e) => matchesHolder(e) && inPeriod(e)));
    const afterClosing = priorOpening + actualTransfers - afterSpending;
    amounts = { opening, priorOpening, transfers, actualTransfers, spending, sourceSpending, beforeSpending, afterSpending, closing, afterClosing, difference: afterClosing - closing };
    if (opening + transfers - spending !== closing) errors.push("Source opening + transfers − spending does not equal source closing.");
    if (opening !== priorOpening) errors.push("Source opening differs from the website's prior-period closing. Reconcile the earlier period first.");
    if (actualTransfers !== transfers) errors.push("Source transfers differ from recorded petty top-ups. Record or reconcile transfers first.");
    if (sourceSpending !== spending) errors.push("Source expense detail does not equal KAS spending. Resolve the source discrepancy before approval.");
    if (afterSpending !== spending || afterClosing !== closing) errors.push("The resulting website balance or spending differs from the sheet. Review retained website records.");
    const linkedIds = new Set();
    for (const t of transferRows) {
      const c = kas.filter((c) => c.id === t.kasId && c.type === "out" && c.date === t.date && c.amount === t.amount);
      if (c.length !== 1 || linkedIds.has(t.kasId)) errors.push("A top-up is missing, sharing or differing from its linked main-cash entry.");
      linkedIds.add(t.kasId);
    }
    if (controls.transferRows) {
      const keys = (rows) => rows.map((t) => `${t.date}|${t.amount}`).sort().join(";");
      if (keys(controls.transferRows) !== keys(transferRows)) errors.push("KAS transfer dates/amounts differ from website top-ups, even if their totals agree.");
    }
    const missingTrips = trips.filter((t) => inPeriod(t) && !plan.tripPlan.some((p) => p.before?.id === t.id));
    const missingExpenses = expenses.filter((e) => matchesHolder(e) && inPeriod(e) && !plan.expensePlan.some((p) => p.before?.id === e.id));
    if (missingTrips.length || missingExpenses.length) warnings.push(`${missingTrips.length} website trips and ${missingExpenses.length} holder expenses are absent from this upload and will be retained.`);
    if (closing < 0) warnings.push("Negative closing balance: explain the advance, funding gap or timing difference.");
  } catch (e) { errors.push(e.message); }
  const priorApproval = importLogs.find((l) => l.monthYear === month && l.reconciliation?.holderId === selected && l.reconciliation?.amounts);
  if (priorApproval && [...plan.tripPlan, ...plan.expensePlan].some((p) => p.action !== "skip")) warnings.push("This changes a previously reconciled month. Record a correction reason.");
  const uniqueWarnings = [...new Set(warnings)];
  return { errors: [...new Set(errors)], warnings: uniqueWarnings, plan, amounts, holderId: selected, projectedTrips, projectedExpenses, ready: !errors.length && acknowledged && (!uniqueWarnings.length || reason.trim().length >= 10) };
}

// Summarize the final, validated plan rather than the initial parse flags.
function summarizeImportReview(review, parsed, controls) {
  const { tripPlan, expensePlan } = review.plan;
  const entries = [...tripPlan, ...expensePlan];
  const complete = tripPlan.length === parsed.trips.length && expensePlan.length === parsed.expenses.length
    && entries.length > 0 && entries.every((p) => ["add", "update", "skip"].includes(p.action));
  const count = (action) => entries.filter((p) => p.action === action).length;
  const added = count("add"), updated = count("update"), unchanged = count("skip");
  const changes = added + updated;
  const delta = (plan, field) => plan.filter((p) => p.action !== "skip").reduce((sum, p) => sum + Number(p.incoming[field] || 0) - Number(p.before?.[field] || 0), 0);
  return {
    complete, added, updated, unchanged, changes,
    nothingToSave: complete && changes === 0 && !controls && review.errors.length === 0,
    reconciliationOnly: complete && changes === 0 && !!controls,
    revenueDelta: delta(tripPlan, "jual"), tripCostDelta: delta(tripPlan, "total"),
    expenseDelta: delta(expensePlan, "amount"),
  };
}

function selectMonthlyRows(sheets, monthYear) {
  const candidates = sheets.filter(({ rows }) => rows.some((r) => importText(r[0]) === "NO" && importText(r[1]).includes("TANGGAL")));
  const monthNames = ["JAN", "FEB", "MAR", "APR", "MEI", "JUNI", "JULI", "AGST", "SEPT", "OKT", "NOV", "DES"];
  const [year, month] = monthYear.split("-");
  const expected = `${monthNames[Number(month) - 1]} ${year}`;
  const selected = candidates.filter((s) => importText(s.name) === expected);
  if (selected.length === 1) return selected[0].rows;
  if (candidates.length === 1) return candidates[0].rows;
  throw new Error("Select the month matching a monthly trip tab, or use the structured workbook format.");
}

function parseMonthlySheet(rows, monthYear, holderId = "") {
  // Helper to parse currency strings like "  1,050,000 " -> 1050000
  const num = (v) => {
    if (v == null || v === "") return 0;
    if (typeof v === "number") return importNumber(v, "Amount");
    const text = String(v).trim().replace(/^Rp\.?\s*/i, "");
    if (text === "-") return 0;
    if (!/^-?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?$/.test(text)) throw new Error(`Invalid or ambiguous amount: ${v}. Use numeric Excel cells.`);
    return importNumber(text.replace(/,/g, ""), "Amount");
  };
  const str = (v) => (v == null ? "" : String(v).trim());

  // Parse various date formats (Excel serial, M/D/YYYY, DD/MM/YYYY, etc.)
  const parseDate = (v) => {
    if (!v) return "";
    if (typeof v === "number" && v > 40000) {
      const d = new Date(Math.round((v - 25569) * 86400 * 1000));
      return d.toISOString().slice(0, 10);
    }
    const s = String(v).trim();
    if (!s) return "";
    // Try M/D/YYYY or D/M/YYYY
    const parts = s.split(/[\/\-]/);
    if (parts.length === 3) {
      let [a, b, c] = parts.map(Number);
      if (c < 100) c += 2000;
      // Assume M/D/YYYY (US format from CSV)
      if (a > 0 && a <= 12 && b > 0 && b <= 31) {
        return `${c}-${String(a).padStart(2, "0")}-${String(b).padStart(2, "0")}`;
      }
    }
    // Already ISO?
    if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
    return s;
  };

  const trips = [];
  const expenses = [];
  let truckPlate = "";
  // Each entry: { plate, labelCol, amtCol } — one per truck column group in the sheet
  let truckColumns = [];

  // ── Find boundaries ─────────────────────────────────────────────────────
  let tripStartIdx = -1;
  let tripEndIdx = -1;
  let expStartIdx = -1;
  let expEndIdx = -1;

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    if (!row) continue;
    const firstCell = str(row[0]).toUpperCase();
    const secondCell = str(row[1]).toUpperCase();

    if (tripStartIdx === -1 && firstCell === "NO" && secondCell.includes("TANGGAL")) {
      tripStartIdx = i + 1;
      continue;
    }
    if (tripStartIdx !== -1 && tripEndIdx === -1 && secondCell === "TOTAL") {
      tripEndIdx = i;
      continue;
    }
    if (firstCell.startsWith("PENGELUARAN TAMBAHAN")) {
      // Scan every 3rd column across the row for truck headers (col 0, 3, 6, ...)
      // Martha's format: each truck section occupies 2 data cols + 1 spacer col
      truckColumns = [];
      for (let c = 0; c < row.length; c += 3) {
        const cell = str(row[c]).toUpperCase();
        const match = cell.match(/PENGELUARAN TAMBAHAN\s+(.+)/);
        if (match) {
          const plate = match[1].trim();
          truckColumns.push({ plate, labelCol: c, amtCol: c + 1 });
          if (!truckPlate) truckPlate = plate; // keep first plate for legacy return value
        }
      }
      expStartIdx = i + 2;
      continue;
    }
    if (expStartIdx !== -1 && expEndIdx === -1 && firstCell === "TOTAL") {
      expEndIdx = i;
    }
  }

  // ── Parse trips section ─────────────────────────────────────────────────
  if (tripStartIdx !== -1) {
    const endIdx = tripEndIdx === -1 ? rows.length : tripEndIdx;
    let currentTrip = null;

    for (let i = tripStartIdx; i < endIdx; i++) {
      const row = rows[i];
      if (!row) continue;
      const no = row[0];
      const isTripStart = no !== "" && no != null && !isNaN(Number(no));

      if (isTripStart) {
        // Save previous trip if any
        if (currentTrip && (currentTrip.destination || currentTrip.jual > 0)) {
          trips.push(currentTrip);
        }
        const dateStr = parseDate(row[1]);
        const invNo = str(row[2]);
        const destination = str(row[3]);
        const nopol = str(row[4]);
        const contNo = str(row[5]);
        const sangu = num(row[6]);
        const firstLainLabel = str(row[7]);
        const firstLainAmt = num(row[8]);
        const total = num(row[9]);
        const jual = num(row[10]);
        const profit = num(row[11]);

        // Skip empty placeholder rows (NO=4, NO=5 in the sample)
        if (!destination && !jual && !contNo) {
          currentTrip = null;
          continue;
        }

        currentTrip = {
          no: Number(no),
          date: dateStr,
          invNo,
          destination,
          nopol,
          contNo,
          sangu,
          lainItems: firstLainLabel || firstLainAmt > 0 ? [{ label: firstLainLabel, amount: firstLainAmt }] : [],
          total,
          jual,
          profit,
        };

        // Capture truck plate from first trip if not yet known
        if (!truckPlate && nopol) truckPlate = nopol;
      } else if (currentTrip) {
        // Sub-row with extra LAIN-LAIN charge under the current trip
        const subLabel = str(row[7]);
        const subAmt = num(row[8]);
        if (subLabel || subAmt > 0) {
          currentTrip.lainItems.push({ label: subLabel, amount: subAmt });
        }
      }
    }

    // Don't forget the last trip
    if (currentTrip && (currentTrip.destination || currentTrip.jual > 0)) {
      trips.push(currentTrip);
    }
  }

  // Consolidate lainItems into a single lainLabel/lainAmt for backward compat
  for (const t of trips) {
    const totalLain = t.lainItems.reduce((s, x) => s + (Number(x.amount) || 0), 0);
    const labels = t.lainItems.filter((x) => x.label).map((x) => x.label).join(" + ");
    t.lainLabel = labels;
    t.lainAmt = totalLain;
    t.total = t.sangu + totalLain;
    t.profit = t.jual - t.total;
    if (t.date && t.date.slice(0, 7) !== monthYear.slice(0, 7)) {
      throw new Error(`Trip date ${t.date} is outside ${monthYear.slice(0, 7)}. Correct the sheet date or selected month.`);
    }
    if (!t.date) throw new Error("A trip date is missing. Fill it in the sheet before importing.");
    t.id = genId();
    t.source = "import";
  }

  // Emit driver cost expense entries (sangu + each lain item) for Expenses tab + petty cash tracking
  for (const t of trips) {
    if (t.sangu > 0) {
      expenses.push({
        id: genId(),
        date: t.date,
        category: "Salary",
        description: `Driver Allowance${t.destination ? " — " + t.destination : ""}`,
        amount: t.sangu,
        expenseType: "driver",
        truck: t.nopol,
        holderId: holderId || "unassigned",
        source: "import",
        _fpKey: `DRIVER:${t.date}|SANGU|${t.nopol || ""}|${t.sangu}`,
        _importLineKey: `${importTripKey(t)}|SANGU`,
      });
    }
    for (const [itemIndex, item] of t.lainItems.entries()) {
      if (!item.amount || item.amount <= 0) continue;
      expenses.push({
        id: genId(),
        date: t.date,
        category: categorizeExpense(item.label || "Other"),
        description: item.label || "Misc. Expense",
        amount: item.amount,
        expenseType: "driver",
        truck: t.nopol,
        holderId: holderId || "unassigned",
        source: "import",
        _fpKey: `DRIVER:${t.date}|${(item.label || "LAIN").toUpperCase()}|${t.nopol || ""}|${item.amount}`,
        _importLineKey: `${importTripKey(t)}|LAIN|${itemIndex}|${importText(item.label || "Misc. Expense")}`,
      });
    }
  }

  // ── Parse expenses section ──────────────────────────────────────────────
  if (expStartIdx !== -1) {
    const endIdx = expEndIdx === -1 ? rows.length : expEndIdx;
    // Fall back to legacy two-column behaviour if no truckColumns were detected
    const cols = truckColumns.length > 0
      ? truckColumns
      : [{ plate: truckPlate, labelCol: 0, amtCol: 1 }, { plate: truckPlate, labelCol: 3, amtCol: 4 }];
    for (let i = expStartIdx; i < endIdx; i++) {
      const row = rows[i];
      if (!row) continue;
      for (const { plate, labelCol, amtCol } of cols) {
        const label = str(row[labelCol]);
        const amt = num(row[amtCol]);
        if (!label) continue;
        const lu = label.toUpperCase();
        if (lu === "TOTAL" || lu === "KETERANGAN" || lu === "NOMINAL") continue;
        if (amt <= 0) continue;
        expenses.push({
          id: genId(),
          date: monthYear || new Date().toISOString().slice(0, 10),
          category: categorizeExpense(label),
          description: label,
          amount: amt,
          truck: plate,
          expenseType: "truck",
          source: "import",
          _fpKey: `EXP:${monthYear}|${plate}|${lu}|${amt}`,
        });
      }
    }
  }

  return { trips, expenses, truckPlate };
}

// Auto-categorize expenses based on the description keyword
function categorizeExpense(desc) {
  const u = desc.toUpperCase();
  if (u.includes("TOL") || u.includes("PORTAL") || u.includes("PARKIR")) return "Toll";
  if (u.includes("BBM") || u.includes("SOLAR") || u.includes("PERTAMAX")) return "Fuel";
  if (u.includes("SPART") || u.includes("SPARE")) return "Spare Parts";
  if (u.includes("DANDAN") || u.includes("REPAIR") || u.includes("PERBAIKAN")) return "Repair";
  if (u.includes("GARASI") || u.includes("GARAGE")) return "Garage";
  return "Other";
}



function planTopupChange(topups, cashEntries, id, changes) {
  const topup = topups.find((t) => t.id === id);
  const linked = topup?.kasId ? cashEntries.filter((c) => c.id === topup.kasId) : [];
  if (!topup || linked.length !== 1 || topups.some((t) => t.id !== id && t.kasId === topup.kasId)) {
    throw new Error("This top-up needs its cash entry linked before editing or deleting.");
  }
  const cash = linked[0];
  if (cash.type !== "out" || cash.date !== topup.date || Number(cash.amount) !== Number(topup.amount)) {
    throw new Error("The top-up and cash entry differ. Reconcile them before editing or deleting.");
  }
  if (changes === null) return {
    topups: topups.filter((t) => t.id !== id),
    cashEntries: cashEntries.filter((c) => c.id !== cash.id),
  };
  const amount = Number(changes.amount);
  if (!Number.isFinite(amount) || amount <= 0 || !/^\d{4}-\d{2}-\d{2}$/.test(changes.date || "")) {
    throw new Error("Enter a valid date and a positive top-up amount.");
  }
  return {
    topups: topups.map((t) => t.id === id ? { ...t, date: changes.date, amount, note: changes.note } : t),
    cashEntries: cashEntries.map((c) => c.id === cash.id ? { ...c, date: changes.date, amount, description: changes.description } : c),
  };
}

// ── XLSX download helper ──────────────────────────────────────────────────────
function downloadExcel(filename, sheetData) {
  // sheetData: { sheetName: [[row],[row],...] }
  const wb = XLSX.utils.book_new();
  for (const [name, rows] of Object.entries(sheetData)) {
    const ws = XLSX.utils.aoa_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, name);
  }
  XLSX.writeFile(wb, filename);
}



// ── Supabase persistence ──────────────────────────────────────────────────────
// All persistence goes through one revision-checked database transaction.
function createLedgerStorage(client) {
  let closed = false;
  let revision = null;
  let lastSaved = null;
  let queue = Promise.resolve();
  let failure = null;
  const serialize = (value) => JSON.stringify(value, (_key, v) => v && typeof v === "object" && !Array.isArray(v) ? Object.fromEntries(Object.keys(v).sort().map((key) => [key, v[key]])) : v);
  return {
    close() { closed = true; },
    async load() {
      if (closed) throw new Error("Session ended. Sign in again.");
      const { data, error } = await client.rpc("kinkin_load_ledger");
      if (error) throw new Error(error.message || "Unable to load the ledger");
      if (!data?.value || !Number.isSafeInteger(data.revision)) throw new Error("Ledger migration is unavailable or returned an invalid revision.");
      revision = data.revision;
      lastSaved = serialize(data.value);
      return data.value;
    },
    save(state) {
      const snapshot = serialize(state);
      const operation = queue.then(async () => {
        if (closed) throw new Error("Session ended. Sign in again.");
        if (failure) throw failure;
        if (revision === null) throw new Error("Load the ledger before saving.");
        if (snapshot === lastSaved) return;
        const { data, error } = await client.rpc("kinkin_save_ledger", { p_state: JSON.parse(snapshot), p_expected_revision: revision });
        if (error) throw new Error(error.code === "40001" ? "Another session changed the ledger. Export your unsaved work, then reload and reconcile it." : error.message || "Unable to save the ledger");
        if (!Number.isSafeInteger(data) || data !== revision + 1) throw new Error("Save outcome is uncertain. Export your unsaved work and reload before continuing.");
        revision = data;
        lastSaved = snapshot;
      }).catch((error) => { failure = error; throw error; });
      // A failure stops later queued writes; no blind retry after an ambiguous response.
      queue = operation.catch(() => {});
      return operation;
    },
  };
}
// ── CATEGORY COLORS ────────────────────────────────────────────────────────────
const CAT_COLOR = {
  // Truck / operational
  Fuel: "var(--orange)",
  Toll: "var(--blue)",
  Repair: "var(--negative)",
  "Spare Parts": "#8b5cf6",
  Garage: "var(--positive)",
  // Overhead
  Salary: "var(--pink)",
  "Office Rent": "#06b6d4",
  Utilities: "#14b8a6",
  Admin: "var(--purple)",
  Insurance: "#f43f5e",
  Marketing: "#fb923c",
  Other: "#6b7280",
};

// Chart-only palette; transaction tags and accounting categories are unchanged.
const EXPENSE_CHART_COLORS = {
  Salary: "var(--gold)",
  "Prepaid Spareparts - Non Operating": "#638ca8",
  Other: "#789783",
  Admin: "#a69acb",
  "Spare Parts": "#819fb5",
  Repair: "#ce8c7e",
  Garage: "#4cb39a",
  "Prepaid Garage - Non Operating": "#8b9aab",
  Toll: "#659bc8",
  Tax: "#a4aab5",
  Fuel: "#d6b46d",
  "Unallocated expense — detail pending": "#77869a",
  "Office Rent": "#9e8c75",
  Utilities: "#7fb9b0",
  Insurance: "#b88c9a",
  Marketing: "#b3a475",
  "Prepaid Others - Non Operating": "#9698b6",
};
function expenseChartShares(byCategory) {
  const entries = Object.entries(byCategory).sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]));
  const total = entries.reduce((sum, [, amount]) => sum + amount, 0);
  const valid = total > 0 && entries.every(([, amount]) => Number.isFinite(amount) && amount >= 0);
  let offset = 0;
  const rows = entries.map(([category, amount]) => {
    const pct = valid ? amount / total * 100 : 0;
    const row = { category, amount, pct, offset, color: EXPENSE_CHART_COLORS[category] || "#8795a8" };
    offset += pct;
    return row;
  });
  return { total, rows, valid };
}

function ExpenseBreakdownChart({ byCategory, title = "Expense Breakdown by Category", marginBottom = 0 }) {
  const { total, rows, valid } = expenseChartShares(byCategory);
  const largest = rows[0];
  const [selected,setSelected]=useState(null);
  const active=rows.find(row=>row.category===selected);
  const compactTotal = total >= 1000000000 ? `${(total / 1000000000).toFixed(2)}B` : total >= 1000000 ? `${(total / 1000000).toFixed(1)}M` : total >= 1000 ? `${(total / 1000).toFixed(1)}K` : String(total);
  return <section className="expense-chart-panel" style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 20, marginBottom, minWidth: 0, textAlign: "left" }}>
    <style>{`
      .expense-share-chart { display: grid; grid-template-columns: minmax(0,1fr); align-items: center; gap: 24px; }
      .expense-share-chart .share-overview { display: grid; justify-items: center; align-content: center; gap: 14px; min-width:0; }
      .expense-share-chart .share-list { min-width: 0; display: grid; gap: 12px; }
      .expense-share-chart .share-label { display: flex; align-items: baseline; justify-content: space-between; flex-wrap: wrap; gap: 3px 12px; font-size: 12px; line-height: 1.5; }
      .expense-share-chart .share-name { display: flex; align-items: baseline; gap: 7px; min-width: 0; overflow-wrap: anywhere; }
      .expense-share-chart .share-values { display: flex; gap: 8px; align-items: baseline; margin-left: auto; font-variant-numeric: tabular-nums; }
      .expense-share-chart .share-track { position: relative; height: 6px; border-radius: 4px; background: var(--track); overflow: hidden; }
      .expense-share-chart .share-track::after { content: ""; position: absolute; inset: 0; pointer-events: none; background: repeating-linear-gradient(to right, transparent 0, transparent calc(25% - 1px), var(--rule) calc(25% - 1px), var(--rule) 25%); }
      .expense-share-chart .share-axis { display: flex; justify-content: space-between; color: var(--muted); font-size: 10px; font-variant-numeric: tabular-nums; }
    `}</style>
    <h3 style={{ fontSize: 13, color: "var(--gold)", marginBottom: 6, letterSpacing: 0.7, textTransform: "none", fontWeight: 700 }}>{title}</h3>
    <p style={{ color: "var(--muted)", fontSize: 11, marginBottom: 18 }}>Share of recorded expense ledger rows · 0–100% scale. Includes any recorded cost mirrors or transfers; not a P&L total.</p>
    {!rows.length ? <p style={{ color: "var(--muted)", fontSize: 13 }}>No expenses for this period.</p> : <div className="expense-share-chart">
      <div className="share-overview">
        {valid && <svg role="img" aria-label={`Expense distribution, total ${fmt(total)}`} width="340" height="340" viewBox="0 0 200 200" style={{ maxWidth: "100%", flexShrink: 0 }}>
          <circle cx="100" cy="100" r="77" fill="none" stroke="var(--track)" strokeWidth="28" />
          {rows.filter((row) => row.pct > 0).map((row) => <circle key={row.category} cx="100" cy="100" r="77" fill="none" stroke={row.color} strokeWidth={active?.category===row.category?33:28} opacity={!active||active.category===row.category?1:.25} pathLength="100" strokeDasharray={`${row.pct} ${Math.max(0, 100 - row.pct)}`} strokeDashoffset={-row.offset} transform="rotate(-90 100 100)"><title>{row.category}: {fmt(row.amount)} ({row.pct.toFixed(1)}%)</title></circle>)}
          <text x="100" y="94" textAnchor="middle" fontSize="10" fill="var(--muted)" fontFamily="Source Sans 3">{active ? "Category Share" : "Total Expenses"}</text>
          <text x="100" y="115" textAnchor="middle" fontSize="21" fill="var(--ink)" fontWeight="600" fontFamily="Newsreader, Georgia, serif">{active ? active.pct.toFixed(1)+"%" : compactTotal}</text>
        </svg>}
        <div style={{ minWidth: 0, width:"100%", maxWidth:340, overflowWrap: "anywhere" }}>
          <div style={{ fontSize: 11, color: "var(--muted)" }}>Total Expenses</div>
          <div style={{ fontSize: 15, fontWeight: 700, color: "var(--ink)", margin: "3px 0 12px" }}>{fmt(total)}</div>
          {valid && <div style={{fontSize:12,marginBottom:10}}>Top 3: {rows.slice(0,3).reduce((n,r)=>n+r.pct,0).toFixed(1)}% of total</div>}
          {active && <div>{active.category}: {fmt(active.amount)}</div>}
          {valid && largest && <><div style={{ fontSize: 11, color: "var(--muted)" }}>Largest Category</div><div style={{ fontSize: 24, fontWeight: 700, color: "var(--gold-text)", lineHeight: 1.3 }}>{largest.pct.toFixed(1)}%</div><div style={{ fontSize: 12, color: "var(--ink)" }}>{largest.category}</div></>}
        </div>
      </div>
      <div className="share-list">
        {!valid && <p style={{ fontSize: 12, color: "var(--muted)" }}>Percentage chart unavailable for non-positive totals or negative categories.</p>}
        {valid && <div className="share-axis">{[0,25,50,75,100].map((tick) => <span key={tick}>{tick}%</span>)}</div>}
        {rows.map((row) => <div key={row.category} role="button" tabIndex={0} aria-pressed={active?.category===row.category} onClick={()=>setSelected(v=>v===row.category?null:row.category)} onKeyDown={e=>{if(e.key==="Enter"||e.key===" "){e.preventDefault();setSelected(v=>v===row.category?null:row.category);}}} style={{cursor:"pointer",padding:"5px 4px",borderRadius:4,background:active?.category===row.category?"var(--raised)":"transparent"}}>
          <div className="share-label">
            <span className="share-name"><span aria-hidden="true" style={{ display: "inline-block", width: 9, height: 9, borderRadius: 2, background: row.color, flexShrink: 0 }} /><span style={{ color: "var(--ink)" }}>{row.category}</span></span>
            <span className="share-values"><strong style={{ color: "var(--ink)", fontWeight: 600 }}>{fmt(row.amount)}</strong>{valid && <span style={{ color: "var(--muted)", minWidth: 42, textAlign: "right" }}>{row.pct.toFixed(1)}%</span>}</span>
          </div>
          {valid && <div className="share-track" style={{ marginTop: 5 }} role="img" aria-label={`${row.category}: ${row.pct.toFixed(1)}% of total expenses`}><div style={{ width: `${row.pct}%`, height: "100%", borderRadius: 4, background: row.color, transition: "width .4s" }} /></div>}
        </div>)}
      </div>
    </div>}
  </section>;
}

const TRUCK_CATEGORIES = ["Fuel", "Toll", "Repair", "Spare Parts", "Garage", "Other"];
const OVERHEAD_CATEGORIES = ["Salary", "Office Rent", "Utilities", "Admin", "Tax", "Insurance", "Marketing", "Prepaid Spareparts - Non Operating", "Prepaid Garage - Non Operating", "Prepaid Others - Non Operating", "Other"];

// ═══════════════════════════════════════════════════════════════════════════════
// MAIN APP
// ═══════════════════════════════════════════════════════════════════════════════
const TABS = [
  { key: "dashboard", label: "Dashboard",       short: "Dash" },
  { key: "trips",     label: "Trips",           short: "Trips" },
  { key: "expenses",  label: "Expenses",        short: "Costs" },
  { key: "kas",       label: "Cash",            short: "Cash" },
  { key: "petty",     label: "Petty Cash",      short: "Petty" },
  { key: "fleet",     label: "Fleet",           short: "Fleet" },
  { key: "reports",   label: "Reports",         short: "Report" },
  { key: "settings",  label: "Settings",        short: "Opts" },
];

function mobileNavigationGroups(tabs) {
  return { primary: tabs.filter(t=>["dashboard","trips","expenses","kas"].includes(t.key)), more:tabs.filter(t=>!["dashboard","trips","expenses","kas"].includes(t.key)) };
}
function MobileNavigation({tab,onSelect}) {
  const [open,setOpen]=useState(false);
  const {primary,more}=mobileNavigationGroups(TABS);
  const choose=key=>{setOpen(false);onSelect(key);};
  return <nav className="mobile-navigation" aria-label="Admin navigation">
    {open && <><button type="button" className="mobile-nav-backdrop" aria-label="Close more navigation" onClick={()=>setOpen(false)} /><div className="mobile-nav-menu" id="mobile-more-menu">{more.map(t=><button type="button" key={t.key} aria-current={tab===t.key?"page":undefined} onClick={()=>choose(t.key)}>{t.label}{tab===t.key?" ✓":""}</button>)}</div></>}
    <div className="mobile-nav-items">{primary.map(t=><button type="button" key={t.key} aria-current={tab===t.key?"page":undefined} onClick={()=>choose(t.key)}>{t.label}</button>)}<button type="button" aria-expanded={open} aria-controls={open?"mobile-more-menu":undefined} data-active={more.some(t=>t.key===tab)?"true":undefined} onClick={()=>setOpen(v=>!v)}>{more.find(t=>t.key===tab)?.short||"More"} <span aria-hidden="true">{open?"▾":"▴"}</span></button></div>
  </nav>;
}
function KinKinApp({ session, onSignOut, member }) {
  const storage = useRef(null);
  const [tab, setTab] = useState("dashboard");
  const isMobile = useIsMobile();
  const [trips, setTrips] = useState([]);
  const [expenses, setExpenses] = useState([]);
  const [kas, setKas] = useState([]);
  const [capital, setCapital] = useState([]);
  const [loans, setLoans] = useState([]);
  const [assets, setAssets] = useState([]);
  const [loanPayments, setLoanPayments] = useState([]);
  const [importLogs, setImportLogs] = useState([]);
  const [pettyHolders, setPettyHolders] = useState([]);
  const [pettyTopups, setPettyTopups] = useState([]);
  const [loanMonthOverrides, setLoanMonthOverrides] = useState({}); // { "YYYY-MM": ["loanId1", ...] }
  const [uploadModal, setUploadModal] = useState(null); // { file, fileName, monthYear }
  const [confirmModal, setConfirmModal] = useState(null); // { title, message, onConfirm }
  const [toast, setToast] = useState(null);
  const [importing, setImporting] = useState(false);
  const [appLoading, setAppLoading] = useState(true);
  const [deleteGuard, setDeleteGuard] = useState(null); // { message, onConfirm }
  const [deleteGuardCode, setDeleteGuardCode] = useState("");
  const [deleteGuardErr, setDeleteGuardErr] = useState(false);
  const [activityLog, setActivityLog] = useState([]);
  const [cashBackfillDone, setCashBackfillDone] = useState(false);
  const [storageError, setStorageError] = useState("");
  const [loadFailed, setLoadFailed] = useState(false);
  const [saveStatus, setSaveStatus] = useState("saved"); // "saved" | "saving" | "error"
  const [fabOpen, setFabOpen] = useState(false);
  const [fabMode, setFabMode] = useState(null); // "cash-in"|"cash-out"|"expense"|"trip"
  const [fabForm, setFabForm] = useState({});
  const globalFileRef = useRef(null);

  const _skipSave = useRef(true);

  useEffect(() => {
    const currentStorage = createLedgerStorage(supabase);
    storage.current = currentStorage;
    let active = true;
    currentStorage.load().then((saved) => {
      if (!active) return;
      if (saved) {
        setTrips(saved.trips ?? []);
        setExpenses(saved.expenses ?? []);
        setCapital(saved.capital ?? []);
        setLoans(saved.loans ?? []);
        setAssets(saved.assets ?? []);
        setLoanPayments(saved.loanPayments ?? []);
        setImportLogs(saved.importLogs ?? []);
        setPettyHolders(saved.pettyHolders ?? []);
        setPettyTopups(saved.pettyTopups ?? []);
        setLoanMonthOverrides(saved.loanMonthOverrides ?? {});
        setActivityLog(saved.activityLog ?? []);
        setCashBackfillDone(saved.cashBackfillDone ?? false);

        // One-time migration: create kas "out" entries for historical manually-added
        // truck and overhead expenses that were logged before the cash-deduction fix.
        const existingKas = saved.kas ?? [];
        const existingExpenses = saved.expenses ?? [];
        if (!saved.cashBackfillDone) {
          const manual = existingExpenses.filter(
            (e) => (e.expenseType === "truck" || e.expenseType === "overhead") && e.source !== "import"
          );
          const backfillEntries = manual.map((e) => ({
            id: genId(),
            date: e.date,
            description: e.expenseType === "truck"
              ? `Truck expense — ${e.truck || ""}${e.description ? ": " + e.description : ""}`
              : `Overhead — ${e.description}${e.vendor ? " (" + e.vendor + ")" : ""}`,
            amount: e.amount,
            type: "out",
          }));
          setKas([...existingKas, ...backfillEntries]);
          setCashBackfillDone(true);
          if (backfillEntries.length > 0) {
            setActivityLog((prev) => [
              { id: genId(), at: new Date().toISOString(), action: "migration", type: "cash", description: `Backfilled ${backfillEntries.length} kas entries for historical truck/overhead expenses` },
              ...prev,
            ]);
          }
        } else {
          setKas(existingKas);
        }
      }
      _skipSave.current = false;
      setAppLoading(false);
    }).catch((error) => {
      if (!active) return;
      setStorageError(error.message);
      setLoadFailed(true);
      setAppLoading(false);
    });
    return () => { active = false; currentStorage.close(); };
  }, []);

  // Auto-save whenever any data changes
  useEffect(() => {
    if (_skipSave.current) return;
    setSaveStatus("saving");
    storage.current.save({ trips, expenses, kas, capital, loans, assets, loanPayments, importLogs, pettyHolders, pettyTopups, activityLog, cashBackfillDone, loanMonthOverrides })
      .then(() => setSaveStatus("saved"))
      .catch((error) => { setSaveStatus("error"); setStorageError(error.message); });
  }, [trips, expenses, kas, capital, loans, assets, loanPayments, importLogs, pettyHolders, pettyTopups, activityLog, cashBackfillDone, loanMonthOverrides]);

  // Step 1: User picks a file — open modal asking for month/year
  const handleGlobalImport = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const now = new Date();
    const defaultMonthYear = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}`;
    setUploadModal({ file, fileName: file.name, monthYear: defaultMonthYear });
    e.target.value = "";
  };

  // Step 2: User confirms month/year — parse and preview
  const proceedWithUpload = async () => {
    if (!uploadModal) return;
    const { file, monthYear } = uploadModal;
    setImporting(true);
    setUploadModal((current) => ({ ...current, error: "" }));
    try {
      const data = await file.arrayBuffer();
      const fileName = file.name.toLowerCase();
      let allRows = [];
      let sheets = [];

      if (fileName.endsWith(".csv")) {
        const text = new TextDecoder().decode(data);
        allRows = parseCSV(text);
      } else {
        const wb = XLSX.read(data, { type: "array" });
        sheets = wb.SheetNames.map((name) => ({ name, rows: XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: "" }) }));
      }

      const monthDate = monthYear + "-01";
      const structured = parseStructuredImport(sheets, monthYear);
      if (!structured && sheets.length) allRows = selectMonthlyRows(sheets, monthYear);
      const result = structured || parseMonthlySheet(allRows, monthDate);
      const controls = readImportControls(sheets, monthYear);

      if (result.trips.length === 0 && result.expenses.length === 0) {
        showToast("No trips or expenses found in this file", "error");
        setImporting(false);
        setUploadModal(null);
        return;
      }

      for (const t of result.trips) {
        if (!t.date) t.date = monthDate;
      }

      let tripPlan, expensePlan;
      try { ({ tripPlan, expensePlan } = planMonthlyImport(trips, expenses, result)); }
      catch { tripPlan = result.trips.map((incoming) => ({ incoming, action: "review" })); expensePlan = result.expenses.map((incoming) => ({ incoming, action: "review" })); }
      setUploadModal({
        ...uploadModal, previewReady: true, controls, acknowledged: false, reason: "", error: "",
        parsed: {
          ...result,
          trips: tripPlan.map(({ incoming, before, action }) => ({ ...incoming, _isDuplicate: action === "skip", _importAction: action, _previousTotal: before?.total })),
          expenses: expensePlan.map(({ incoming, action }) => ({ ...incoming, usePettyCash: incoming.paidBy ? incoming.paidBy === "petty_cash" : true, _isDuplicate: action === "skip", _importAction: action })),
        },
      });
    } catch (err) {
      setUploadModal((current) => ({ ...current, error: err.message }));
      showToast("Import failed: " + err.message, "error");
    }
    setImporting(false);
  };

  const importReview = uploadModal?.previewReady ? buildImportReview({
    trips, expenses, pettyTopups, kas, pettyHolders, assets, parsed: uploadModal.parsed,
    month: uploadModal.monthYear, controls: uploadModal.controls, holderId: uploadModal.holderId,
    importLogs, reason: uploadModal.reason, acknowledged: uploadModal.acknowledged,
  }) : null;

  // Step 3: User confirms preview — actually commit + create log entry
  const confirmGlobalImport = () => {
    if (!uploadModal || !uploadModal.parsed) return;
    const { parsed, monthYear, fileName } = uploadModal;

    const review = buildImportReview({ trips, expenses, pettyTopups, kas, pettyHolders, assets, parsed, month: monthYear, controls: uploadModal.controls, holderId: uploadModal.holderId, importLogs, reason: uploadModal.reason, acknowledged: uploadModal.acknowledged });
    const summary = summarizeImportReview(review, parsed, uploadModal.controls);
    // A routine identical upload is a true no-op: no transaction, log or activity writes.
    // A workbook with cash controls can still intentionally record reconciliation.
    if (summary.nothingToSave) { setUploadModal(null); return; }
    if (!review.ready || !summary.complete) { showToast("Resolve the listed issues and confirm your review before saving.", "error"); return; }
    const plan = review.plan;
    const clean = ({ _isDuplicate, _importAction, _previousTotal, usePettyCash, ...value }) => {
      void _isDuplicate; void _importAction; void _previousTotal; void usePettyCash;
      return value;
    };
    const newTrips = plan.tripPlan.filter((p) => p.action === "add").map((p) => clean(p.incoming));
    const tripUpdates = plan.tripPlan.filter((p) => p.action === "update").map((p) => ({
      before: p.before, after: { ...p.before, ...clean(p.incoming), id: p.before.id },
    }));
    const expenseUpdates = plan.expensePlan.filter((p) => p.action === "update").map((p) => ({
      before: p.before, after: { ...p.before, ...clean(p.incoming), id: p.before.id },
    }));
    const newExpenses = plan.expensePlan.filter((p) => p.action === "add").map((p) => p.incoming);
    const skippedCount = plan.tripPlan.filter((p) => p.action === "skip").length;
    const skippedExpCount = plan.expensePlan.filter((p) => p.action === "skip").length;

    const taggedExpenses = newExpenses.map((e) => clean(e));

    const tripIds = newTrips.map((t) => t.id);
    const expenseIds = taggedExpenses.map((e) => e.id);

    setTrips([...trips.map((t) => tripUpdates.find((u) => u.before.id === t.id)?.after || t), ...newTrips]);
    setExpenses([...expenses.map((e) => expenseUpdates.find((u) => u.before.id === e.id)?.after || e), ...taggedExpenses]);

    // Imports classify expenses and reference existing payments; they never create cash movements.
    const kasIds = [];

    const log = {
      id: genId(),
      importedAt: new Date().toISOString(),
      reconciliation: { status: review.amounts ? "reconciled" : "not_reconciled", holderId: review.holderId, controls: uploadModal.controls, amounts: review.amounts, reason: uploadModal.reason || "", warnings: review.warnings, sourceFormat: parsed.structured ? "structured-v1" : "legacy", acknowledged: true },
      fileName,
      monthYear,
      truckPlate: parsed.truckPlate || "—",
      tripIds,
      expenseIds,
      tripUpdates,
      expenseUpdates,
      kasIds,
      summary: {
        tripCount: newTrips.length,
        updatedTripCount: tripUpdates.length,
        updatedExpenseCount: expenseUpdates.length,
        skippedDuplicates: skippedCount,
        expenseCount: newExpenses.length,
        skippedExpenses: skippedExpCount,
        totalRevenue: newTrips.reduce((s, t) => s + t.jual, 0),
        totalCosts: newTrips.reduce((s, t) => s + t.total, 0),
        totalExpenses: newExpenses.reduce((s, e) => s + (Number(e.amount) || 0), 0),
      },
    };
    setImportLogs([log, ...importLogs]);
    logActivity("import", "import", `Imported ${fileName} — ${newTrips.length} new trips, ${taggedExpenses.length} new expenses, ${tripUpdates.length} updated trips, ${expenseUpdates.length} updated expenses`);

    const parts = [];
    if (newTrips.length > 0)    parts.push(`${newTrips.length} trips`);
    if (newExpenses.length > 0) parts.push(`${newExpenses.length} expenses`);
    if (tripUpdates.length) parts.push(`${tripUpdates.length} trips updated`);
    if (expenseUpdates.length) parts.push(`${expenseUpdates.length} expenses updated`);
    const skips = [];
    if (skippedCount > 0)    skips.push(`${skippedCount} duplicate trips skipped`);
    if (skippedExpCount > 0) skips.push(`${skippedExpCount} duplicate expenses skipped`);
    const msg = summary.reconciliationOnly ? "Cash reconciliation saved. No transaction changes." : `✅ Imported: ${parts.join(" + ")}${skips.length ? ` (${skips.join(", ")})` : ""}`;
    showToast(msg);
    setUploadModal(null);
  };

  const cancelGlobalImport = () => {
    setUploadModal(null);
    showToast("Import cancelled", "error");
  };

  // Undo a specific import — delete all trips and expenses tied to that log
  const undoImport = (logId) => {
    const log = importLogs.find((l) => l.id === logId);
    if (!log) return;
    setConfirmModal({
      title: "Delete this import?",
      message: `Remove ${log.summary.tripCount} added trips and ${log.summary.expenseCount} added expenses, and restore ${(log.tripUpdates || []).length} trip and ${(log.expenseUpdates || []).length} expense corrections.`,
      details: `File: ${log.fileName}\nPeriod: ${log.monthYear}`,
      warning: "This cannot be undone.",
      onConfirm: () => {
        const tripUpdates = log.tripUpdates || [];
        const expenseUpdates = log.expenseUpdates || [];
        const changed = tripUpdates.some((u) => JSON.stringify(trips.find((t) => t.id === u.after.id)) !== JSON.stringify(u.after))
          || expenseUpdates.some((u) => JSON.stringify(expenses.find((e) => e.id === u.after.id)) !== JSON.stringify(u.after));
        if (changed) { showToast("Some corrected records changed after this import. Review them before undoing.", "error"); return; }
        setTrips(trips.filter((t) => !log.tripIds.includes(t.id)).map((t) => tripUpdates.find((u) => u.after.id === t.id)?.before || t));
        setExpenses(expenses.filter((e) => !log.expenseIds.includes(e.id)).map((e) => expenseUpdates.find((u) => u.after.id === e.id)?.before || e));
        if (log.kasIds?.length) setKas(kas.filter((k) => !log.kasIds.includes(k.id)));
        setImportLogs(importLogs.filter((l) => l.id !== logId));
        logActivity("undo", "import", `Undone import: ${log.fileName}`);
        showToast(`Removed import: ${log.fileName}`);
        setConfirmModal(null);
      },
    });
  };

  const showToast = (msg, type = "success") => {
    setToast({ msg, type });
    setTimeout(() => setToast(null), 3000);
  };

  const logActivity = (action, type, description) => {
    setActivityLog((prev) => [{ id: genId(), at: new Date().toISOString(), action, type, description }, ...prev]);
  };

  const resetAll = () => {
    setTrips([]); setExpenses([]); setKas([]); setCapital([]); setLoans([]);
    setAssets([]); setLoanPayments([]); setImportLogs([]); setPettyTopups([]);
    setActivityLog([]);
  };

  const guardedDelete = (message, onConfirm) => {
    setDeleteGuard({ message, onConfirm });
    setDeleteGuardCode("");
    setDeleteGuardErr(false);
  };

  // ── Aggregates ──────────────────────────────────────────────────────────────
  const totalRevenue = trips.reduce((s, t) => s + t.jual, 0);
  const totalExpenses = expenses.filter((e) => e.expenseType !== "driver").reduce((s, e) => s + (Number(e.amount) || 0), 0);
  const truckOpsExpenses = expenses.filter((e) => (e.expenseType || "truck") === "truck").reduce((s, e) => s + (Number(e.amount) || 0), 0);
  const overheadExpenses = expenses.filter((e) => e.expenseType === "overhead").reduce((s, e) => s + (Number(e.amount) || 0), 0);
  const tripCosts = trips.reduce((s, t) => s + t.total, 0);
  const grossProfit = totalRevenue - tripCosts;
  const netProfit = grossProfit - totalExpenses;
  const kasBalance = kas.reduce((s, k) => s + (k.type === "in" ? k.amount : -k.amount), 0);

  // Financing aggregates
  const totalCapitalInjected = capital.filter((c) => c.type === "capital").reduce((s, c) => s + (Number(c.amount) || 0), 0);
  const totalLoansReceived = capital.filter((c) => c.type === "loan").reduce((s, c) => s + (Number(c.amount) || 0), 0);
  const totalLoanPrincipalRemaining = loans.reduce((s, l) => {
    const paid = loanPayments.filter((p) => p.loanId === l.id).reduce((sum, p) => sum + p.amount, 0);
    return s + Math.max(0, l.principal - paid);
  }, 0);
  const totalLoanPaymentsMade = loanPayments.reduce((s, p) => s + (Number(p.amount) || 0), 0);
  const totalAssetsValue = assets.reduce((s, a) => s + (a.purchasePrice || 0), 0);

  const trucks = [...new Set([...trips.map((t) => t.nopol), ...expenses.map((e) => e.truck)])].filter(Boolean);

  if (loadFailed || storageError) return (
    <main style={{ padding: 32, color: "var(--ink)", background: "var(--page)", minHeight: "100vh" }}>
      <h2>{loadFailed ? "Ledger could not be loaded" : "Changes have not been saved"}</h2>
      <p role="alert" style={{ margin: "16px 0" }}>{storageError}</p>
      <p>Editing is paused to protect your records. {loadFailed ? "Check the connection and migration status, then reload." : "Download your unsaved work before reloading. Compare it with the latest ledger before making changes again."}</p>
      {!loadFailed && <button onClick={() => {
        const snapshot = { trips, expenses, kas, capital, loans, assets, loanPayments, importLogs, pettyHolders, pettyTopups, activityLog, cashBackfillDone, loanMonthOverrides };
        const url = URL.createObjectURL(new Blob([JSON.stringify(snapshot, null, 2)], { type: "application/json" }));
        const link = document.createElement("a"); link.href = url; link.download = `kinkin-unsaved-${Date.now()}.json`; link.click(); URL.revokeObjectURL(url);
      }}>Download unsaved work</button>}
      <button onClick={() => window.location.reload()}>Reload ledger</button>
    </main>
  );

  if (appLoading) return (
    <div style={{ minHeight: "100vh", background: "var(--page)", display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", gap: 20 }}>
      <img src="/logo-light.png" alt="Kin Kin Trukindo" style={{ height: 80, width: "auto", objectFit: "contain", opacity: 0.85 }} />
      <div style={{ width: 40, height: 40, border: "3px solid rgba(var(--ink-rgb),0.08)", borderTopColor: "var(--gold)", borderRadius: "50%", animation: "spin 0.8s linear infinite" }} />
      <style>{`@keyframes spin { to { transform: rotate(360deg); } }`}</style>
    </div>
  );

  return (
    <div style={{ fontFamily: "'Source Sans 3', system-ui, sans-serif", background: "var(--page)", minHeight: "100vh", color: "var(--ink)", width: "100%", overflowX: "hidden" }}>
      <style>{`
        * { box-sizing: border-box; margin: 0; padding: 0; }
        html, body { background: var(--page); color: var(--ink); overflow-x: hidden; width: 100%; }
        #root { width: 100%; }
        body, input, select, textarea, button, table { font-family: 'Source Sans 3', system-ui, sans-serif; }
        h1, h2, h3, h4 { font-family: 'Montserrat', sans-serif; font-weight: 700; }
        td, th { font-variant-numeric: tabular-nums; }
        ::-webkit-scrollbar { width: 4px; } ::-webkit-scrollbar-track { background: var(--page); } ::-webkit-scrollbar-thumb { background: var(--gold); }
        input, select, textarea { background: var(--input) !important; color: var(--ink) !important; border-color: rgba(var(--ink-rgb),0.12) !important; padding: 8px 12px; border-radius: 4px; font-family: inherit; font-size: 13px; width: 100%; outline: none; }
        input::placeholder { color: var(--faint) !important; }
        input:focus, select:focus { border-color: var(--gold) !important; }
        button { cursor: pointer; font-family: inherit; }
        .tag { display: inline-block; padding: 2px 8px; border-radius: 3px; font-size: 11px; font-weight: 500; }
      `}</style>

      {/* Hidden file input for global import */}
      <input ref={globalFileRef} type="file" accept=".xlsx,.xls,.csv" style={{ display: "none" }} onChange={handleGlobalImport} />

      {/* Header */}
      <div className="admin-header" style={{ background: "var(--nav)", borderBottom: "2px solid var(--gold)", padding: isMobile ? "0 12px" : "0 24px", display: "flex", alignItems: "center", gap: isMobile ? 8 : 16, height: 56 }}>
        <div className="admin-brand" style={{ display: "flex", alignItems: "center", gap: 10 }}>
          <img src="/logo-light.png" alt="KinKin Logo" style={{ height: 40, width: 40, objectFit: "contain" }} />
          {isMobile ? (
            <div style={{ fontFamily: "Montserrat, sans-serif", fontSize: 14, color: "var(--ink)", fontWeight: 800, letterSpacing: 0.5 }}>KIN KIN TRUKINDO</div>
          ) : (
            <div style={{ fontFamily: "Montserrat, sans-serif", color: "var(--ink)", letterSpacing: 0.5, lineHeight: 1.1, fontWeight: 800, whiteSpace: "nowrap" }}>
              <div style={{ fontSize: 14 }}>KIN KIN TRUKINDO</div>
              <div style={{ fontSize: 9, color: "var(--gold)", letterSpacing: 1.5, fontFamily: "'Source Sans 3', sans-serif", fontWeight: 500, marginTop: 2 }}>FREIGHT & LOGISTICS</div>
            </div>
          )}
          {/* Save status indicator */}
          <div style={{
            fontSize: 9, fontWeight: 700, letterSpacing: "0.8px", textTransform: "none",
            padding: "2px 8px", borderRadius: 20, marginLeft: 6,
            background: saveStatus === "saved" ? "rgba(52,211,153,0.15)" : saveStatus === "saving" ? "rgba(200,168,107,0.15)" : "rgba(248,113,113,0.15)",
            color: saveStatus === "saved" ? "var(--positive)" : saveStatus === "saving" ? "var(--gold)" : "var(--negative)",
            border: `1px solid ${saveStatus === "saved" ? "rgba(52,211,153,0.3)" : saveStatus === "saving" ? "rgba(200,168,107,0.3)" : "rgba(248,113,113,0.3)"}`,
          }}>
            {saveStatus === "saved" ? "Saved" : saveStatus === "saving" ? "Saving..." : "Save failed"}
          </div>
        </div>
        {!isMobile && (
          <>
            <div style={{ flex: 1 }} />
            {TABS.map((t) => (
              <button key={t.key} onClick={() => setTab(t.key)} style={{
                background: tab === t.key ? "rgba(200,168,107,0.12)" : "transparent",
                color: tab === t.key ? "var(--ink)" : "var(--muted)",
                border: "none",
                borderBottom: tab === t.key ? "2px solid var(--gold)" : "2px solid transparent",
                padding: "6px 14px", fontSize: 12, fontWeight: tab === t.key ? 600 : 500,
                transition: "all .15s", height: 56, borderRadius: 0,
              }}>
                {t.label}
              </button>
            ))}
          </>
        )}
        <div style={{ flex: 1 }} />
      </div>

      {/* Mobile bottom navigation */}
      {isMobile && <MobileNavigation tab={tab} onSelect={setTab} />}

      {/* Toast */}
      {toast && (
        <div className="admin-toast" role="status" style={{ position: "fixed", top: 70, right: 24, background: toast.type === "success" ? "var(--panel)" : "var(--panel)", border: `1px solid ${toast.type === "success" ? "var(--positive)" : "var(--negative)"}`, color: toast.type === "success" ? "var(--positive)" : "var(--negative)", padding: "10px 18px", borderRadius: 6, zIndex: 999, fontSize: 13, boxShadow: "0 4px 12px rgba(0,0,0,0.5)" }}>
          {toast.msg}
        </div>
      )}

      {/* Spreadsheet import: upload, review actual changes, confirm */}
      {uploadModal && (() => {
        const preview = uploadModal.previewReady && importReview;
        const parsed = uploadModal.parsed;
        const summary = preview ? summarizeImportReview(importReview, parsed, uploadModal.controls) : null;
        const plan = preview ? importReview.plan : null;
        const noOp = summary?.nothingToSave;
        const actionNames = { add: "New", update: "Updated", skip: "Unchanged", review: "Needs review" };
        const actionColors = { add: "var(--positive)", update: "#f6d28a", skip: "var(--muted)", review: "var(--negative)" };
        const signed = (n) => (n > 0 ? "+" : "") + fmt(n);
        const tripRows = preview ? parsed.trips.map((incoming, i) => ({ ...(plan.tripPlan[i] || { incoming, action: "review" }), i })) : [];
        const expenseRows = preview ? parsed.expenses.map((incoming, i) => ({ ...(plan.expensePlan[i] || { incoming, action: "review" }), i })) : [];
        const changeTrips = tripRows.filter((p) => p.action !== "skip");
        const changeExpenses = expenseRows.filter((p) => p.action !== "skip");
        const sameTrips = tripRows.filter((p) => p.action === "skip");
        const sameExpenses = expenseRows.filter((p) => p.action === "skip");
        const editExpense = (i, patch) => setUploadModal((prev) => ({ ...prev, acknowledged: false, parsed: { ...prev.parsed, expenses: prev.parsed.expenses.map((x, j) => j === i ? { ...x, ...patch } : x) } }));
        const badge = (action) => <span className="imp-badge" style={{ color: actionColors[action] }}>{actionNames[action]}</span>;
        const field = (p, key, label, format = (v) => v || "—") => <div><span className="imp-muted">{label}: </span>{p.action === "update" && p.before?.[key] !== p.incoming[key] && <><span className="imp-old">{format(p.before?.[key])}</span>{" → "}</>}{format(p.incoming[key])}</div>;
        const renderTrips = (rows) => <div className="imp-records">{rows.map((p) => <article key={p.i} className="imp-record">
          <div className="imp-row"><strong>{p.incoming.destination || "Trip"} · {p.incoming.contNo || p.incoming.invNo || "No reference"}</strong>{badge(p.action)}</div>
          <div className="imp-fields">{field(p, "date", "Date")}{field(p, "nopol", "Truck")}{field(p, "invNo", "Invoice")}{field(p, "contNo", "Container")}{field(p, "destination", "Destination")}{field(p, "jual", "Invoiced", fmt)}{field(p, "total", "Trip cost", fmt)}{field(p, "profit", "Trip profit", fmt)}</div>
          {p.action === "update" && <div className="imp-muted">Source corrections replace the matching trip; its record ID stays the same.</div>}
        </article>)}</div>;
        const renderExpenses = (rows) => <div className="imp-records">{rows.map((p) => {
          const e = parsed.expenses[p.i];
          const paidBy = e.paidBy || (e.usePettyCash === false ? "main_cash" : "petty_cash");
          return <article key={p.i} className="imp-record">
            <div className="imp-row"><strong>{p.incoming.description || "Expense"}</strong>{badge(p.action)}</div>
            <div className="imp-fields">{field(p, "date", "Date")}{field(p, "truck", "Truck")}{field(p, "category", "Category")}{field(p, "amount", "Amount", fmt)}{p.action === "update" && p.before?.paidBy !== p.incoming.paidBy && field(p, "paidBy", "Payment source")}</div>
            <label className="imp-label">Paid from<select aria-label={`Payment source ${p.i + 1}`} disabled={parsed.structured} value={paidBy} onChange={(ev) => editExpense(p.i, { paidBy: ev.target.value, holderId: "", cashEntryId: "" })}>
              <option value="petty_cash">Petty cash</option><option value="main_cash">Main cash</option><option value="personal_advance">Personal advance</option>
            </select></label>
            {paidBy === "main_cash" && <label className="imp-label">Existing cash payment ID<input aria-label={`Cash entry ID ${p.i + 1}`} placeholder="Matching cash-out entry ID" disabled={parsed.structured} value={e.cashEntryId || ""} onChange={(ev) => editExpense(p.i, { cashEntryId: ev.target.value })} /></label>}
          </article>;
        })}</div>;
        return <div className="mobile-overlay" style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,.78)", zIndex: 1000, display: "grid", placeItems: "center", padding: 12 }}>
          <section className="import-dialog" role="dialog" aria-modal="true" aria-labelledby="import-title">
            <style>{`
              .import-dialog { width: 100%; max-width: 720px; max-height: 94vh; max-height: 94dvh; display: flex; flex-direction: column; overflow: hidden; border: 1px solid color-mix(in srgb, var(--gold) 33%, transparent); border-radius: 14px; background: var(--panel); color: var(--ink); text-align: left; font-size: 13px; line-height: 1.5; box-shadow: 0 20px 70px #0008; }
              .import-dialog h2, .import-dialog h3, .import-dialog h4 { color: var(--ink); margin: 0; line-height: 1.35; }
              .import-dialog h2 { font-size: 19px; } .import-dialog h3 { font-size: 15px; } .import-dialog h4 { font-size: 13px; }
              .import-dialog .imp-header { padding: 18px 20px 14px; border-bottom: 1px solid var(--rule); }
              .import-dialog .imp-body { overflow-y: auto; min-height: 0; padding: 18px 20px; display: grid; gap: 14px; }
              .import-dialog .imp-footer { display: flex; flex-wrap: wrap; gap: 8px; justify-content: flex-end; padding: 14px 20px; border-top: 1px solid var(--rule); background: var(--panel); }
              .import-dialog .imp-row { display: flex; align-items: center; justify-content: space-between; gap: 8px; flex-wrap: wrap; }
              .import-dialog .imp-muted { color: var(--muted); font-size: 12px; }
              .import-dialog .imp-steps { display: flex; flex-wrap: wrap; gap: 6px 14px; margin-top: 12px; color: var(--muted); font-size: 11px; }
              .import-dialog .imp-steps strong { color: var(--gold-text); }
              .import-dialog .imp-card { padding: 14px; border: 1px solid var(--rule); border-radius: 9px; background: var(--raised); display: grid; gap: 10px; min-width: 0; }
              .import-dialog .imp-metrics { display: grid; grid-template-columns: repeat(3,minmax(0,1fr)); gap: 8px; }
              .import-dialog .imp-metric { background: var(--page); padding: 10px; border: 1px solid var(--rule); border-radius: 8px; min-width: 0; overflow-wrap: anywhere; }
              .import-dialog .imp-metric strong { display: block; font-size: 23px; line-height: 1.2; margin-top: 4px; font-variant-numeric: tabular-nums; }
              .import-dialog .imp-records { max-height: 340px; overflow: auto; display: grid; gap: 8px; margin-top: 10px; }
              .import-dialog .imp-record { padding: 12px; border: 1px solid var(--rule); background: var(--page); border-radius: 7px; display: grid; gap: 8px; overflow-wrap: anywhere; }
              .import-dialog .imp-fields { display: grid; grid-template-columns: repeat(auto-fit,minmax(min(100%,180px),1fr)); gap: 5px 12px; font-size: 12px; }
              .import-dialog .imp-old { color: var(--muted); text-decoration: line-through; }
              .import-dialog .imp-badge { font-size: 11px; font-weight: 700; border: 1px solid currentColor; padding: 2px 7px; border-radius: 4px; white-space: nowrap; }
              .import-dialog summary { cursor: pointer; font-size: 13px; font-weight: 600; color: var(--ink); overflow-wrap: anywhere; }
              .import-dialog .imp-label { display: grid; gap: 5px; font-size: 12px; font-weight: 600; }
              .import-dialog .imp-label :is(input,select,textarea) { min-height: 40px; width: 100%; box-sizing: border-box; }
              .import-dialog .imp-label textarea { min-height: 74px; resize: vertical; }
              .import-dialog .imp-check { display: flex; align-items: flex-start; gap: 10px; font-size: 13px; }
              .import-dialog .imp-check input { flex: 0 0 auto; width: 16px; height: 16px; margin-top: 2px; accent-color: var(--gold); }
              .import-dialog .imp-button { border: 1px solid var(--rule); background: transparent; color: var(--ink); padding: 10px 15px; border-radius: 7px; min-height: 42px; font-weight: 600; font-size: 13px; }
              .import-dialog .imp-primary { background: var(--gold); color: var(--on-accent); border-color: var(--gold); }
              .import-dialog .imp-button:disabled { opacity: .45; cursor: not-allowed; }
              .import-dialog :is(button,input,select,textarea,summary):focus-visible { outline: 2px solid var(--gold-text); outline-offset: 2px; }
              .import-dialog .imp-table { width: 100%; min-width: 430px; border-collapse: collapse; font-size: 12px; }
              .import-dialog .imp-table th, .import-dialog .imp-table td { text-align: right; padding: 7px; border-bottom: 1px solid var(--rule); white-space: nowrap; }
              .import-dialog .imp-table th:first-child, .import-dialog .imp-table td:first-child { text-align: left; }
              @media(max-width: 480px) { .import-dialog .imp-header,.import-dialog .imp-body,.import-dialog .imp-footer { padding: 14px; } .import-dialog .imp-metric { padding: 8px; } .import-dialog .imp-metric strong { font-size: 20px; } .import-dialog .imp-footer .imp-primary { flex: 1 1 100%; } }
            `}</style>
            <header className="imp-header">
              <div className="imp-row"><h2 id="import-title">Import Spreadsheet</h2><button type="button" className="imp-button" aria-label="Close import" disabled={importing} onClick={() => setUploadModal(null)}>✕</button></div>
              <div className="imp-muted" style={{ overflowWrap: "anywhere", marginTop: 5 }}>{uploadModal.fileName}{preview ? ` · ${uploadModal.monthYear}` : ""}</div>
              <div className="imp-steps"><span>{preview ? "✓ Upload" : <strong>1. Upload</strong>}</span><span>{preview ? <strong>2. Review changes</strong> : "2. Review changes"}</span><span>3. Save</span></div>
            </header>
            <div className="imp-body">
              {uploadModal.error && <div className="imp-card" role="alert" style={{ color: "var(--negative)" }}>{uploadModal.error}</div>}
              {!preview ? <div className="imp-card">
                <h3>Which month is this report for?</h3>
                <label className="imp-label">Accounting month<input type="month" value={uploadModal.monthYear} disabled={importing} onChange={(e) => setUploadModal({ ...uploadModal, monthYear: e.target.value })} /></label>
                <p className="imp-muted">We'll compare the spreadsheet with existing trips and expenses for the selected period. Nothing is saved until you confirm.</p>
              </div> : <>
                <div className="imp-card" style={noOp ? { borderColor: "color-mix(in srgb, var(--positive) 40%, transparent)", background: "var(--green-panel)" } : {}}>
                  <h3 style={{ color: noOp ? "var(--positive)" : "var(--ink)" }}>{noOp ? "✓ You're already up to date" : summary.reconciliationOnly ? "No transaction changes" : !summary.complete ? "Some records need review" : summary.changes ? "Review the changes" : "No changes detected — review required"}</h3>
                  <p>{noOp ? `All ${summary.unchanged} records match your database. Nothing needs to be saved.` : summary.reconciliationOnly ? "The transactions match. You can still review and save the workbook's cash reconciliation." : !summary.complete ? "Resolve the issues below before the comparison can be completed." : "Only new and updated transactions will be saved. Existing records not in this file will be retained."}</p>
                  <div className="imp-metrics">{[["New", summary.added, "var(--positive)"], ["Updated", summary.updated, "#f6d28a"], ["Unchanged", summary.unchanged, "var(--muted)"]].map(([label, count, color]) => <div key={label} className="imp-metric"><span className="imp-muted">{label}</span><strong style={{ color }}>{summary.complete ? count : "—"}</strong></div>)}</div>
                  <div className="imp-muted">{parsed.trips.length} trips · {parsed.expenses.length} expenses checked</div>
                </div>
                {summary.complete && <div className="imp-card">
                  <h3>Impact of this upload</h3>
                  <div className="imp-row"><span>Invoiced revenue change</span><strong>{signed(summary.revenueDelta)}</strong></div>
                  <div className="imp-row"><span>Trip cost change</span><strong>{signed(summary.tripCostDelta)}</strong></div>
                  <div className="imp-row"><span>Expense records change</span><strong>{signed(summary.expenseDelta)}</strong></div>
                  {!noOp && <p className="imp-muted">Net differences from existing records, not spreadsheet totals. Trip costs may also appear in expense records; do not add these figures together.</p>}
                  <details><summary className="imp-muted">View original spreadsheet totals</summary><div className="imp-fields" style={{ marginTop: 8 }}><div>Invoiced: {fmt(parsed.trips.reduce((sum,t) => sum + Number(t.jual || 0),0))}</div><div>Expenses: {fmt(parsed.expenses.reduce((sum,e) => sum + Number(e.amount || 0),0))}</div></div></details>
                </div>}
                {!noOp && importReview.errors.length > 0 && <section className="imp-card" role="alert" style={{ borderColor: "color-mix(in srgb, var(--negative) 40%, transparent)" }}><h3 style={{ color: "var(--negative)" }}>Resolve before saving ({importReview.errors.length})</h3>{importReview.errors.map((message) => <p key={message} style={{ color: "var(--negative)" }}>• {message}</p>)}</section>}
                {changeTrips.length > 0 && <details className="imp-card" open><summary>Trips to review ({changeTrips.length})</summary><p className="imp-muted">Correct transaction values in the source spreadsheet, then upload again.</p>{renderTrips(changeTrips)}</details>}
                {changeExpenses.length > 0 && <details className="imp-card" open><summary>Expenses to review ({changeExpenses.length})</summary><p className="imp-muted">{parsed.structured ? "Payment sources are defined in the workbook." : "Check who paid each expense. Legacy expenses default to petty cash."} No cash transfers are created by importing.</p>{renderExpenses(changeExpenses)}</details>}
                {(sameTrips.length > 0 || sameExpenses.length > 0) && <details className="imp-card"><summary>Unchanged records ({sameTrips.length + sameExpenses.length})</summary><p className="imp-muted">These records will be skipped unless you change a payment classification.</p>{sameTrips.length > 0 && <details><summary>Trips ({sameTrips.length})</summary>{renderTrips(sameTrips)}</details>}{sameExpenses.length > 0 && <details><summary>Expenses ({sameExpenses.length})</summary>{renderExpenses(sameExpenses)}</details>}</details>}
                {!noOp && <section className="imp-card" aria-label="Payment and reconciliation">
                  <h3>{uploadModal.controls ? "Cash reconciliation" : "Payment sources"}</h3>
                  <p className="imp-muted">{uploadModal.controls ? `Workbook control: ${uploadModal.controls.sourceRef} · through ${uploadModal.controls.through}` : "This upload does not reconcile cash balances. Reconcile them separately with your Kas sheet."}</p>
                  <label className="imp-label">Petty-cash holder<select aria-label="Reconciliation holder" value={importReview.holderId} onChange={(ev) => setUploadModal({ ...uploadModal, holderId: ev.target.value, acknowledged: false })}><option value="">Select holder</option>{pettyHolders.filter((h) => h.active).map((h) => <option key={h.id} value={h.id}>{h.name}</option>)}</select></label>
                  {importReview.amounts && <div style={{ overflowX: "auto" }}><table className="imp-table"><thead><tr><th>Control</th><th>Sheet</th><th>After import</th><th>Difference</th></tr></thead><tbody>{[["Opening", "opening", "priorOpening"], ["Transfers", "transfers", "actualTransfers"], ["Spending", "spending", "afterSpending"], ["Closing", "closing", "afterClosing"]].map(([label, source, after]) => <tr key={label}><td>{label}</td><td>{fmt(importReview.amounts[source])}</td><td>{fmt(importReview.amounts[after])}</td><td>{fmt(importReview.amounts[after] - importReview.amounts[source])}</td></tr>)}</tbody></table></div>}
                  {importReview.warnings.length > 0 && <div style={{ display: "grid", gap: 6 }}><h4 style={{ color: "#f6d28a" }}>Review warnings</h4>{importReview.warnings.map((message) => <p key={message} style={{ color: "#f6d28a" }}>• {message}</p>)}<label className="imp-label">Review / correction reason (at least 10 characters)<textarea aria-label="Review reason" value={uploadModal.reason || ""} onChange={(ev) => setUploadModal({ ...uploadModal, reason: ev.target.value, acknowledged: false })} /></label></div>}
                  <label className="imp-check"><input type="checkbox" checked={!!uploadModal.acknowledged} onChange={(ev) => setUploadModal({ ...uploadModal, acknowledged: ev.target.checked })} /><span>{uploadModal.controls ? "I checked the source, payment classifications and reconciliation totals." : "I reviewed the changes and payment sources."}</span></label>
                  <p className="imp-muted">Saved imports can be reviewed in Settings → Import History.</p>
                </section>}
              </>}
            </div>
            <footer className="imp-footer">
              {!preview ? <><button className="imp-button" disabled={importing} onClick={cancelGlobalImport}>Cancel</button><button className="imp-button imp-primary" disabled={importing || !uploadModal.monthYear} onClick={proceedWithUpload}>{importing ? "Checking spreadsheet…" : "Review changes"}</button></> : noOp ? <button className="imp-button imp-primary" onClick={() => setUploadModal(null)}>Done</button> : <>
                <button className="imp-button" onClick={() => setUploadModal({ ...uploadModal, previewReady: false, parsed: null, error: "" })}>Back</button>
                <button className="imp-button" onClick={cancelGlobalImport}>Cancel</button>
                <button className="imp-button imp-primary" disabled={!importReview.ready || !summary.complete} onClick={confirmGlobalImport}>{summary.reconciliationOnly ? "Save reconciliation" : summary.complete && summary.changes > 0 ? `Save ${summary.changes} change${summary.changes === 1 ? "" : "s"}` : "Save import"}</button>
              </>}
            </footer>
          </section>
        </div>;
      })()}

      {/* Confirmation Modal — replaces window.confirm */}
      {confirmModal && (
        <div className="mobile-overlay" style={{ position: "fixed", top: 0, left: 0, right: 0, bottom: 0, background: "rgba(0,0,0,0.75)", zIndex: 1100, display: "flex", alignItems: "center", justifyContent: "center", padding: 20 }}>
          <div style={{ background: "var(--panel)", border: "1px solid rgba(248,113,113,0.4)", borderRadius: 10, padding: 24, maxWidth: 480, width: "100%", boxShadow: "0 8px 32px rgba(0,0,0,0.2)" }}>
            <h3 style={{ fontFamily: "'Newsreader', Georgia, serif", fontSize: 18, color: "var(--negative)", fontWeight: 700, marginBottom: 12 }}>
              {confirmModal.title}
            </h3>
            <p style={{ fontSize: 13, color: "var(--muted)", marginBottom: 14, lineHeight: 1.5 }}>
              {confirmModal.message}
            </p>
            {confirmModal.details && (
              <div style={{ background: "var(--page)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 4, padding: 12, marginBottom: 14, fontSize: 12, color: "var(--muted)", whiteSpace: "pre-line", fontFamily: "monospace" }}>
                {confirmModal.details}
              </div>
            )}
            {confirmModal.warning && (
              <div style={{ color: "var(--negative)", fontSize: 12, fontWeight: 600, marginBottom: 16 }}>
                {confirmModal.warning}
              </div>
            )}
            <div style={{ display: "flex", gap: 10, justifyContent: "flex-end" }}>
              <button onClick={() => setConfirmModal(null)} style={{ background: "transparent", color: "var(--muted)", border: "1px solid rgba(var(--ink-rgb),0.08)", padding: "10px 20px", borderRadius: 4, fontSize: 12, cursor: "pointer" }}>
                Cancel
              </button>
              <button onClick={confirmModal.onConfirm} style={{ background: "var(--negative)", color: "var(--on-solid)", border: "none", padding: "10px 24px", borderRadius: 4, fontWeight: 700, fontSize: 13, cursor: "pointer" }}>
                Yes, Delete
              </button>
            </div>
          </div>
        </div>
      )}

      

      {deleteGuard && (
        <div className="mobile-overlay" style={{ position:"fixed",top:0,left:0,right:0,bottom:0,background:"rgba(0,0,0,0.8)",zIndex:1200,display:"flex",alignItems:"center",justifyContent:"center",padding:20 }}>
          <div style={{ background:"var(--panel)",border:"1px solid rgba(248,113,113,0.4)",borderRadius:10,padding:24,maxWidth:400,width:"100%",boxShadow:"0 8px 32px rgba(0,0,0,0.25)" }}>
            <h3 style={{ fontFamily:"'Newsreader',Georgia,serif",fontSize:16,color:"var(--negative)",fontWeight:700,marginBottom:10 }}>⚠ Confirm Deletion</h3>
            <p style={{ fontSize:13,color:"var(--muted)",marginBottom:16,lineHeight:1.5 }}>{deleteGuard.message}</p>
            <p style={{ fontSize:12,color:"var(--faint)",marginBottom:8 }}>Type DELETE to proceed:</p>
            <input
              type="text" value={deleteGuardCode} autoFocus
              onChange={(e) => { setDeleteGuardCode(e.target.value); setDeleteGuardErr(false); }}
              onKeyDown={(e) => { if (e.key === "Enter") {
                if (deleteGuardCode === "DELETE") { deleteGuard.onConfirm(); setDeleteGuard(null); }
                else setDeleteGuardErr(true);
              }}}
              style={{ width:"100%",padding:"8px 10px",border:`1px solid ${deleteGuardErr?"var(--negative)":"rgba(var(--ink-rgb),0.08)"}`,borderRadius:4,fontSize:13,outline:"none",boxSizing:"border-box",marginBottom:deleteGuardErr?4:14 }}
              placeholder="Type DELETE"
            />
            {deleteGuardErr && <p style={{ color:"var(--negative)",fontSize:11,marginBottom:10 }}>Type DELETE exactly.</p>}
            <div style={{ display:"flex",gap:10,justifyContent:"flex-end" }}>
              <button onClick={() => setDeleteGuard(null)} style={{ background:"transparent",color:"var(--muted)",border:"1px solid rgba(var(--ink-rgb),0.08)",padding:"9px 18px",borderRadius:4,fontSize:12,cursor:"pointer" }}>Cancel</button>
              <button onClick={() => {
                if (deleteGuardCode === "DELETE") { deleteGuard.onConfirm(); setDeleteGuard(null); }
                else setDeleteGuardErr(true);
              }} style={{ background:"var(--negative)",color:"#fff",border:"none",padding:"9px 20px",borderRadius:4,fontWeight:700,fontSize:13,cursor:"pointer" }}>Delete</button>
            </div>
          </div>
        </div>
      )}

      <div className="workspace" style={{ padding: isMobile ? "16px 12px" : 24, paddingBottom: isMobile ? "calc(80px + env(safe-area-inset-bottom))" : 24 }}>
        <div className="account-toolbar" style={{ display: "flex", gap: 16, alignItems: "center", justifyContent: "flex-end", flexWrap: "wrap", marginBottom: 16 }}><AppearanceControl /><span className="account-email" style={{ fontSize: 12 }}>{session.user.email}</span><button disabled={saveStatus === "saving"} onClick={async () => { storage.current?.close(); await onSignOut(); }} style={{ cursor: "pointer", padding: "8px 12px" }}>Sign Out</button><CustomerWebsiteLink /></div>
        {tab === "dashboard" && <Dashboard trips={trips} expenses={expenses} kas={kas} trucks={trucks} totalRevenue={totalRevenue} totalExpenses={totalExpenses} truckOpsExpenses={truckOpsExpenses} overheadExpenses={overheadExpenses} tripCosts={tripCosts} grossProfit={grossProfit} netProfit={netProfit} kasBalance={kasBalance} totalCapitalInjected={totalCapitalInjected} totalLoanPrincipalRemaining={totalLoanPrincipalRemaining} totalAssetsValue={totalAssetsValue} loans={loans} loanPayments={loanPayments} assets={assets} loanMonthOverrides={loanMonthOverrides} setLoanMonthOverrides={setLoanMonthOverrides} globalFileRef={globalFileRef} importing={importing} />}
        {tab === "trips" && <Trips trips={trips} setTrips={setTrips} showToast={showToast} guardedDelete={guardedDelete} logActivity={logActivity} />}
        {tab === "expenses" && <Expenses expenses={expenses} setExpenses={setExpenses} trucks={trucks} pettyHolders={pettyHolders} setPettyTopups={setPettyTopups} pettyTopups={pettyTopups} setKas={setKas} kas={kas} showToast={showToast} guardedDelete={guardedDelete} logActivity={logActivity} />}
        {tab === "kas" && <Kas kas={kas} setKas={setKas} showToast={showToast} kasBalance={kasBalance} guardedDelete={guardedDelete} logActivity={logActivity} />}
        {tab === "petty" && <PettyCash pettyHolders={pettyHolders} setPettyHolders={setPettyHolders} pettyTopups={pettyTopups} setPettyTopups={setPettyTopups} expenses={expenses} setExpenses={setExpenses} kas={kas} setKas={setKas} showToast={showToast} confirmModal={confirmModal} setConfirmModal={setConfirmModal} guardedDelete={guardedDelete} logActivity={logActivity} />}
        {tab === "fleet" && <Fleet loans={loans} setLoans={setLoans} assets={assets} setAssets={setAssets} loanPayments={loanPayments} setLoanPayments={setLoanPayments} capital={capital} setCapital={setCapital} totalCapitalInjected={totalCapitalInjected} kas={kas} setKas={setKas} showToast={showToast} confirmModal={confirmModal} setConfirmModal={setConfirmModal} guardedDelete={guardedDelete} logActivity={logActivity} />}
        {tab === "reports" && <Reports trips={trips} expenses={expenses} kas={kas} capital={capital} loans={loans} assets={assets} loanPayments={loanPayments} grossProfit={grossProfit} netProfit={netProfit} totalRevenue={totalRevenue} totalExpenses={totalExpenses} truckOpsExpenses={truckOpsExpenses} overheadExpenses={overheadExpenses} tripCosts={tripCosts} totalCapitalInjected={totalCapitalInjected} totalLoanPrincipalRemaining={totalLoanPrincipalRemaining} totalLoanPaymentsMade={totalLoanPaymentsMade} totalAssetsValue={totalAssetsValue} />}
        {tab === "settings" && <Settings isOwner={member?.role === "owner"} activityLog={activityLog} kas={kas} expenses={expenses} trips={trips} pettyHolders={pettyHolders} pettyTopups={pettyTopups} loans={loans} loanPayments={loanPayments} kasBalance={kasBalance} showToast={showToast} importLogs={importLogs} undoImport={undoImport} resetAll={resetAll} />}
      </div>

      {/* ── GLOBAL FAB ── */}
      {!uploadModal && (
        <div className={"admin-fab"+(fabOpen&&fabMode?" fab-form-open":"")} style={{ position:"fixed", bottom:isMobile?80:24, right:20, zIndex:900, display:"flex", flexDirection:"column-reverse", alignItems:"flex-end", gap:10 }}>
          {fabOpen && !fabMode && (
            <div style={{ background:"var(--panel)", border:"1px solid rgba(var(--ink-rgb),0.1)", borderRadius:10, padding:8, boxShadow:"0 8px 24px rgba(0,0,0,0.4)", marginBottom:6 }}>
              {[
                { key:"cash-in",  label:"Cash In",   color:"var(--positive)" },
                { key:"cash-out", label:"Cash Out",  color:"var(--negative)" },
                { key:"expense",  label:"Expense",   color:"var(--gold)" },
                { key:"trip",     label:"New Trip",  color:"var(--blue)" },
              ].map(a => (
                <button type="button" key={a.key} onClick={() => { setFabMode(a.key); setFabForm({ date: today(), amount: "", description: "", truck: localStorage.getItem("kkLastPlate")||"", type: a.key==="cash-in"?"in":"out" }); }}
                  style={{ display:"flex", alignItems:"center", gap:10, padding:"8px 14px", borderRadius:6, cursor:"pointer", fontSize:12, fontWeight:600, color:"var(--ink)",background:"transparent",border:0,width:"100%",textAlign:"left" }}
                  onMouseEnter={e => e.currentTarget.style.background="rgba(var(--ink-rgb),0.05)"}
                  onMouseLeave={e => e.currentTarget.style.background="transparent"}
                >
                  <div style={{ width:8, height:8, borderRadius:"50%", background:a.color, flexShrink:0 }}></div>
                  {a.label}
                </button>
              ))}
            </div>
          )}
          {fabOpen && fabMode && (
            <div className="fab-form" style={{ background:"var(--panel)", border:"1px solid rgba(var(--ink-rgb),0.1)", borderRadius:10, padding:16, boxShadow:"0 8px 24px rgba(0,0,0,0.4)", width:300, marginBottom:6 }}>
              <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:12 }}>
                <span style={{ fontFamily:"'Newsreader',Georgia,serif", fontSize:13, fontWeight:700, color:"var(--ink)" }}>
                  {fabMode==="cash-in"?"Cash In":fabMode==="cash-out"?"Cash Out":fabMode==="expense"?"Expense":"New Trip"}
                </span>
                <button onClick={() => setFabMode(null)} style={{ background:"transparent", border:"none", color:"var(--muted)", cursor:"pointer", fontSize:16 }}>×</button>
              </div>
              <div style={{ display:"flex", flexDirection:"column", gap:8 }}>
                <input type="date" value={fabForm.date||today()} onChange={e=>setFabForm({...fabForm,date:e.target.value})}
                  style={{ width:"100%", padding:"7px 9px", background:"var(--input)", border:"1px solid rgba(var(--ink-rgb),0.12)", borderRadius:5, fontSize:12, color:"var(--ink)", fontFamily:"inherit" }} />
                {(fabMode==="expense"||fabMode==="trip") && (
                  <input placeholder={fabMode==="trip"?"Destination":"Description"} value={fabForm.description||""} onChange={e=>setFabForm({...fabForm,description:e.target.value})}
                    style={{ width:"100%", padding:"7px 9px", background:"var(--input)", border:"1px solid rgba(var(--ink-rgb),0.12)", borderRadius:5, fontSize:12, color:"var(--ink)", fontFamily:"inherit" }} />
                )}
                {(fabMode==="cash-in"||fabMode==="cash-out") && (
                  <input placeholder="Description" value={fabForm.description||""} onChange={e=>setFabForm({...fabForm,description:e.target.value})}
                    style={{ width:"100%", padding:"7px 9px", background:"var(--input)", border:"1px solid rgba(var(--ink-rgb),0.12)", borderRadius:5, fontSize:12, color:"var(--ink)", fontFamily:"inherit" }} />
                )}
                <input type="number" placeholder="Amount (Rp)" value={fabForm.amount||""} onChange={e=>setFabForm({...fabForm,amount:e.target.value})}
                  style={{ width:"100%", padding:"7px 9px", background:"var(--input)", border:"1px solid rgba(var(--ink-rgb),0.12)", borderRadius:5, fontSize:12, color:"var(--ink)", fontFamily:"inherit" }} />
                <button
                  onClick={() => {
                    if (!fabForm.amount) return;
                    const amt = Number(fabForm.amount);
                    if (fabMode==="cash-in"||fabMode==="cash-out") {
                      setKas([...kas, { id:genId(), date:fabForm.date, description:fabForm.description||"(no description)", amount:amt, type:fabMode==="cash-in"?"in":"out" }]);
                      logActivity("add","cash",fabForm.description||fabMode);
                      showToast(`${fabMode==="cash-in"?"Cash in":"Cash out"} recorded!`);
                    } else if (fabMode==="expense") {
                      const entry = { id:genId(), date:fabForm.date, category:"Other", description:fabForm.description||"Expense", amount:amt, expenseType:"truck", truck:fabForm.truck||"", source:"manual" };
                      setExpenses([...expenses, entry]);
                      const label = `Truck expense — ${fabForm.truck||""}: ${fabForm.description||"Expense"}`;
                      setKas([...kas, { id:genId(), date:fabForm.date, description:label, amount:amt, type:"out" }]);
                      logActivity("add","expense",fabForm.description||"Expense");
                      showToast("Expense recorded!");
                    } else if (fabMode==="trip") {
                      const trip = { id:genId(), date:fabForm.date, invNo:"", destination:fabForm.description||"", nopol:fabForm.truck||"", contNo:"", sangu:0, lainItems:[], lainLabel:"", lainAmt:0, total:0, jual:amt, profit:amt, source:"manual" };
                      setTrips([...trips, trip]);
                      logActivity("add","trip",fabForm.description||"Trip");
                      showToast("Trip added! Edit it in Trips tab.");
                    }
                    setFabMode(null); setFabOpen(false); setFabForm({});
                  }}
                  style={{ background:"var(--gold)", border:"none", color:"var(--on-accent)", padding:"8px", borderRadius:5, fontSize:12, fontWeight:700, cursor:"pointer", fontFamily:"inherit" }}
                >
                  Save
                </button>
              </div>
            </div>
          )}
          <button type="button" className="fab-trigger" aria-label={fabOpen?"Close quick actions":"Open quick actions"} aria-expanded={fabOpen} onClick={() => { setFabOpen(!fabOpen); if(fabOpen){setFabMode(null);} }}
            style={{ width:48, height:48, background:"var(--gold)", borderRadius:"50%", display:"flex", alignItems:"center", justifyContent:"center", cursor:"pointer", boxShadow:"0 4px 16px rgba(200,168,107,0.45)", fontSize:24, fontWeight:300, color:"var(--on-accent)", border:0, userSelect:"none", transition:"transform .15s", transform: fabOpen?"rotate(45deg)":"rotate(0deg)" }}
          >+</button>
        </div>
      )}
    </div>
  );
}

// ── DASHBOARD ─────────────────────────────────────────────────────────────────
// ── OPERATIONAL PROFIT BY MONTH ────────────────────────────────────────────
// Editable per-month loan obligations: by default, a loan counts starting
// from its own startDate, but the user can override which loans apply to
// any specific month (e.g. a truck bought mid-year shouldn't have its loan
// counted in earlier months even if startDate was set incorrectly).
function OperationalProfitTable({ trips, expenses, loans, assets, loanMonthOverrides, setLoanMonthOverrides }) {
  const [editingMonth, setEditingMonth] = useState(null);
  const [showMonthly,setShowMonthly]=useState(false);

  const monthKey = (dateStr) => (dateStr || "").slice(0, 7);
  const monthLabel = (key) => {
    const [y, m] = key.split("-").map(Number);
    if (!y || !m) return key;
    return new Date(y, m - 1, 1).toLocaleDateString("en-US", { month: "long", year: "numeric" });
  };

  const loanLabel = (loan) => {
    const asset = (assets || []).find((a) => a.id === loan.truckId);
    return asset?.nopol || asset?.name || loan.lender || loan.purpose || "Loan";
  };

  // Default set of loans for a month if the user hasn't manually overridden it.
  const defaultLoanIdsForMonth = (key) =>
    loans.filter((l) => scheduledLoanMonth(l, key)).map((l) => l.id);

  const effectiveLoanIdsForMonth = (key) => loanMonthOverrides[key] ?? defaultLoanIdsForMonth(key);

  const loanObligationsForMonth = (key) => {
    const ids = effectiveLoanIdsForMonth(key);
    return loans.filter((l) => ids.includes(l.id)).reduce((s, l) => s + (Number(l.monthlyPayment) || 0), 0);
  };

  const toggleLoanForMonth = (key, loanId) => {
    const current = effectiveLoanIdsForMonth(key);
    const next = current.includes(loanId) ? current.filter((id) => id !== loanId) : [...current, loanId];
    setLoanMonthOverrides({ ...loanMonthOverrides, [key]: next });
  };

  const months = new Set([
    ...trips.map((t) => monthKey(t.date)),
    ...expenses.map((e) => monthKey(e.date)),
  ]);
  months.delete("");

  const monthlyRows = Array.from(months)
    .sort((a, b) => b.localeCompare(a)) // newest first
    .map((key) => {
      const tripGrossProfit = trips
        .filter((t) => monthKey(t.date) === key)
        .reduce((s, t) => s + t.profit, 0);
      const truckAdditionalExpenses = expenses
        .filter((e) => monthKey(e.date) === key && (e.expenseType || "truck") === "truck")
        .reduce((s, e) => s + (Number(e.amount) || 0), 0);
      const loanMonthlyTotal = loanObligationsForMonth(key);
      const profitBeforeLoans = tripGrossProfit - truckAdditionalExpenses;
      const operationalProfit = profitBeforeLoans - loanMonthlyTotal;
      // Debt Service Coverage Ratio (DSCR) — standard accounting metric:
      // profit before debt service ÷ debt obligation for the period.
      // 1.0x means profit exactly covers the obligation; below 1.0x means
      // it doesn't; above 1.0x shows the actual cushion (uncapped, unlike
      // a simple coverage percentage). Negative profit yields a negative
      // DSCR, which is itself meaningful (operations lost money before
      // debt was even considered). Null when there's no obligation that
      // month — nothing to measure coverage against.
      const dscr = loanMonthlyTotal > 0 ? profitBeforeLoans / loanMonthlyTotal : null;
      return { key, label: monthLabel(key), tripGrossProfit, truckAdditionalExpenses, loanMonthlyTotal, operationalProfit, dscr };
    });

  return (
    <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 20, marginBottom: 20, overflowX: "auto", position: "relative" }}>
      {/* Backdrop to close the edit popover on outside click */}
      {editingMonth && <div onClick={() => setEditingMonth(null)} style={{ position: "fixed", top: 0, left: 0, right: 0, bottom: 0, zIndex: 199 }} />}

      <h3 style={{ fontSize: 13, color: "var(--gold)", marginBottom: 14, letterSpacing: 1, textTransform: "none" }}>
        Operational Performance
      </h3>
      <p style={{ fontSize: 12, color: "var(--muted)", marginBottom: 12 }}>Scheduled installments, not verified debt balances. Fleet surplus and coverage exclude overhead and are not accounting profit or formal DSCR. Monthly overrides remain available.</p>
      {monthlyRows.length > 0 && <>
        <div className="operational-summary"><div><span className="editorial-caption">{monthlyRows[0].label} · Fleet Surplus After Debt Service</span><div className="editorial-number" style={{color:monthlyRows[0].operationalProfit>=0?"var(--positive)":"var(--negative)"}}>{fmt(monthlyRows[0].operationalProfit)}</div></div><div><span className="editorial-caption">Fleet Coverage Proxy</span><div className="editorial-number">{monthlyRows[0].dscr===null?"N/A":monthlyRows[0].dscr.toFixed(2)+"×"}</div></div></div>
        <div style={{width:"100%",height:245,margin:"16px 0"}}><ResponsiveContainer width="100%" height="100%"><BarChart data={[...monthlyRows].reverse().map(r=>({...r,positive:r.operationalProfit>=0?r.operationalProfit:0,negative:r.operationalProfit<0?r.operationalProfit:0}))} margin={{top:8,right:12,bottom:8,left:0}}><CartesianGrid stroke="var(--rule)" strokeDasharray="3 3"/><XAxis dataKey="key" tick={{fill:"var(--muted)",fontSize:11}}/><YAxis tick={{fill:"var(--muted)",fontSize:11}} tickFormatter={v=>(v/1000000).toFixed(1)+"M"}/><ReferenceLine y={0} stroke="var(--muted)"/><Tooltip content={({active,payload})=>active&&payload?.length?<div className="editorial-tooltip"><strong>{payload[0].payload.label}</strong><div>{fmt(payload[0].payload.operationalProfit)}</div></div>:null}/><Bar dataKey="positive" stackId="surplus" fill="var(--positive)" radius={[3,3,0,0]}/><Bar dataKey="negative" stackId="surplus" fill="var(--negative)" radius={[0,0,3,3]}/></BarChart></ResponsiveContainer></div>
        <button type="button" className="editorial-button" aria-expanded={showMonthly} onClick={()=>{setShowMonthly(v=>!v);setEditingMonth(null);}}>{showMonthly?"Hide":"View"} Monthly Financial Details ({monthlyRows.length} Months)</button>
      </>}
      {monthlyRows.length === 0 ? (
        <div style={{ fontSize: 12, color: "var(--muted)" }}>No trips or expenses recorded yet.</div>
      ) : showMonthly ? (
        <div style={{overflowX:"auto",paddingTop:12,paddingBottom:editingMonth?220:0}}><table style={{ width: "100%", fontSize: 13, borderCollapse: "collapse", minWidth: 760 }}>
          <thead>
            <tr style={{ color: "var(--muted)", borderBottom: "1px solid rgba(var(--ink-rgb),0.08)" }}>
              <th style={{ textAlign: "left", padding: "6px 10px 6px 0", fontSize: 11, letterSpacing: 0.5 }}>Month</th>
              <th style={{ textAlign: "right", padding: "6px 10px", fontSize: 11, letterSpacing: 0.5 }}>Trip Gross Profit</th>
              <th style={{ textAlign: "right", padding: "6px 10px", fontSize: 11, letterSpacing: 0.5 }}>Truck Additional Expenses</th>
              <th style={{ textAlign: "right", padding: "6px 10px", fontSize: 11, letterSpacing: 0.5 }}>Loan Obligations</th>
              <th style={{ textAlign: "right", padding: "6px 10px", fontSize: 11, letterSpacing: 0.5 }}>Fleet Coverage Proxy</th>
              <th style={{ textAlign: "right", padding: "6px 0 6px 10px", fontSize: 11, letterSpacing: 0.5 }}>Fleet Surplus After Debt Service</th>
            </tr>
          </thead>
          <tbody>
            {monthlyRows.map((r) => {
              const activeLoanIds = effectiveLoanIdsForMonth(r.key);
              return (
                <tr key={r.key} style={{ borderBottom: "1px solid rgba(var(--ink-rgb),0.05)" }}>
                  <td style={{ padding: "10px 10px 10px 0", color: "var(--ink)", fontWeight: 600, whiteSpace: "nowrap" }}>{r.label}</td>
                  <td style={{ textAlign: "right", padding: "10px", color: "var(--muted)" }}>{fmt(r.tripGrossProfit)}</td>
                  <td style={{ textAlign: "right", padding: "10px", color: "var(--negative)" }}>−{fmt(r.truckAdditionalExpenses)}</td>
                  <td style={{ textAlign: "right", padding: "10px", position: "relative" }}>
                    <button
                      onClick={(e) => { e.stopPropagation(); setEditingMonth(editingMonth === r.key ? null : r.key); }}
                      style={{
                        background: "transparent", border: "none", padding: 0, cursor: "pointer",
                        color: "var(--negative)", fontSize: 13, textDecoration: "underline dotted",
                      }}
                      title="Click to choose which loans apply to this month"
                    >
                      −{fmt(r.loanMonthlyTotal)}
                    </button>
                    {editingMonth === r.key && (
                      <div
                        onClick={(e) => e.stopPropagation()}
                        style={{
                          position: "absolute", top: "calc(100% + 6px)", right: 0, zIndex: 200,
                          background: "var(--nav)", border: "1px solid rgba(200,168,107,0.4)", borderRadius: 8,
                          padding: "12px 14px", minWidth: 240, boxShadow: "0 8px 32px rgba(0,0,0,0.7)", textAlign: "left",
                        }}
                      >
                        <div style={{ fontSize: 10, color: "var(--gold)", fontWeight: 700, textTransform: "none", letterSpacing: 0.5, marginBottom: 8 }}>
                          Loans applying to {r.label}
                        </div>
                        {loans.length === 0 ? (
                          <div style={{ fontSize: 11, color: "var(--muted)" }}>No loans set up in Fleet yet.</div>
                        ) : (
                          loans.map((l) => (
                            <label key={l.id} style={{ display: "flex", alignItems: "center", gap: 8, padding: "5px 0", fontSize: 12, color: "var(--muted)", cursor: "pointer" }}>
                              <input
                                type="checkbox"
                                checked={activeLoanIds.includes(l.id)}
                                onChange={() => toggleLoanForMonth(r.key, l.id)}
                              />
                              <span style={{ flex: 1 }}>{loanLabel(l)}</span>
                              <span style={{ color: "var(--muted)" }}>{fmt(l.monthlyPayment)}</span>
                            </label>
                          ))
                        )}
                        {loanMonthOverrides[r.key] && (
                          <button
                            onClick={() => {
                              const next = { ...loanMonthOverrides };
                              delete next[r.key];
                              setLoanMonthOverrides(next);
                            }}
                            style={{ marginTop: 8, fontSize: 10, color: "var(--muted)", background: "transparent", border: "1px solid rgba(var(--ink-rgb),0.15)", borderRadius: 4, padding: "3px 8px", cursor: "pointer" }}
                          >
                            Reset to automatic
                          </button>
                        )}
                      </div>
                    )}
                  </td>
                  <td style={{ textAlign: "right", padding: "10px", fontWeight: 600, color: r.dscr === null ? "var(--muted)" : r.dscr >= 1 ? "var(--positive)" : "var(--negative)" }}>
                    {r.dscr === null ? "N/A" : `${r.dscr.toFixed(2)}x`}
                  </td>
                  <td style={{ textAlign: "right", padding: "10px 0 10px 10px", fontWeight: 700, color: r.operationalProfit >= 0 ? "var(--positive)" : "var(--negative)" }}>
                    {fmt(r.operationalProfit)}
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table></div>
      ) : null}
    </div>
  );
}

function CustomerWebsiteLink() {
  return <a href="/" style={{ display: "inline-flex", alignItems: "center", gap: 8, padding: "10px 14px", minHeight: 42, border: "1px solid rgba(200,168,107,0.35)", borderRadius: 8, color: "var(--gold)", background: "rgba(200,168,107,0.06)", fontSize: 12, fontWeight: 600, textDecoration: "none", whiteSpace: "nowrap" }}><span aria-hidden="true">←</span> Customer website</a>;
}

function Dashboard({ trips, expenses, trucks, totalRevenue, grossProfit, netProfit, kasBalance, tripCosts, truckOpsExpenses, overheadExpenses, totalCapitalInjected, totalLoanPrincipalRemaining, totalAssetsValue, loans, loanPayments, assets, loanMonthOverrides, setLoanMonthOverrides, globalFileRef, importing, kas }) {
  const isMobile = useIsMobile();
  const [kpiPopup, setKpiPopup] = useState(null);
  const truckStats = trucks.map((t) => {
    const tTrips = trips.filter((x) => x.nopol === t);
    const tExp = expenses.filter((x) => x.truck === t && x.expenseType !== "driver");
    return {
      nopol: t,
      trips: tTrips.length,
      revenue: tTrips.reduce((s, x) => s + x.jual, 0),
      profit: tTrips.reduce((s, x) => s + x.profit, 0) - tExp.reduce((s, x) => s + (Number(x.amount) || 0), 0),
    };
  });

  const expByCategory = {};
  for (const e of expenses) {
    expByCategory[e.category] = (expByCategory[e.category] || 0) + (Number(e.amount) || 0);
  }

  return (
    <div>
      {/* Transparent backdrop to close KPI popup on outside click */}
      {kpiPopup && <div onClick={() => setKpiPopup(null)} style={{ position: "fixed", top: 0, left: 0, right: 0, bottom: 0, zIndex: 199 }} />}


      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20, flexWrap: "wrap", gap: 12 }}>
        <h2 style={{ fontFamily: "'Newsreader', Georgia, serif", fontSize: 20, color: "var(--ink)", letterSpacing: 0.3, fontWeight: 700 }}>Business Overview</h2>
        <button
          onClick={() => globalFileRef.current.click()}
          style={{ background: "var(--gold)", color: "var(--on-accent)", border: "none", padding: "10px 22px", borderRadius: 6, fontSize: 13, fontWeight: 700, display: "flex", alignItems: "center", gap: 8, boxShadow: "0 2px 8px rgba(200,168,107,0.25)", cursor: "pointer" }}
          title="Upload your employee's monthly Excel report"
        >
          {importing ? "Importing..." : "Import Excel Sheet"}
        </button>
      </div>

      {/* Welcome empty-state */}
      {trips.length === 0 && expenses.length === 0 && (
        <div style={{ background: "linear-gradient(135deg, #A3915915, #F0F0EE)", border: "1px solid rgba(200,168,107,0.3)", borderRadius: 10, padding: 28, marginBottom: 24, textAlign: "center" }}>
          <div style={{ fontSize: 36, marginBottom: 10, color: "var(--gold)", fontFamily: "'Newsreader', Georgia, serif", fontWeight: 800 }}>KK</div>
          <div style={{ fontFamily: "'Newsreader', Georgia, serif", fontSize: 18, color: "var(--gold)", fontWeight: 700, marginBottom: 8 }}>Welcome — Let's get started</div>
          <div style={{ fontSize: 12, color: "var(--muted)", marginBottom: 18, maxWidth: 520, margin: "0 auto 18px" }}>
            Upload your employee&apos;s monthly Excel report to instantly populate trips, or add entries manually from the tabs above.
          </div>
          <button
            onClick={() => globalFileRef.current.click()}
            style={{ background: "var(--gold)", color: "var(--on-accent)", border: "none", padding: "12px 32px", borderRadius: 6, fontSize: 14, fontWeight: 700, cursor: "pointer" }}
          >
            {importing ? "Importing..." : "Upload Excel Sheet"}
          </button>
        </div>
      )}

      <p className="editorial-caption">Financial and operational performance · recorded management figures, not statutory profit.</p>
      {/* KPI Cards */}
      <div className="editorial-kpis dashboard-kpis">
        {[
          {
            label: "Total Revenue (Invoiced)", value: fmt(totalRevenue), color: "var(--blue)", icon: "▲",
            breakdown: trips.length === 0 ? [["No trips yet", ""]] : [
              ...trips.slice().sort((a,b) => b.jual - a.jual).map((t) => [`${t.date} · ${t.destination}`, fmt(t.jual)]),
              ["─────────", ""],
              ["TOTAL", fmt(totalRevenue)],
            ],
          },
          {
            label: "Trip Gross Profit", value: fmt(grossProfit), color: "var(--positive)", icon: "◈",
            breakdown: trips.length === 0 ? [["No trips yet", ""]] : [
              ...trips.slice().sort((a,b) => b.profit - a.profit).map((t) => [`${t.date} · ${t.destination}`, fmt(t.profit)]),
              ["─────────", ""],
              ["TOTAL PROFIT", fmt(grossProfit)],
            ],
          },
          {
            label: "Truck Ops Expenses", value: fmt(truckOpsExpenses), color: "var(--gold)", icon: "▼",
            breakdown: (() => {
              const byCat = {};
              expenses.filter((e) => (e.expenseType || "truck") === "truck").forEach((e) => { byCat[e.category] = (byCat[e.category] || 0) + (Number(e.amount) || 0); });
              const rows = Object.entries(byCat).sort((a,b) => b[1]-a[1]).map(([cat, amt]) => [cat, fmt(amt)]);
              return rows.length === 0 ? [["No expenses yet", ""]] : [...rows, ["─────────", ""], ["TOTAL", fmt(truckOpsExpenses)]];
            })(),
          },
          {
            label: "Overhead Expenses", value: fmt(overheadExpenses), color: "var(--muted)", icon: "▼",
            breakdown: (() => {
              const byCat = {};
              expenses.filter((e) => e.expenseType === "overhead").forEach((e) => { byCat[e.category] = (byCat[e.category] || 0) + (Number(e.amount) || 0); });
              const rows = Object.entries(byCat).sort((a,b) => b[1]-a[1]).map(([cat, amt]) => [cat, fmt(amt)]);
              return rows.length === 0 ? [["No overhead yet", ""]] : [...rows, ["─────────", ""], ["TOTAL", fmt(overheadExpenses)]];
            })(),
          },
          {
            label: "Recorded Profit", value: fmt(netProfit), color: netProfit >= 0 ? "var(--positive)" : "var(--negative)", icon: "◉",
            breakdown: [
              ["Revenue", fmt(totalRevenue)],
              ["− Trip costs (COGS)", fmt(-tripCosts)],
              ["= Gross Profit", fmt(grossProfit)],
              ["− Truck Ops Expenses", fmt(-truckOpsExpenses)],
              ["= Fleet Operating Profit", fmt(grossProfit - truckOpsExpenses)],
              ["− Overhead (SG&A)", fmt(-overheadExpenses)],
              ["─────────", ""],
              ["Recorded Profit", fmt(netProfit)],
            ],
          },
          {
            label: "Cash Balance", value: fmt(kasBalance), color: "var(--gold)", icon: "◈",
            breakdown: (() => {
              const totalIn = kas.filter((k) => k.type === "in").reduce((s, k) => s + (Number(k.amount) || 0), 0);
              const totalOut = kas.filter((k) => k.type === "out").reduce((s, k) => s + (Number(k.amount) || 0), 0);
              return [
                ["Total Cash In", fmt(totalIn)],
                ["Total Cash Out", fmt(-totalOut)],
                ["─────────", ""],
                ["BALANCE", fmt(kasBalance)],
              ];
            })(),
          },
        ].sort((a,b)=>["Total Revenue (Invoiced)","Recorded Profit","Trip Gross Profit","Cash Balance","Truck Ops Expenses","Overhead Expenses"].indexOf(a.label)-["Total Revenue (Invoiced)","Recorded Profit","Trip Gross Profit","Cash Balance","Truck Ops Expenses","Overhead Expenses"].indexOf(b.label)).map((k) => (
          <div
            key={k.label}
            className="editorial-kpi dashboard-kpi"
            role="button" tabIndex={0} aria-expanded={kpiPopup===k.label}
            onKeyDown={e=>{if(e.target===e.currentTarget&&(e.key==="Enter"||e.key===" ")){e.preventDefault();setKpiPopup(v=>v===k.label?null:k.label);}}}
            onClick={(e) => { e.stopPropagation(); setKpiPopup(kpiPopup === k.label ? null : k.label); }}
            style={{ background: "var(--panel)", border: `1px solid ${kpiPopup === k.label ? "color-mix(in srgb, " + k.color + " 53%, transparent)" : "rgba(var(--ink-rgb),0.08)"}`, borderRadius: 8, padding: "18px 20px", cursor: "pointer", transition: "border-color .15s", position: "relative", borderTop: `2px solid ${k.color}` }}
            title="Click to see breakdown"
          >
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "start" }}>
              <div style={{ fontSize: 20 }}>{k.icon}</div>
              <div style={{ fontSize: 10, color: kpiPopup === k.label ? k.color : "var(--muted)" }}>{kpiPopup === k.label ? "▲" : "▼"}</div>
            </div>
            <div style={{ fontSize: 13, color: "var(--muted)", marginBottom: 4, marginTop: 6, textTransform: "none" }}>{k.label}</div>
            <div className="editorial-number" style={{color:k.color}}>{k.value}</div>

            {/* Breakdown popup */}
            {kpiPopup === k.label && (
              <div
                className="kpi-breakdown"
                role="region" aria-label={k.label+" breakdown"}
                onClick={(e) => e.stopPropagation()}
                style={{ position: "absolute", top: "calc(100% + 6px)", left: 0, zIndex: 200, background: "var(--nav)", border: `1px solid color-mix(in srgb, ${k.color} 40%, transparent)`, borderRadius: 8, padding: "14px 16px", minWidth: 0, width: "min(360px, 85vw)", boxShadow: "0 8px 32px rgba(0,0,0,0.7)", maxHeight:"min(65vh,480px)",overflowY:"auto" }}
              >
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
                  <div style={{ fontSize: 11, color: k.color, fontWeight: 700, textTransform: "none", letterSpacing: 0.5 }}>{k.icon} {k.label}</div>
                  <button onClick={(e) => { e.stopPropagation(); setKpiPopup(null); }} style={{ background: "transparent", border: "none", color: "var(--muted)", fontSize: 14, cursor: "pointer", lineHeight: 1 }}>✕</button>
                </div>
                {k.breakdown.map(([label, val], i) => (
                  <div key={i} style={{
                    display: "flex", justifyContent: "space-between", alignItems: "center",
                    padding: "4px 0",
                    borderBottom: label === "─────────" ? "1px solid rgba(var(--ink-rgb),0.08)" : "none",
                    color: (label.startsWith("TOTAL") || label.startsWith("NET") || label.startsWith("=") || label.startsWith("BALANCE")) ? k.color : "var(--muted)",
                    fontWeight: (label.startsWith("TOTAL") || label.startsWith("NET") || label.startsWith("=") || label.startsWith("BALANCE")) ? 700 : 400,
                    fontSize: (label.startsWith("TOTAL") || label.startsWith("NET") || label.startsWith("BALANCE")) ? 13 : 12,
                  }}>
                    {label !== "─────────" && <><span style={{ marginRight: 16 }}>{label}</span><span style={{ whiteSpace: "nowrap" }}>{val}</span></>}
                  </div>
                ))}
              </div>
            )}
          </div>
        ))}
      </div>

      {/* Operational Profit Table — Month, Trip Gross Profit, Truck Additional Expenses, Loan Obligations, Obligation Run Rate, Operational Profit */}
      <OperationalProfitTable
        trips={trips}
        expenses={expenses}
        loans={loans}
        assets={assets}
        loanMonthOverrides={loanMonthOverrides}
        setLoanMonthOverrides={setLoanMonthOverrides}
      />

      {/* Truck Performance Table */}
      <div style={{ display: "grid", gridTemplateColumns: "minmax(0,1fr)", gap: 20 }}>
        <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 20 }}>
          <h3 style={{ fontSize: 13, color: "var(--gold)", marginBottom: 14, letterSpacing: 1, textTransform: "none" }}>Truck Performance</h3>
          <table style={{ width: "100%", fontSize: 12, borderCollapse: "collapse" }}>
            <thead>
              <tr style={{ color: "var(--muted)", borderBottom: "1px solid rgba(var(--ink-rgb),0.08)" }}>
                <th style={{ textAlign: "left", padding: "6px 0" }}>Plate</th>
                <th style={{ textAlign: "right", padding: "6px 0" }}>Trips</th>
                <th style={{ textAlign: "right", padding: "6px 0" }}>Revenue</th>
                <th style={{ textAlign: "right", padding: "6px 0" }}>Recorded Truck Profit</th>
              </tr>
            </thead>
            <tbody>
              {truckStats.map((t) => (
                <tr key={t.nopol} style={{ borderBottom: "1px solid rgba(var(--ink-rgb),0.05)" }}>
                  <td style={{ padding: "8px 0" }}><span style={{ background:"rgba(96,165,250,0.12)", color:"var(--blue)", padding:"2px 7px", borderRadius:3, fontFamily:"monospace", fontSize:11, fontWeight:700 }}>{t.nopol}</span></td>
                  <td style={{ textAlign: "right", padding: "8px 0" }}>{t.trips}</td>
                  <td style={{ textAlign: "right", padding: "8px 0" }}>{fmt(t.revenue)}</td>
                  <td style={{ textAlign: "right", padding: "8px 0", color: t.profit >= 0 ? "var(--positive)" : "var(--negative)" }}>{fmt(t.profit)}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        <ExpenseBreakdownChart byCategory={expByCategory} title="Expense Breakdown" />
      </div>

      {/* Financing Summary */}
      {(totalCapitalInjected > 0 || totalAssetsValue > 0) && (
        <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 20, marginTop: 20 }}>
          <h3 style={{ fontSize: 13, color: "var(--gold)", marginBottom: 14, letterSpacing: 1, textTransform: "none" }}>Capital & Fleet Position</h3><p style={{fontSize:12,marginBottom:12}}>Loan balances are estimates based on recorded installments; principal and interest are not reconciled.</p>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(180px, 1fr))", gap: 14 }}>
            <div><div style={{ fontSize: 10, color: "var(--muted)", marginBottom: 4 }}>Owner Capital</div><div style={{ fontSize: 15, color: "var(--positive)" }}>{fmt(totalCapitalInjected)}</div></div>
            
            <div><div style={{ fontSize: 10, color: "var(--muted)", marginBottom: 4 }}>Estimated Loan Balance</div><div style={{ fontSize: 15, color: "var(--negative)" }}>{fmt(totalLoanPrincipalRemaining)}</div></div>
            <div><div style={{ fontSize: 10, color: "var(--muted)", marginBottom: 4 }}>Fleet Purchase Cost</div><div style={{ fontSize: 15, color: "var(--gold)" }}>{fmt(totalAssetsValue)}</div></div>
            <div><div style={{ fontSize: 10, color: "var(--muted)", marginBottom: 4 }}>Active Loans</div><div style={{ fontSize: 15, color: "var(--purple)" }}>{loans.filter((l) => { const paid = loanPayments.filter((p) => p.loanId === l.id).reduce((s, p) => s + (Number(p.amount) || 0), 0); return paid < l.principal; }).length} / {loans.length}</div></div>
          </div>
        </div>
      )}

      {/* Recent Trips */}
      <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 20, marginTop: 20 }}>
        <h3 style={{ fontSize: 13, color: "var(--gold)", marginBottom: 14, letterSpacing: 1, textTransform: "none" }}>Recent Trips</h3>
        <div style={{ overflowX: "auto" }}>
        <table style={{ width: "100%", fontSize: 12, borderCollapse: "collapse", minWidth: 560 }}>
          <thead>
            <tr style={{ color: "var(--muted)", borderBottom: "1px solid rgba(var(--ink-rgb),0.08)" }}>
              {["DATE", "DESTINATION", "PLATE", "CONTAINER", "TOTAL COST", "INVOICE", "PROFIT"].map((h) => (
                <th key={h} style={{ textAlign: h === "DATE" || h === "DESTINATION" || h === "PLATE" || h === "CONTAINER" ? "left" : "right", padding: "6px 8px", whiteSpace: "nowrap" }}>{h}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {[...trips].sort((a, b) => a.date.localeCompare(b.date)).slice(-6).reverse().map((t) => (
              <tr key={t.id} style={{ borderBottom: "1px solid rgba(var(--ink-rgb),0.05)" }}>
                <td style={{ padding: "8px 8px", whiteSpace: "nowrap" }}>{t.date}</td>
                <td style={{ padding: "8px 8px", color: "var(--ink)", whiteSpace: "nowrap" }}>{t.destination}</td>
                <td style={{ padding: "8px 8px", whiteSpace: "nowrap" }}><span style={{ background:"rgba(96,165,250,0.12)", color:"var(--blue)", padding:"2px 7px", borderRadius:3, fontFamily:"monospace", fontSize:11, fontWeight:700 }}>{t.nopol}</span></td>
                <td style={{ padding: "8px 8px", color: "var(--muted)", whiteSpace: "nowrap" }}>{t.contNo}</td>
                <td style={{ padding: "8px 8px", textAlign: "right", whiteSpace: "nowrap" }}>{fmt(t.total)}</td>
                <td style={{ padding: "8px 8px", textAlign: "right", whiteSpace: "nowrap" }}>{fmt(t.jual)}</td>
                <td style={{ padding: "8px 8px", textAlign: "right", color: "var(--positive)", whiteSpace: "nowrap" }}>{fmt(t.profit)}</td>
              </tr>
            ))}
          </tbody>
        </table>
        </div>
      </div>

    </div>
  );
}

// ── TRIPS ─────────────────────────────────────────────────────────────────────
function tripWorkspaceRows(trips, search, truck, sortKey, descending) {
  const query = search.trim().toLowerCase();
  const numeric = ["sangu","lainAmt","total","jual","profit"].includes(sortKey);
  return trips.filter(t => (!truck || t.nopol === truck) && [t.date,t.invNo,t.destination,t.nopol,t.contNo,t.lainLabel].join(" ").toLowerCase().includes(query)).sort((a,b) => {
    const cmp = numeric ? Number(a[sortKey] || 0)-Number(b[sortKey] || 0) : String(a[sortKey] || "").localeCompare(String(b[sortKey] || ""));
    return (descending ? -cmp : cmp) || String(a.id || "").localeCompare(String(b.id || ""));
  });
}
function tripWorkspacePage(rows, page, pageSize) {
  const pages = Math.max(1, Math.ceil(rows.length / pageSize));
  const current = Math.max(1, Math.min(page,pages));
  return { pages, current, rows: rows.slice((current-1)*pageSize,current*pageSize) };
}
function revenueComposition(revenue, tripCosts, truckOps, overhead, recordedProfit) {
  const rows = [["Direct Trip Costs",tripCosts,"var(--blue)"],["Truck Operating Expenses",truckOps,"var(--gold)"],["Overhead Expenses",overhead,"var(--muted)"],["Recorded Profit",recordedProfit,"var(--positive)"]];
  const valid = revenue > 0 && rows.every(([,n]) => Number.isFinite(n) && n >= 0) && Math.abs(rows.reduce((n,r)=>n+r[1],0)-revenue) < 0.01;
  return {valid,rows:rows.map(([label,amount,color])=>({label,amount,color,pct:revenue>0?amount/revenue*100:null}))};
}
function EditorialKpis({items}) {
  return <div className="editorial-kpis">{items.map(([label,value,color])=><div className="editorial-kpi" key={label}><div className="editorial-caption">{label}</div><div className="editorial-number" style={{color:color || "var(--ink)"}}>{value}</div></div>)}</div>;
}
function RevenueComposition({revenue,tripCosts,truckOps,overhead,recordedProfit}) {
  const {valid,rows}=revenueComposition(revenue,tripCosts,truckOps,overhead,recordedProfit);
  return <section className="editorial-section"><h3>Where Revenue Goes</h3><p className="editorial-caption">Selected period · recorded management figures</p>
    {valid ? <div className="revenue-composition" role="img" aria-label="Share of invoiced revenue">{rows.filter(r=>r.pct>0).map(r=><div key={r.label} style={{width:r.pct+"%",background:r.color}} title={r.label+": "+r.pct.toFixed(1)+"%"} />)}</div> : <p className="editorial-caption">A proportional chart is unavailable for losses, negative costs or zero revenue. The amounts remain visible below.</p>}
    <div className="revenue-legend">{rows.map(r=><div className="editorial-line" key={r.label}><span><i style={{background:r.color}} />{r.label}</span><strong>{fmt(r.amount)}</strong><span className="editorial-caption">{r.pct===null?"—":r.pct.toFixed(1)+"%"}</span></div>)}</div>
  </section>;
}

function Trips({ trips, setTrips, showToast, guardedDelete, logActivity }) {
  const [form, setForm] = useState({ date: today(), invNo: "", destination: "", nopol: localStorage.getItem("kkLastPlate")||"", contNo: "", sangu: "", lainLabel: "", lainAmt: "", jual: "" });
  const [editingId, setEditingId] = useState(null);
  const [editForm, setEditForm] = useState({});
  const [showAddForm, setShowAddForm] = useState(false);

  // Period filter
  const [filterPeriod, setFilterPeriod] = useState("all"); // "all"|"this-month"|"last-month"|"this-quarter"|"custom"
  const [dateFrom, setDateFrom] = useState("");
  const [dateTo, setDateTo] = useState("");

  const getPeriodBounds = (period) => {
    const t = today();
    const [y, m] = t.split('-').map(Number);
    if (period === 'this-month') return { from: `${y}-${String(m).padStart(2,'0')}-01`, to: t };
    if (period === 'last-month') {
      const lm = m === 1 ? 12 : m - 1;
      const ly = m === 1 ? y - 1 : y;
      const lastDay = new Date(y, m - 1, 0).getDate();
      return { from: `${ly}-${String(lm).padStart(2,'0')}-01`, to: `${ly}-${String(lm).padStart(2,'0')}-${lastDay}` };
    }
    if (period === 'this-quarter') {
      const qStart = Math.floor((m - 1) / 3) * 3 + 1;
      return { from: `${y}-${String(qStart).padStart(2,'0')}-01`, to: t };
    }
    return { from: '', to: '' };
  };

  const selectPeriod = (period) => {
    if (editingId) return;
    setPage(1);
    setFilterPeriod(period);
    if (period !== 'custom') {
      const bounds = getPeriodBounds(period);
      setDateFrom(bounds.from);
      setDateTo(bounds.to);
    }
  };

  const effectiveFrom = filterPeriod === 'all' ? '' : filterPeriod === 'custom' ? dateFrom : getPeriodBounds(filterPeriod).from;
  const effectiveTo   = filterPeriod === 'all' ? '' : filterPeriod === 'custom' ? dateTo   : getPeriodBounds(filterPeriod).to;

  const inDateRange = (dateStr) => {
    if (!dateStr) return !effectiveFrom && !effectiveTo;
    if (effectiveFrom && dateStr < effectiveFrom) return false;
    if (effectiveTo   && dateStr > effectiveTo)   return false;
    return true;
  };

  const periodLabel = filterPeriod === 'all' ? 'All time' : filterPeriod === 'custom' ? `${effectiveFrom || 'earliest'} → ${effectiveTo || 'today'}` : filterPeriod.replace(/-/g, ' ').replace(/\b\w/g, c => c.toUpperCase());

  const dateFiltered = trips.filter((t) => inDateRange(t.date));
  const [search,setSearch]=useState("");
  const [truckFilter,setTruckFilter]=useState("");
  const [sortKey,setSortKey]=useState("date");
  const [descending,setDescending]=useState(true);
  const [page,setPage]=useState(1);
  const [pageSize,setPageSize]=useState(25);
  const filteredTrips=tripWorkspaceRows(dateFiltered,search,truckFilter,sortKey,descending);
  const {pages:pageCount,current:currentPage,rows:visibleTrips}=tripWorkspacePage(filteredTrips,page,pageSize);
  const changeSort=key=>{setSortKey(key);setDescending(key==="date");setPage(1);};
  const resetPage=()=>setPage(1);

  const total = (Number(form.sangu) || 0) + (Number(form.lainAmt) || 0);
  const profit = (Number(form.jual) || 0) - total;

  const addTrip = () => {
    if (!form.destination || !form.jual) { showToast("Fill in Destination and Invoice Amount", "error"); return; }
    setTrips([...trips, { ...form, id: genId(), total, profit, sangu: Number(form.sangu), lainAmt: Number(form.lainAmt), jual: Number(form.jual), source: "manual" }]);
    logActivity("add", "trip", `Trip to ${form.destination}`);
    if (form.nopol) localStorage.setItem("kkLastPlate", form.nopol);
    setForm({ date: today(), invNo: "", destination: "", nopol: form.nopol, contNo: "", sangu: "", lainLabel: "", lainAmt: "", jual: "" });
    setShowAddForm(false);
    showToast("Trip added!");
  };

  const deleteTrip = (id) => {
    const t = trips.find((x) => x.id === id);
    guardedDelete(`Delete trip to ${t?.destination || "unknown"} on ${t?.date || "?"}?`, () => {
      setTrips(trips.filter((x) => x.id !== id));
      logActivity("delete", "trip", `Trip ${t?.destination} ${t?.date}`);
      showToast("Trip deleted");
    });
  };

  const startEdit = (trip) => {
    setEditingId(trip.id);
    setEditForm({
      date: trip.date || "",
      invNo: trip.invNo || "",
      destination: trip.destination || "",
      nopol: trip.nopol || "",
      contNo: trip.contNo || "",
      sangu: trip.sangu || 0,
      lainLabel: trip.lainLabel || "",
      lainAmt: trip.lainAmt || 0,
      jual: trip.jual || 0,
    });
  };

  const cancelEdit = () => { setEditingId(null); setEditForm({}); };

  const saveEdit = (id) => {
    const sangu = Number(editForm.sangu) || 0;
    const lainAmt = Number(editForm.lainAmt) || 0;
    const jual = Number(editForm.jual) || 0;
    const newTotal = sangu + lainAmt;
    const newProfit = jual - newTotal;
    setTrips(trips.map((t) => t.id === id ? {
      ...t,
      date: editForm.date,
      invNo: editForm.invNo,
      destination: editForm.destination,
      nopol: editForm.nopol,
      contNo: editForm.contNo,
      sangu, lainLabel: editForm.lainLabel, lainAmt,
      total: newTotal, jual, profit: newProfit,
    } : t));
    setEditingId(null);
    setEditForm({});
    showToast("Trip updated!");
  };



  return (
    <div>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
        <h2 style={{ fontFamily: "'Newsreader', Georgia, serif", fontSize: 20, color: "var(--ink)", letterSpacing: 0.3, fontWeight: 700 }}>Trips</h2>
        <button onClick={() => setShowAddForm(!showAddForm)} style={{ background: showAddForm ? "transparent" : "var(--gold)", color: showAddForm ? "var(--muted)" : "var(--on-accent)", border: showAddForm ? "1px solid rgba(var(--ink-rgb),0.15)" : "none", padding: "9px 18px", borderRadius: 5, fontSize: 12, fontWeight: 700, cursor: "pointer" }}>
          {showAddForm ? "✕ Cancel" : "+ New Trip"}
        </button>
      </div>

      <p className="editorial-caption">Container deliveries, invoiced revenue and trip profitability.</p>
      <EditorialKpis items={[["Total Trips",dateFiltered.length],["Invoiced Revenue",fmt(dateFiltered.reduce((n,t)=>n+Number(t.jual||0),0)),"var(--blue)"],["Trip Gross Profit",fmt(dateFiltered.reduce((n,t)=>n+Number(t.profit||0),0)),"var(--positive)"]]} />
      {/* Period Filter */}
      <div style={{ background: "var(--panel)", border: "1px solid rgba(200,168,107,0.3)", borderRadius: 8, padding: 16, marginBottom: 20 }}>
        <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 12 }}>
          <div style={{ fontSize: 12, color: "var(--gold)", fontWeight: 600, textTransform: "none", letterSpacing: 0.5 }}>Period Filter</div>
          <div style={{ fontSize: 11, color: "var(--muted)" }}>{periodLabel} · {dateFiltered.length} entries</div>
        </div>
        <div style={{ display: "flex", gap: 6, marginTop: 12, flexWrap: "wrap", alignItems: "center" }}>
          {[
            { key: "all",          label: "All Time" },
            { key: "this-month",   label: "This Month" },
            { key: "last-month",   label: "Last Month" },
            { key: "this-quarter", label: "This Quarter" },
            { key: "custom",       label: "Custom" },
          ].map((p) => (
            <button key={p.key} disabled={!!editingId} onClick={() => selectPeriod(p.key)} style={{
              background: filterPeriod === p.key ? "var(--gold)" : "var(--raised)",
              color: filterPeriod === p.key ? "var(--panel)" : "var(--muted)",
              border: `1px solid ${filterPeriod === p.key ? "var(--gold)" : "rgba(var(--ink-rgb),0.12)"}`,
              padding: "5px 12px", borderRadius: 20, fontSize: 11, fontWeight: 600, cursor: "pointer"
            }}>
              {p.label}
            </button>
          ))}
          {filterPeriod === 'custom' && (
            <>
              <input type="date" value={dateFrom} disabled={!!editingId} onChange={(e) => { setDateFrom(e.target.value); setFilterPeriod("custom"); resetPage(); }} style={{ width: 130, padding: "5px 8px", fontSize: 11 }} />
              <span style={{ color: "var(--muted)" }}>→</span>
              <input type="date" value={dateTo} disabled={!!editingId} onChange={(e) => { setDateTo(e.target.value); setFilterPeriod("custom"); resetPage(); }} style={{ width: 130, padding: "5px 8px", fontSize: 11 }} />
            </>
          )}
        </div>
      </div>

      {showAddForm && (
      <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 20, marginBottom: 20 }}>
        <h3 style={{ fontSize: 12, color: "var(--muted)", marginBottom: 14, textTransform: "none", letterSpacing: 1 }}>Add New Trip</h3>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(160px, 1fr))", gap: 12 }}>
          <div><label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>Date</label><input type="date" value={form.date} onChange={(e) => setForm({ ...form, date: e.target.value })} /></div>
          <div><label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>Invoice No</label><input placeholder="001/KK/V/2026" value={form.invNo} onChange={(e) => setForm({ ...form, invNo: e.target.value })} /></div>
          <div><label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>DESTINATION *</label><input placeholder="e.g. Customer warehouse name" value={form.destination} onChange={(e) => setForm({ ...form, destination: e.target.value })} /></div>
          <div><label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>Plate Number</label><input placeholder="B9674UEJ" value={form.nopol} onChange={(e) => setForm({ ...form, nopol: e.target.value })} /></div>
          <div><label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>Container No</label><input placeholder="TEGU2917447" value={form.contNo} onChange={(e) => setForm({ ...form, contNo: e.target.value })} /></div>
          <div><label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>DRIVER ALLOWANCE (Rp)</label><input type="number" placeholder="350000" value={form.sangu} onChange={(e) => setForm({ ...form, sangu: e.target.value })} /></div>
          <div><label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>Misc Charge Label</label><input placeholder="Port fee, toll gate, etc." value={form.lainLabel} onChange={(e) => setForm({ ...form, lainLabel: e.target.value })} /></div>
          <div><label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>Misc Amount</label><input type="number" placeholder="5000" value={form.lainAmt} onChange={(e) => setForm({ ...form, lainAmt: e.target.value })} /></div>
          <div><label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>INVOICE AMOUNT *</label><input type="number" placeholder="1050000" value={form.jual} onChange={(e) => setForm({ ...form, jual: e.target.value })} /></div>
        </div>
        <div style={{ display: "flex", gap: 20, marginTop: 14, fontSize: 12, color: "var(--muted)" }}>
          <span>Total Cost: <strong style={{ color: "var(--ink)" }}>{fmt(total)}</strong></span>
          <span>Profit: <strong style={{ color: profit >= 0 ? "var(--positive)" : "var(--negative)" }}>{fmt(profit)}</strong></span>
        </div>
        <button onClick={addTrip} style={{ marginTop: 14, background: "var(--gold)", color: "var(--on-accent)", border: "none", padding: "10px 24px", borderRadius: 4, fontWeight: 600, fontSize: 13 }}>
          + Add Trip
        </button>
      </div>
      )}

      <div className="editorial-toolbar">
        <input aria-label="Search Trips" placeholder="Search container, invoice, destination…" disabled={!!editingId} value={search} onChange={e=>{setSearch(e.target.value);resetPage();}} style={{flex:"1 1 240px"}} />
        <select aria-label="Filter by Truck" disabled={!!editingId} value={truckFilter} onChange={e=>{setTruckFilter(e.target.value);resetPage();}}><option value="">All Trucks</option>{[...new Set(trips.map(t=>t.nopol).filter(Boolean))].sort().map(p=><option key={p} value={p}>{p}</option>)}</select>
        <select aria-label="Sort Trips" disabled={!!editingId} value={sortKey} onChange={e=>changeSort(e.target.value)}>{[["date","Date"],["invNo","Invoice"],["destination","Destination"],["nopol","Truck"],["contNo","Container"],["sangu","Driver Allowance"],["lainAmt","Miscellaneous"],["total","Cost"],["jual","Invoiced"],["profit","Profit"]].map(([key,label])=><option key={key} value={key}>{label}</option>)}</select>
        <button className="editorial-button" disabled={!!editingId} onClick={()=>{setDescending(v=>!v);resetPage();}}>{descending?"Descending ↓":"Ascending ↑"}</button>
      </div>
      {/* Trips Table */}
      <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 20, overflowX: "auto" }}>
        <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 12, alignItems: "center",flexWrap:"wrap",gap:8 }}>
          <div>
            <h3 style={{ fontSize: 12, color: "var(--muted)", textTransform: "none", letterSpacing: 1 }}>Trip Records ({filteredTrips.length})</h3>
            <div style={{ fontSize: 10, color: "var(--faint)", marginTop: 2 }}>Duplicates detected by date + Container # — re-uploads safe</div>
          </div>
          <span style={{ fontSize: 12, color: "var(--muted)" }}>Total Profit: <span style={{ color: "var(--positive)" }}>{fmt(filteredTrips.reduce((s, t) => s + t.profit, 0))}</span></span>
        </div>
        <div className={"trip-table-wrap"+(editingId?" editing":"")}><table style={{ width: "100%", fontSize: 12, borderCollapse: "collapse", minWidth: 800 }}>
          <thead>
            <tr style={{ color: "var(--muted)", borderBottom: "1px solid rgba(var(--ink-rgb),0.08)" }}>
              {["DATE", "INV NO", "DESTINATION", "PLATE", "CONTAINER", "DRIVER ALLOW.", "MISC", "TOTAL", "INVOICED", "PROFIT", ""].map((h) => (
                <th key={h} style={{ textAlign: ["DRIVER ALLOW.", "MISC", "TOTAL", "INVOICED", "PROFIT"].includes(h) ? "right" : "left", padding: "6px 8px", whiteSpace: "nowrap" }}>{h}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {visibleTrips.map((t) => {
              const isEditing = editingId === t.id;
              if (isEditing) {
                const editTotal = (Number(editForm.sangu) || 0) + (Number(editForm.lainAmt) || 0);
                const editProfit = (Number(editForm.jual) || 0) - editTotal;
                const inputStyle = { width: "100%", padding: "4px 6px", fontSize: 11, background: "var(--raised)", border: "1px solid rgba(200,168,107,0.4)", borderRadius: 3, color: "var(--ink)" };
                return (
                  <tr key={t.id} style={{ borderBottom: "1px solid rgba(var(--ink-rgb),0.05)", background: "var(--raised)" }}>
                    <td style={{ padding: "6px 6px" }}><input type="date" value={editForm.date} onChange={(e) => setEditForm({ ...editForm, date: e.target.value })} style={inputStyle} /></td>
                    <td style={{ padding: "6px 6px" }}><input placeholder="Inv #" value={editForm.invNo} onChange={(e) => setEditForm({ ...editForm, invNo: e.target.value })} style={inputStyle} /></td>
                    <td style={{ padding: "6px 6px" }}><input placeholder="Destination" value={editForm.destination} onChange={(e) => setEditForm({ ...editForm, destination: e.target.value })} style={inputStyle} /></td>
                    <td style={{ padding: "6px 6px" }}><input placeholder="Plate" value={editForm.nopol} onChange={(e) => setEditForm({ ...editForm, nopol: e.target.value })} style={{ ...inputStyle, color: "var(--gold)" }} /></td>
                    <td style={{ padding: "6px 6px" }}><input placeholder="Container" value={editForm.contNo} onChange={(e) => setEditForm({ ...editForm, contNo: e.target.value })} style={inputStyle} /></td>
                    <td style={{ padding: "6px 6px" }}><input type="number" value={editForm.sangu} onChange={(e) => setEditForm({ ...editForm, sangu: e.target.value })} style={{ ...inputStyle, textAlign: "right" }} /></td>
                    <td style={{ padding: "6px 6px" }}>
                      <input placeholder="Label" value={editForm.lainLabel} onChange={(e) => setEditForm({ ...editForm, lainLabel: e.target.value })} style={{ ...inputStyle, marginBottom: 2 }} />
                      <input type="number" placeholder="Amount" value={editForm.lainAmt} onChange={(e) => setEditForm({ ...editForm, lainAmt: e.target.value })} style={{ ...inputStyle, textAlign: "right" }} />
                    </td>
                    <td style={{ padding: "6px 6px", textAlign: "right", color: "var(--muted)", fontSize: 11 }}>{fmt(editTotal)}</td>
                    <td style={{ padding: "6px 6px" }}><input type="number" value={editForm.jual} onChange={(e) => setEditForm({ ...editForm, jual: e.target.value })} style={{ ...inputStyle, textAlign: "right" }} /></td>
                    <td style={{ padding: "6px 6px", textAlign: "right", color: editProfit >= 0 ? "var(--positive)" : "var(--negative)", fontSize: 11 }}>{fmt(editProfit)}</td>
                    <td style={{ padding: "6px 4px", whiteSpace: "nowrap" }}>
                      <button onClick={() => saveEdit(t.id)} style={{ background: "var(--positive)", border: "none", color: "var(--on-solid)", fontSize: 11, padding: "4px 8px", borderRadius: 3, marginRight: 4, cursor: "pointer", fontWeight: 600 }} title="Save">✓</button>
                      <button onClick={cancelEdit} style={{ background: "transparent", border: "1px solid rgba(var(--ink-rgb),0.15)", color: "var(--muted)", fontSize: 11, padding: "3px 8px", borderRadius: 3, cursor: "pointer" }} title="Cancel">✕</button>
                    </td>
                  </tr>
                );
              }
              return (
                <tr key={t.id} style={{ borderBottom: "1px solid rgba(var(--ink-rgb),0.05)" }}>
                  <td style={{ padding: "8px 8px", whiteSpace: "nowrap" }}>{t.date}</td>
                  <td style={{ padding: "8px 8px", color: t.invNo ? "var(--muted)" : "var(--faint)", fontSize: 11, fontStyle: t.invNo ? "normal" : "italic" }}>{t.invNo || "—"}</td>
                  <td style={{ padding: "8px 8px" }}>{t.destination}</td>
                  <td style={{ padding: "8px 8px" }}><span style={{ background:"rgba(96,165,250,0.12)", color:"var(--blue)", padding:"2px 7px", borderRadius:3, fontFamily:"monospace", fontSize:11, fontWeight:700 }}>{t.nopol}</span></td>
                  <td style={{ padding: "8px 8px", color: "var(--muted)", fontSize: 11 }}>{t.contNo}</td>
                  <td style={{ padding: "8px 8px", textAlign: "right" }}>{fmt(t.sangu)}</td>
                  <td style={{ padding: "8px 8px", textAlign: "right" }}>
                    {t.lainLabel && <details className="trip-misc"><summary>Details</summary>{t.lainLabel}</details>}
                    {fmt(t.lainAmt)}
                  </td>
                  <td style={{ padding: "8px 8px", textAlign: "right" }}>{fmt(t.total)}</td>
                  <td style={{ padding: "8px 8px", textAlign: "right" }}>{fmt(t.jual)}</td>
                  <td style={{ padding: "8px 8px", textAlign: "right", color: t.profit >= 0 ? "var(--positive)" : "var(--negative)" }}>{fmt(t.profit)}</td>
                  <td style={{ padding: "8px 4px", whiteSpace: "nowrap" }}>
                    <button onClick={() => startEdit(t)} style={{ background: "transparent", border: "1px solid rgba(200,168,107,0.3)", color: "var(--gold)", fontSize: 11, padding: "3px 8px", borderRadius: 3, marginRight: 4, cursor: "pointer" }} title="Edit">Edit</button>
                    <button onClick={() => deleteTrip(t.id)} style={{ background: "transparent", border: "1px solid rgba(248,113,113,0.3)", color: "var(--negative)", fontSize: 11, padding: "3px 8px", borderRadius: 3, cursor: "pointer" }} title="Delete">Del</button>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table></div>
        {editingId && <div className="trip-mobile"><section className="editorial-kpi mobile-trip-editor" aria-label="Edit Trip"><h3>Edit Trip</h3><div className="mobile-edit-fields">{[["date","Date","date"],["invNo","Invoice Number","text"],["destination","Destination","text"],["nopol","Truck Plate","text"],["contNo","Container Number","text"],["sangu","Driver Allowance (Rp)","number"],["lainLabel","Miscellaneous Description","text"],["lainAmt","Miscellaneous Amount (Rp)","number"],["jual","Invoiced Amount (Rp)","number"]].map(([key,label,type])=><label key={key}>{label}<input type={type} inputMode={type==="number"?"decimal":undefined} value={editForm[key]??""} onChange={e=>setEditForm(prev=>({...prev,[key]:e.target.value}))}/></label>)}</div><div className="trip-card-fields"><div><span className="editorial-caption">Total Cost</span><div>{fmt((Number(editForm.sangu)||0)+(Number(editForm.lainAmt)||0))}</div></div><div><span className="editorial-caption">Profit</span><div>{fmt((Number(editForm.jual)||0)-(Number(editForm.sangu)||0)-(Number(editForm.lainAmt)||0))}</div></div></div><div className="editorial-toolbar"><button type="button" className="editorial-button" onClick={cancelEdit}>Cancel</button><button type="button" className="editorial-button mobile-save" onClick={()=>saveEdit(editingId)}>Save Trip</button></div></section></div>}
        {!editingId && <div className="trip-mobile">{visibleTrips.map(t=><article key={t.id} className="editorial-kpi"><strong>{t.destination}</strong><div className="editorial-caption">{t.date} · {t.invNo || "No Invoice"} · {t.nopol}</div><div>{t.contNo || "No Container"}</div><div className="trip-card-fields">{[["Driver Allowance",t.sangu],["Miscellaneous",t.lainAmt],["Total Cost",t.total],["Invoiced",t.jual],["Profit",t.profit]].map(([label,amount])=><div key={label}><div className="editorial-caption">{label}</div><strong style={{color:label==="Profit"?(amount>=0?"var(--positive)":"var(--negative)"):"var(--ink)"}}>{fmt(amount)}</strong></div>)}</div>{t.lainLabel && <details><summary>Miscellaneous Details</summary>{t.lainLabel}</details>}<div className="editorial-toolbar"><button className="editorial-button" onClick={()=>startEdit(t)}>Edit</button><button className="editorial-button" onClick={()=>deleteTrip(t.id)}>Delete</button></div></article>)}</div>}
        {!visibleTrips.length && <p className="editorial-caption" style={{padding:20}}>No matching trips.</p>}
        <div className="editorial-toolbar" style={{justifyContent:"space-between"}}><span className="editorial-caption">{filteredTrips.length ? (currentPage-1)*pageSize+1 : 0}–{Math.min(currentPage*pageSize,filteredTrips.length)} of {filteredTrips.length}</span><div className="editorial-toolbar"><select aria-label="Trips per Page" disabled={!!editingId} value={pageSize} onChange={e=>{setPageSize(Number(e.target.value));resetPage();}}>{[25,50,100].map(n=><option key={n} value={n}>{n} / Page</option>)}</select><button className="editorial-button" disabled={currentPage<=1 || !!editingId} onClick={()=>setPage(currentPage-1)}>Previous</button><span>{currentPage} / {pageCount}</span><button className="editorial-button" disabled={currentPage>=pageCount || !!editingId} onClick={()=>setPage(currentPage+1)}>Next</button></div></div>
      </div>
    </div>
  );
}

// ── EXPENSES ──────────────────────────────────────────────────────────────────
function Expenses({ expenses, setExpenses, trucks, pettyHolders, setPettyTopups, pettyTopups, setKas, kas, showToast, guardedDelete, logActivity }) {
  const isMobile = useIsMobile();
  const [expenseType, setExpenseType] = useState("truck"); // "truck" | "overhead" | "petty"
  const [filter, setFilter] = useState("all");
  const [sourceFilter, setSourceFilter] = useState("all");
  const [showAddForm, setShowAddForm] = useState(false);
  const [form, setForm] = useState({
    date: today(),
    category: "Fuel",
    description: "",
    amount: "",
    truck: localStorage.getItem("kkLastPlate") || trucks[0] || "",
    vendor: "",
    holderId: "",
    expenseType: "truck",
  });
  const [editingId, setEditingId] = useState(null);
  const [editForm, setEditForm] = useState({});

  // Period filter
  const [filterPeriod, setFilterPeriod] = useState("all"); // "all"|"this-month"|"last-month"|"this-quarter"|"custom"
  const [dateFrom, setDateFrom] = useState("");
  const [dateTo, setDateTo] = useState("");

  const getPeriodBounds = (period) => {
    const t = today();
    const [y, m] = t.split('-').map(Number);
    if (period === 'this-month') return { from: `${y}-${String(m).padStart(2,'0')}-01`, to: t };
    if (period === 'last-month') {
      const lm = m === 1 ? 12 : m - 1;
      const ly = m === 1 ? y - 1 : y;
      const lastDay = new Date(y, m - 1, 0).getDate();
      return { from: `${ly}-${String(lm).padStart(2,'0')}-01`, to: `${ly}-${String(lm).padStart(2,'0')}-${lastDay}` };
    }
    if (period === 'this-quarter') {
      const qStart = Math.floor((m - 1) / 3) * 3 + 1;
      return { from: `${y}-${String(qStart).padStart(2,'0')}-01`, to: t };
    }
    return { from: '', to: '' };
  };

  const selectPeriod = (period) => {
    setFilterPeriod(period);
    if (period !== 'custom') {
      const bounds = getPeriodBounds(period);
      setDateFrom(bounds.from);
      setDateTo(bounds.to);
    }
  };

  const effectiveFrom = filterPeriod === 'all' ? '' : filterPeriod === 'custom' ? dateFrom : getPeriodBounds(filterPeriod).from;
  const effectiveTo   = filterPeriod === 'all' ? '' : filterPeriod === 'custom' ? dateTo   : getPeriodBounds(filterPeriod).to;

  const inDateRange = (dateStr) => {
    if (!dateStr) return !effectiveFrom && !effectiveTo;
    if (effectiveFrom && dateStr < effectiveFrom) return false;
    if (effectiveTo   && dateStr > effectiveTo)   return false;
    return true;
  };

  const switchType = (type) => {
    setExpenseType(type);
    setForm({
      ...form,
      expenseType: type,
      category: type === "truck" ? "Fuel" : type === "overhead" ? "Salary" : "Petty Cash",
      holderId: "",
    });
  };

  const addExpense = () => {
    if (!form.description || !form.amount) { showToast("Fill in Description and Amount", "error"); return; }
    if (form.expenseType === "truck" && !form.truck) { showToast("Select a truck", "error"); return; }
    if (form.expenseType === "petty" && !form.holderId) { showToast("Select a petty cash holder", "error"); return; }
    const entry = {
      id: genId(),
      date: form.date,
      category: form.category,
      description: form.description,
      amount: Number(form.amount),
      expenseType: form.expenseType,
      truck:    form.expenseType === "truck"     ? form.truck    : "",
      vendor:   form.expenseType === "overhead"  ? form.vendor   : "",
      holderId: form.expenseType === "petty"     ? form.holderId : "",
    };
    setExpenses([...expenses, entry]);
    logActivity("add", "expense", `${form.expenseType} — ${form.description}`);

    // If petty cash — also create a top-up entry (money going to holder)
    // AND a cash ledger entry
    if (form.expenseType === "petty") {
      const holder = pettyHolders.find((h) => h.id === form.holderId);
      const kasId = genId();
      const topup = { id: genId(), kasId, holderId: form.holderId, date: form.date, amount: Number(form.amount), note: form.description };
      setPettyTopups([...pettyTopups, topup]);
      setKas([...kas, { id: kasId, date: form.date, description: `Petty cash — ${holder?.name || "holder"}${form.description ? ": " + form.description : ""}`, amount: Number(form.amount), type: "out" }]);
      showToast(`Petty cash recorded for ${holder?.name || "holder"} + added to cash ledger!`);
    } else {
      // Truck and overhead expenses are paid from main cash balance
      const label = form.expenseType === "truck"
        ? `Truck expense — ${form.truck}${form.description ? ": " + form.description : ""}`
        : `Overhead — ${form.description}${form.vendor ? " (" + form.vendor + ")" : ""}`;
      setKas([...kas, { id: genId(), date: form.date, description: label, amount: Number(form.amount), type: "out" }]);
      showToast(`${form.expenseType === "truck" ? "Truck" : "Overhead"} expense recorded + deducted from cash!`);
    }

    if (form.expenseType === "truck" && form.truck) localStorage.setItem("kkLastPlate", form.truck);
    setForm({ ...form, description: "", amount: "", vendor: "", holderId: "" });
    setShowAddForm(false);
  };

  const deleteExpense = (id) => {
    const exp = expenses.find((e) => e.id === id);
    guardedDelete(`Delete expense: ${exp?.description || "this expense"}?`, () => {
      setExpenses(expenses.filter((e) => e.id !== id));
      logActivity("delete", "expense", `${exp?.expenseType || "expense"} — ${exp?.description || ""}`);
      showToast("Expense deleted");
    });
  };

  const startEdit = (exp) => {
    setEditingId(exp.id);
    setEditForm({
      date: exp.date || "",
      category: exp.category || "Other",
      description: exp.description || "",
      amount: exp.amount || 0,
      expenseType: exp.expenseType || "truck",
      truck: exp.truck || "",
      vendor: exp.vendor || "",
    });
  };

  const cancelEdit = () => { setEditingId(null); setEditForm({}); };

  const saveEdit = (id) => {
    const isOverhead = editForm.expenseType === "overhead";
    setExpenses(expenses.map((e) => e.id === id ? {
      ...e,
      date: editForm.date,
      category: editForm.category,
      description: editForm.description,
      amount: Number(editForm.amount) || 0,
      expenseType: editForm.expenseType,
      truck: isOverhead ? "" : editForm.truck,
      vendor: isOverhead ? editForm.vendor : "",
    } : e));
    setEditingId(null);
    setEditForm({});
    showToast("Expense updated!");
  };

  // ── Filtered data for chart + analysis ─────────────────────────────────────
  const dateFiltered = expenses.filter((e) => inDateRange(e.date));
  const truckTotal = dateFiltered.filter((e) => (e.expenseType || "truck") === "truck").reduce((s, e) => s + (Number(e.amount) || 0), 0);
  const overheadTotal = dateFiltered.filter((e) => e.expenseType === "overhead").reduce((s, e) => s + (Number(e.amount) || 0), 0);
  const driverTotal = dateFiltered.filter((e) => e.expenseType === "driver").reduce((s, e) => s + (Number(e.amount) || 0), 0);
  const grandTotal = truckTotal + overheadTotal + driverTotal;
  const periodLabel = filterPeriod === 'all' ? 'All time' : filterPeriod === 'custom' ? `${effectiveFrom || 'earliest'} → ${effectiveTo || 'today'}` : filterPeriod.replace(/-/g, ' ').replace(/\b\w/g, c => c.toUpperCase());

  // Aggregate by category for pie chart — now matches grandTotal's scope
  // (Truck + Overhead + Driver), so every expense counts and percentages
  // sum to exactly 100%.
  const byCategory = {};
  for (const e of dateFiltered) {
    byCategory[e.category] = (byCategory[e.category] || 0) + (Number(e.amount) || 0);
  }
  const sourceFiltered = sourceFilter === "import"
    ? dateFiltered.filter((e) => e.source === "import")
    : sourceFilter === "manual"
    ? dateFiltered.filter((e) => e.source !== "import")
    : dateFiltered;
  const filtered = (filter === "all" ? sourceFiltered : sourceFiltered.filter((e) => (e.expenseType || "truck") === filter)).sort((a, b) => a.date.localeCompare(b.date));
  const categories = expenseType === "truck" ? TRUCK_CATEGORIES : expenseType === "overhead" ? OVERHEAD_CATEGORIES : ["Petty Cash"];

  return (
    <div>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
        <h2 style={{ fontFamily: "'Newsreader', Georgia, serif", fontSize: 20, color: "var(--ink)", letterSpacing: 0.3, fontWeight: 700 }}>Expenses</h2>
        <button onClick={() => setShowAddForm(!showAddForm)} style={{ background: showAddForm ? "transparent" : "var(--gold)", color: showAddForm ? "var(--muted)" : "var(--on-accent)", border: showAddForm ? "1px solid rgba(var(--ink-rgb),0.15)" : "none", padding: "9px 18px", borderRadius: 5, fontSize: 12, fontWeight: 700, cursor: "pointer" }}>
          {showAddForm ? "✕ Cancel" : "+ New Expense"}
        </button>
      </div>

      <p className="editorial-caption">Recorded expense categories and payment activity. Expense ledger totals are not statutory profit and loss.</p>
      {/* Period Filter */}
      <div style={{ background: "var(--panel)", border: "1px solid rgba(200,168,107,0.3)", borderRadius: 8, padding: 16, marginBottom: 20 }}>
        <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 12 }}>
          <div style={{ fontSize: 12, color: "var(--gold)", fontWeight: 600, textTransform: "none", letterSpacing: 0.5 }}>Period Filter</div>
          <div style={{ fontSize: 11, color: "var(--muted)" }}>{periodLabel} · {dateFiltered.length} entries</div>
        </div>
        <div style={{ display: "flex", gap: 6, marginTop: 12, flexWrap: "wrap", alignItems: "center" }}>
          {[
            { key: "all",          label: "All Time" },
            { key: "this-month",   label: "This Month" },
            { key: "last-month",   label: "Last Month" },
            { key: "this-quarter", label: "This Quarter" },
            { key: "custom",       label: "Custom" },
          ].map((p) => (
            <button key={p.key} onClick={() => selectPeriod(p.key)} style={{
              background: filterPeriod === p.key ? "var(--gold)" : "var(--raised)",
              color: filterPeriod === p.key ? "var(--panel)" : "var(--muted)",
              border: `1px solid ${filterPeriod === p.key ? "var(--gold)" : "rgba(var(--ink-rgb),0.12)"}`,
              padding: "5px 12px", borderRadius: 20, fontSize: 11, fontWeight: 600, cursor: "pointer"
            }}>
              {p.label}
            </button>
          ))}
          {filterPeriod === 'custom' && (
            <>
              <input type="date" value={dateFrom} onChange={(e) => { setDateFrom(e.target.value); setFilterPeriod("custom"); }} style={{ width: 130, padding: "5px 8px", fontSize: 11 }} />
              <span style={{ color: "var(--muted)" }}>→</span>
              <input type="date" value={dateTo} onChange={(e) => { setDateTo(e.target.value); setFilterPeriod("custom"); }} style={{ width: 130, padding: "5px 8px", fontSize: 11 }} />
            </>
          )}
        </div>
      </div>

      {/* Summary cards */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(160px, 1fr))", gap: 16, marginBottom: 20 }}>
        <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 18 }}>
          <div style={{ fontSize: 11, color: "var(--muted)", marginBottom: 4 }}>Truck / Operational</div>
          <div style={{ fontSize: 18, color: "var(--orange)" }}>{fmt(truckTotal)}</div>
        </div>
        <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 18 }}>
          <div style={{ fontSize: 11, color: "var(--muted)", marginBottom: 4 }}>Overhead</div>
          <div style={{ fontSize: 18, color: "var(--pink)" }}>{fmt(overheadTotal)}</div>
        </div>
        <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 18 }}>
          <div style={{ fontSize: 11, color: "var(--muted)", marginBottom: 4 }}>Driver / Allowance</div>
          <div style={{ fontSize: 18, color: "var(--purple)" }}>{fmt(driverTotal)}</div>
        </div>
        <div style={{ background: "var(--panel)", border: "1px solid rgba(200,168,107,0.3)", borderRadius: 8, padding: 18 }}>
          <div style={{ fontSize: 11, color: "var(--muted)", marginBottom: 4 }}>Petty Cash Top-Ups</div>
          <div style={{ fontSize: 18, color: "var(--gold)" }}>{fmt(dateFiltered.filter(e => e.expenseType === "petty").reduce((s, e) => s + (Number(e.amount) || 0), 0))}</div>
        </div>
        <div style={{ background: "var(--panel)", border: "1px solid rgba(248,113,113,0.3)", borderRadius: 8, padding: 18 }}>
          <div style={{ fontSize: 11, color: "var(--muted)", marginBottom: 4 }}>Total Expenses</div>
          <div style={{ fontSize: 18, color: "var(--negative)", fontWeight: 600 }}>{fmt(grandTotal)}</div>
        </div>
      </div>


      {/* Shared proportional expense breakdown */}
      {Object.keys(byCategory).length > 0 && <ExpenseBreakdownChart byCategory={byCategory} marginBottom={20} />}

      {/* Add Expense Form — only when open */}
      {showAddForm && (
      <>
      {/* Type toggle */}
      <div style={{ display: "flex", gap: 8, marginBottom: 16, flexWrap: "wrap" }}>
        <button onClick={() => switchType("truck")} style={{ background: expenseType === "truck" ? "var(--orange)" : "var(--raised)", color: expenseType === "truck" ? "var(--page)" : "var(--muted)", border: `1px solid ${expenseType === "truck" ? "var(--orange)" : "rgba(var(--ink-rgb),0.12)"}`, padding: "8px 18px", borderRadius: 4, fontSize: 12, fontWeight: 600, cursor: "pointer" }}>
          Truck Expense
        </button>
        <button onClick={() => switchType("overhead")} style={{ background: expenseType === "overhead" ? "var(--pink)" : "var(--raised)", color: expenseType === "overhead" ? "#fff" : "var(--muted)", border: `1px solid ${expenseType === "overhead" ? "var(--pink)" : "rgba(var(--ink-rgb),0.12)"}`, padding: "8px 18px", borderRadius: 4, fontSize: 12, fontWeight: 600, cursor: "pointer" }}>
          Overhead Expense
        </button>
        <button onClick={() => switchType("petty")} style={{ background: expenseType === "petty" ? "var(--gold)" : "var(--raised)", color: expenseType === "petty" ? "var(--page)" : "var(--muted)", border: `1px solid ${expenseType === "petty" ? "var(--gold)" : "rgba(var(--ink-rgb),0.12)"}`, padding: "8px 18px", borderRadius: 4, fontSize: 12, fontWeight: 600, cursor: "pointer" }}>
          Petty Cash Top-Up
        </button>
        <button onClick={() => switchType("driver")} style={{ background: expenseType === "driver" ? "rgba(13,30,48,0.8)" : "var(--raised)", color: expenseType === "driver" ? "var(--gold)" : "var(--muted)", border: `1px solid ${expenseType === "driver" ? "var(--gold)" : "rgba(var(--ink-rgb),0.12)"}`, padding: "8px 18px", borderRadius: 4, fontSize: 12, fontWeight: 600, cursor: "pointer" }}>
          Driver Costs
        </button>
      </div>

      <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 20, marginBottom: 20 }}>
        <h3 style={{ fontSize: 12, color: "var(--muted)", marginBottom: 14, textTransform: "none", letterSpacing: 1 }}>
          Add {expenseType === "truck" ? "Truck" : expenseType === "overhead" ? "Overhead" : expenseType === "driver" ? "Driver Cost" : "Petty Cash Top-Up"}
        </h3>
        {expenseType === "driver" ? (
          <div style={{ color: "var(--muted)", fontSize: 13, padding: "12px 0" }}>
            Driver costs are recorded automatically when you import a monthly CSV. They cannot be added manually.
          </div>
        ) : (
        <>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(160px, 1fr))", gap: 12 }}>
          <div><label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>Date</label><input type="date" value={form.date} onChange={(e) => setForm({ ...form, date: e.target.value })} /></div>
          <div>
            <label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>Category</label>
            <select value={form.category} onChange={(e) => setForm({ ...form, category: e.target.value })}>
              {categories.map((c) => <option key={c}>{c}</option>)}
            </select>
          </div>
          <div>
            <label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>DESCRIPTION *</label>
            <input placeholder={expenseType === "truck" ? "e.g. spare parts, fuel, repairs" : "e.g. Driver salary - month, Office rent"} value={form.description} onChange={(e) => setForm({ ...form, description: e.target.value })} />
          </div>
          <div><label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>AMOUNT (Rp) *</label><input type="number" placeholder="250000" value={form.amount} onChange={(e) => setForm({ ...form, amount: e.target.value })} /></div>
          {expenseType === "truck" ? (
            <div>
              <label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>TRUCK *</label>
              <select value={form.truck} onChange={(e) => setForm({ ...form, truck: e.target.value })}>
                {trucks.map((t) => <option key={t}>{t}</option>)}
              </select>
            </div>
          ) : expenseType === "overhead" ? (
            <div>
              <label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>Vendor / Paid To</label>
              <input placeholder="e.g. John Smith, PLN, Indihome" value={form.vendor} onChange={(e) => setForm({ ...form, vendor: e.target.value })} />
            </div>
          ) : (
            <div>
              <label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>PETTY CASH HOLDER *</label>
              <select value={form.holderId} onChange={(e) => setForm({ ...form, holderId: e.target.value })}>
                <option value="">— Select Holder —</option>
                {pettyHolders.filter((h) => h.active).map((h) => <option key={h.id} value={h.id}>{h.name}</option>)}
              </select>
            </div>
          )}
        </div>
        <button onClick={addExpense} style={{ marginTop: 14, background: "var(--gold)", color: "var(--on-accent)", border: "none", padding: "10px 24px", borderRadius: 4, fontWeight: 600, fontSize: 13, cursor: "pointer" }}>
          + Record {expenseType === "truck" ? "Truck" : expenseType === "overhead" ? "Overhead" : "Petty Cash"} Expense
        </button>
        </>
        )}
      </div>
      </>
      )}

      <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 20 }}>
        <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 12, alignItems: "center", flexWrap: "wrap", gap: 8 }}>
          <h3 style={{ fontSize: 12, color: "var(--muted)", textTransform: "none", letterSpacing: 1 }}>All Expenses ({filtered.length})</h3>
          <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
            <div style={{ display: "flex", gap: 4, marginRight: 8 }}>
              {[{ key: "all", label: "All Sources" }, { key: "import", label: "From Import" }, { key: "manual", label: "Manual" }].map((f) => (
                <button key={f.key} onClick={() => setSourceFilter(f.key)} style={{ background: sourceFilter === f.key ? "var(--gold)" : "transparent", color: sourceFilter === f.key ? "#fff" : "var(--muted)", border: "1px solid rgba(var(--ink-rgb),0.08)", padding: "4px 10px", borderRadius: 3, fontSize: 11, cursor: "pointer" }}>
                  {f.label}
                </button>
              ))}
            </div>
            {[{ key: "all", label: "All" }, { key: "truck", label: "Truck" }, { key: "overhead", label: "Overhead" }].map((f) => (
              <button key={f.key} onClick={() => setFilter(f.key)} style={{ background: filter === f.key ? "var(--gold)" : "transparent", color: filter === f.key ? "var(--panel)" : "var(--muted)", border: "1px solid rgba(var(--ink-rgb),0.08)", padding: "4px 10px", borderRadius: 3, fontSize: 11, cursor: "pointer" }}>
                {f.label}
              </button>
            ))}
          </div>
        </div>
        <div style={{ overflowX: "auto" }}>
        <table className="mobile-expense-table" role="table" style={{ width: "100%", fontSize: 12, borderCollapse: "collapse", minWidth: 700 }}>
          <thead>
            <tr style={{ color: "var(--muted)", borderBottom: "1px solid rgba(var(--ink-rgb),0.08)" }}>
              {["DATE", "TYPE", "CATEGORY", "DESCRIPTION", "TRUCK / VENDOR / HOLDER", "AMOUNT", ""].map((h) => (
                <th key={h} style={{ textAlign: h === "AMOUNT" ? "right" : "left", padding: "6px 8px", whiteSpace: "nowrap" }}>{h}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {filtered.map((e) => {
              const isEditing = editingId === e.id;
              if (isEditing) {
                const isOverheadEdit = editForm.expenseType === "overhead";
                const editCategories = isOverheadEdit ? OVERHEAD_CATEGORIES : TRUCK_CATEGORIES;
                const inputStyle = { width: "100%", padding: "4px 6px", fontSize: 11, background: "var(--raised)", border: "1px solid rgba(200,168,107,0.4)", borderRadius: 3, color: "var(--ink)" };
                return (
                  <tr key={e.id} style={{ borderBottom: "1px solid rgba(var(--ink-rgb),0.05)", background: "var(--raised)" }}>
                    <td style={{ padding: "6px 6px" }}><input type="date" value={editForm.date} onChange={(ev) => setEditForm({ ...editForm, date: ev.target.value })} style={inputStyle} /></td>
                    <td style={{ padding: "6px 6px" }}>
                      <select value={editForm.expenseType} onChange={(ev) => setEditForm({ ...editForm, expenseType: ev.target.value, category: ev.target.value === "overhead" ? "Salary" : "Fuel" })} style={inputStyle}>
                        <option value="truck">Truck</option>
                        <option value="overhead">Overhead</option>
                      </select>
                    </td>
                    <td style={{ padding: "6px 6px" }}>
                      <select value={editForm.category} onChange={(ev) => setEditForm({ ...editForm, category: ev.target.value })} style={inputStyle}>
                        {editCategories.map((c) => <option key={c}>{c}</option>)}
                      </select>
                    </td>
                    <td style={{ padding: "6px 6px" }}><input placeholder="Description" value={editForm.description} onChange={(ev) => setEditForm({ ...editForm, description: ev.target.value })} style={inputStyle} /></td>
                    <td style={{ padding: "6px 6px" }}>
                      {isOverheadEdit ? (
                        <input placeholder="Vendor" value={editForm.vendor} onChange={(ev) => setEditForm({ ...editForm, vendor: ev.target.value })} style={inputStyle} />
                      ) : (
                        <select value={editForm.truck} onChange={(ev) => setEditForm({ ...editForm, truck: ev.target.value })} style={inputStyle}>
                          <option value="">— Truck —</option>
                          {trucks.map((t) => <option key={t}>{t}</option>)}
                        </select>
                      )}
                    </td>
                    <td style={{ padding: "6px 6px" }}><input type="number" value={editForm.amount} onChange={(ev) => setEditForm({ ...editForm, amount: ev.target.value })} style={{ ...inputStyle, textAlign: "right" }} /></td>
                    <td style={{ padding: "6px 4px", whiteSpace: "nowrap" }}>
                      <button onClick={() => saveEdit(e.id)} style={{ background: "var(--positive)", border: "none", color: "var(--on-solid)", fontSize: 11, padding: "4px 8px", borderRadius: 3, marginRight: 4, cursor: "pointer", fontWeight: 600 }} title="Save">✓</button>
                      <button onClick={cancelEdit} style={{ background: "transparent", border: "1px solid rgba(var(--ink-rgb),0.15)", color: "var(--muted)", fontSize: 11, padding: "3px 8px", borderRadius: 3, cursor: "pointer" }} title="Cancel">✕</button>
                    </td>
                  </tr>
                );
              }
              const isOverhead = e.expenseType === "overhead";
              return (
                <tr key={e.id} style={{ borderBottom: "1px solid rgba(var(--ink-rgb),0.05)" }}>
                  <td style={{ padding: "8px 8px", whiteSpace: "nowrap" }}>{e.date}</td>
                  <td style={{ padding: "8px 8px" }}>
                    {(() => {
                      const isDriver = e.expenseType === "driver";
                      const isPetty = e.expenseType === "petty";
                      const bg = isDriver ? "rgba(var(--ink-rgb),0.06)" : isPetty ? "rgba(200,168,107,0.13)" : isOverhead ? "#7C8B6722" : "rgba(var(--ink-rgb),0.06)";
                      const col = isDriver ? "var(--ink)" : isPetty ? "var(--gold-text)" : isOverhead ? "var(--muted)" : "var(--ink)";
                      const label = isDriver ? "Driver" : isPetty ? "Petty Cash" : isOverhead ? "Overhead" : "Truck";
                      return <span className="tag" style={{ background: bg, color: col, border: `1px solid color-mix(in srgb, ${col} 27%, transparent)` }}>{label}</span>;
                    })()}
                  </td>
                  <td style={{ padding: "8px 8px" }}>
                    <span className="tag" style={{ background: "color-mix(in srgb, " + (CAT_COLOR[e.category] || "#6b7280") + " 13%, transparent)", color: CAT_COLOR[e.category] || "var(--muted)", border: `1px solid color-mix(in srgb, ${CAT_COLOR[e.category] || "#6b7280"} 27%, transparent)` }}>
                      {e.category}
                    </span>
                  </td>
                  <td style={{ padding: "8px 8px", whiteSpace: "nowrap" }}>{e.description}</td>
                  <td style={{ padding: "8px 8px", whiteSpace: "nowrap" }}>
                    {e.expenseType === "petty"
                      ? <span style={{ color: "var(--gold)" }}>{pettyHolders.find(h => h.id === e.holderId)?.name || "—"}</span>
                      : isOverhead ? <span style={{ color: "var(--muted)" }}>{e.vendor || "—"}</span> : <span style={{ background:"rgba(96,165,250,0.12)", color:"var(--blue)", padding:"2px 7px", borderRadius:3, fontFamily:"monospace", fontSize:11, fontWeight:700 }}>{e.truck || "—"}</span>}
                  </td>
                  <td style={{ padding: "8px 8px", textAlign: "right", color: "var(--negative)", whiteSpace: "nowrap" }}>{fmt(e.amount)}</td>
                  <td style={{ padding: "8px 4px", whiteSpace: "nowrap" }}>
                    {(() => {
                      const holder = pettyHolders.find(h => h.id === e.holderId);
                      const activeHolder = pettyHolders.find(h => h.active);
                      if (holder) {
                        return (
                          <button
                            onClick={() => setExpenses(expenses.map(x => x.id === e.id ? { ...x, holderId: "" } : x))}
                            style={{ background: "rgba(200,168,107,0.13)", border: "1px solid rgba(200,168,107,0.4)", color: "var(--gold)", fontSize: 10, padding: "2px 6px", borderRadius: 3, marginRight: 4, cursor: "pointer" }}
                            title="Remove petty cash attribution"
                          >
                            {holder.name} ✓
                          </button>
                        );
                      }
                      return (
                        <button
                          onClick={() => { if (activeHolder) setExpenses(expenses.map(x => x.id === e.id ? { ...x, holderId: activeHolder.id } : x)); }}
                          style={{ background: "transparent", border: "1px solid rgba(var(--ink-rgb),0.12)", color: "var(--faint)", fontSize: 10, padding: "2px 6px", borderRadius: 3, marginRight: 4, cursor: "pointer" }}
                          title="Attribute to petty cash"
                        >
                          + Petty
                        </button>
                      );
                    })()}
                    <button onClick={() => startEdit(e)} style={{ background: "transparent", border: "1px solid rgba(200,168,107,0.3)", color: "var(--gold)", fontSize: 11, padding: "3px 8px", borderRadius: 3, marginRight: 4, cursor: "pointer" }} title="Edit">Edit</button>
                    <button onClick={() => deleteExpense(e.id)} style={{ background: "transparent", border: "1px solid rgba(248,113,113,0.3)", color: "var(--negative)", fontSize: 11, padding: "3px 8px", borderRadius: 3, cursor: "pointer" }} title="Delete">Del</button>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
        </div>
      </div>
    </div>
  );
}


// ── CASH  ────────────────────────────────────────────────────────────────
function Kas({ kas, setKas, showToast, kasBalance, guardedDelete, logActivity }) {
  const isMobile = useIsMobile();
  const [form, setForm] = useState({ date: today(), description: "", amount: "", type: "in" });
  const [showAddForm, setShowAddForm] = useState(false);

  // Period filter
  const [kasFilter, setKasFilter] = useState("all");
  const [kasFrom, setKasFrom] = useState("");
  const [kasTo, setKasTo] = useState("");

  const getKasPeriodBounds = (period) => {
    const t = today();
    const [y, m] = t.split('-').map(Number);
    if (period === 'this-month') return { from: `${y}-${String(m).padStart(2,'0')}-01`, to: t };
    if (period === 'last-month') {
      const lm = m === 1 ? 12 : m - 1;
      const ly = m === 1 ? y - 1 : y;
      const lastDay = new Date(y, m - 1, 0).getDate();
      return { from: `${ly}-${String(lm).padStart(2,'0')}-01`, to: `${ly}-${String(lm).padStart(2,'0')}-${lastDay}` };
    }
    if (period === 'this-quarter') {
      const qStart = Math.floor((m - 1) / 3) * 3 + 1;
      return { from: `${y}-${String(qStart).padStart(2,'0')}-01`, to: t };
    }
    return { from: '', to: '' };
  };

  const selectKasPeriod = (period) => {
    setKasFilter(period);
    if (period !== 'custom') {
      const bounds = getKasPeriodBounds(period);
      setKasFrom(bounds.from);
      setKasTo(bounds.to);
    }
  };

  const effectiveKasFrom = kasFilter === 'all' ? '' : kasFilter === 'custom' ? kasFrom : getKasPeriodBounds(kasFilter).from;
  const effectiveKasTo   = kasFilter === 'all' ? '' : kasFilter === 'custom' ? kasTo   : getKasPeriodBounds(kasFilter).to;

  const addKas = () => {
    if (!form.description || !form.amount) { showToast("Fill in Description and Amount", "error"); return; }
    setKas([...kas, { ...form, id: genId(), amount: Number(form.amount) }]);
    logActivity("add", "cash", form.description);
    setForm({ ...form, description: "", amount: "" });
    showToast("Cash entry added!");
  };

  let running = 0;
  const rows = [...kas].sort((a, b) => a.date.localeCompare(b.date)).map((k) => {
    running += k.type === "in" ? k.amount : -k.amount;
    return { ...k, balance: running };
  });

  const filteredRows = kasFilter === 'all'
    ? rows
    : rows.filter((k) => {
        if (effectiveKasFrom && k.date < effectiveKasFrom) return false;
        if (effectiveKasTo   && k.date > effectiveKasTo)   return false;
        return true;
      });

  const periodCashIn  = filteredRows.filter(k => k.type === "in").reduce((s, k) => s + (Number(k.amount) || 0), 0);
  const periodCashOut = filteredRows.filter(k => k.type === "out").reduce((s, k) => s + (Number(k.amount) || 0), 0);

  return (
    <div>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
        <h2 style={{ fontFamily: "'Newsreader', Georgia, serif", fontSize: 20, color: "var(--ink)", letterSpacing: 0.3, fontWeight: 700 }}>Cash Ledger</h2>
        <button onClick={() => setShowAddForm(!showAddForm)} style={{ background: showAddForm ? "transparent" : "var(--gold)", color: showAddForm ? "var(--muted)" : "var(--on-accent)", border: showAddForm ? "1px solid rgba(var(--ink-rgb),0.15)" : "none", padding: "9px 18px", borderRadius: 5, fontSize: 12, fontWeight: 700, cursor: "pointer" }}>
          {showAddForm ? "✕ Cancel" : "+ New Entry"}
        </button>
      </div>

      {/* All-time cash summary strip */}
      <div style={{ display:"flex", flexDirection: isMobile ? "column" : "row", background:"var(--panel)", borderRadius:8, border:"1px solid rgba(var(--ink-rgb),0.08)", overflow:"hidden", marginBottom: kasFilter !== 'all' ? 0 : 16 }}>
        <div style={{ flex:1, padding:"14px 18px", borderRight: isMobile ? "none" : "1px solid rgba(var(--ink-rgb),0.08)", borderBottom: isMobile ? "1px solid rgba(var(--ink-rgb),0.08)" : "none" }}>
          <div style={{ fontSize:10, fontWeight:700, color:"var(--muted)", textTransform:"none", letterSpacing:"1px", marginBottom:5 }}>Cash In (All Time)</div>
          <div style={{ fontFamily:"'Newsreader',Georgia,serif", fontSize:18, fontWeight:700, color:"var(--positive)" }}>{fmt(kas.filter(k=>k.type==="in").reduce((s,k)=>s+k.amount,0))}</div>
        </div>
        <div style={{ flex:1, padding:"14px 18px", borderRight: isMobile ? "none" : "1px solid rgba(var(--ink-rgb),0.08)", borderBottom: isMobile ? "1px solid rgba(var(--ink-rgb),0.08)" : "none" }}>
          <div style={{ fontSize:10, fontWeight:700, color:"var(--muted)", textTransform:"none", letterSpacing:"1px", marginBottom:5 }}>Cash Out (All Time)</div>
          <div style={{ fontFamily:"'Newsreader',Georgia,serif", fontSize:18, fontWeight:700, color:"var(--negative)" }}>{fmt(kas.filter(k=>k.type==="out").reduce((s,k)=>s+k.amount,0))}</div>
        </div>
        <div style={{ flex:1, padding:"14px 18px", background:"rgba(200,168,107,0.06)" }}>
          <div style={{ fontSize:10, fontWeight:700, color:"var(--muted)", textTransform:"none", letterSpacing:"1px", marginBottom:5 }}>Balance</div>
          <div style={{ fontFamily:"'Newsreader',Georgia,serif", fontSize:18, fontWeight:700, color:"var(--gold)" }}>{fmt(kasBalance)}</div>
        </div>
      </div>
      {kasFilter !== 'all' && (
        <div style={{ background:"var(--raised)", border:"1px solid rgba(var(--ink-rgb),0.08)", borderTop:"none", borderRadius:"0 0 8px 8px", padding:"8px 18px", marginBottom:16, fontSize:11, color:"var(--muted)", display:"flex", gap:20, flexWrap:"wrap" }}>
          <span>Period total:</span>
          <span style={{ color:"var(--positive)" }}>Cash In {fmt(periodCashIn)}</span>
          <span style={{ color:"var(--faint)" }}>·</span>
          <span style={{ color:"var(--negative)" }}>Cash Out {fmt(periodCashOut)}</span>
          <span style={{ color:"var(--faint)" }}>·</span>
          <span style={{ color:"var(--gold)" }}>Net {fmt(periodCashIn - periodCashOut)}</span>
        </div>
      )}

      {/* Period Filter */}
      <div style={{ background: "var(--panel)", border: "1px solid rgba(200,168,107,0.3)", borderRadius: 8, padding: 14, marginBottom: 16 }}>
        <div style={{ display: "flex", gap: 6, flexWrap: "wrap", alignItems: "center" }}>
          <span style={{ fontSize: 11, color: "var(--gold)", fontWeight: 600, textTransform: "none", letterSpacing: 0.5, marginRight: 6 }}>Period:</span>
          {[
            { key: "all",          label: "All Time" },
            { key: "this-month",   label: "This Month" },
            { key: "last-month",   label: "Last Month" },
            { key: "this-quarter", label: "This Quarter" },
            { key: "custom",       label: "Custom" },
          ].map((p) => (
            <button key={p.key} onClick={() => selectKasPeriod(p.key)} style={{
              background: kasFilter === p.key ? "var(--gold)" : "var(--raised)",
              color: kasFilter === p.key ? "var(--panel)" : "var(--muted)",
              border: `1px solid ${kasFilter === p.key ? "var(--gold)" : "rgba(var(--ink-rgb),0.12)"}`,
              padding: "5px 12px", borderRadius: 20, fontSize: 11, fontWeight: 600, cursor: "pointer"
            }}>
              {p.label}
            </button>
          ))}
          {kasFilter === 'custom' && (
            <>
              <input type="date" value={kasFrom} onChange={(e) => { setKasFrom(e.target.value); setKasFilter("custom"); }} style={{ width: 130, padding: "5px 8px", fontSize: 11 }} />
              <span style={{ color: "var(--muted)" }}>→</span>
              <input type="date" value={kasTo} onChange={(e) => { setKasTo(e.target.value); setKasFilter("custom"); }} style={{ width: 130, padding: "5px 8px", fontSize: 11 }} />
            </>
          )}
        </div>
      </div>

      {/* Add Cash Entry Form — only when open */}
      {showAddForm && (
      <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 20, marginBottom: 20 }}>
        <h3 style={{ fontSize: 12, color: "var(--muted)", marginBottom: 14, textTransform: "none", letterSpacing: 1 }}>Add Cash Entry</h3>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(160px, 1fr))", gap: 12 }}>
          <div><label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>Date</label><input type="date" value={form.date} onChange={(e) => setForm({ ...form, date: e.target.value })} /></div>
          <div>
            <label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>Type</label>
            <select value={form.type} onChange={(e) => setForm({ ...form, type: e.target.value })}>
              <option value="in">Cash In</option>
              <option value="out">Cash Out</option>
            </select>
          </div>
          <div><label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>DESCRIPTION *</label><input placeholder="KAS IN / EXPENSE..." value={form.description} onChange={(e) => setForm({ ...form, description: e.target.value })} /></div>
          <div><label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>AMOUNT (Rp) *</label><input type="number" placeholder="3000000" value={form.amount} onChange={(e) => setForm({ ...form, amount: e.target.value })} /></div>
        </div>
        <button onClick={addKas} style={{ marginTop: 14, background: "var(--gold)", color: "var(--on-accent)", border: "none", padding: "10px 24px", borderRadius: 4, fontWeight: 600, fontSize: 13 }}>
          + Add Entry
        </button>
      </div>
      )}

      <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 20 }}>
        <h3 style={{ fontSize: 12, color: "var(--muted)", marginBottom: 14, textTransform: "none", letterSpacing: 1 }}>Cash Ledger {kasFilter !== 'all' ? `(${filteredRows.length} entries in period)` : `(${rows.length} total)`}</h3>
        <div style={{ overflowX: "auto" }}>
        <table style={{ width: "100%", fontSize: 12, borderCollapse: "collapse", minWidth: 480 }}>
          <thead>
            <tr style={{ color: "var(--muted)", borderBottom: "1px solid rgba(var(--ink-rgb),0.08)" }}>
              {["DATE", "DESCRIPTION", "CASH IN", "CASH OUT", "BALANCE", ""].map((h) => (
                <th key={h} style={{ textAlign: ["CASH IN", "CASH OUT", "BALANCE"].includes(h) ? "right" : "left", padding: "6px 8px" }}>{h}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {filteredRows.map((k) => (
              <tr key={k.id} style={{ borderBottom: "1px solid rgba(var(--ink-rgb),0.05)" }}>
                <td style={{ padding: "8px 8px" }}>{k.date}</td>
                <td style={{ padding: "8px 8px" }}>{k.description}</td>
                <td style={{ padding: "8px 8px", textAlign: "right", color: "var(--positive)" }}>{k.type === "in" ? fmt(k.amount) : "—"}</td>
                <td style={{ padding: "8px 8px", textAlign: "right", color: "var(--negative)" }}>{k.type === "out" ? fmt(k.amount) : "—"}</td>
                <td style={{ padding: "8px 8px", textAlign: "right", color: "var(--gold)" }}>{fmt(k.balance)}</td>
                <td><button onClick={() => guardedDelete(`Delete cash entry: ${k.description}?`, () => { setKas(kas.filter((x) => x.id !== k.id)); logActivity("delete", "cash", k.description); showToast("Entry deleted"); })} style={{ background: "none", border: "none", color: "var(--faint)", fontSize: 14, padding: "2px 6px" }}>✕</button></td>
              </tr>
            ))}
          </tbody>
        </table>
        </div>
      </div>
    </div>
  );
}


// ── FINANCING ─────────────────────────────────────────────────────────────────

// ── PETTY CASH ────────────────────────────────────────────────────────────────
function PettyCash({ pettyHolders, setPettyHolders, pettyTopups, setPettyTopups, expenses, setExpenses, kas, setKas, showToast, confirmModal, setConfirmModal, guardedDelete, logActivity }) {
  const isMobile = useIsMobile();
  const [activeHolder, setActiveHolder] = useState(null); // holderId or null = overview
  const [addingHolder, setAddingHolder] = useState(false);
  const [newHolderForm, setNewHolderForm] = useState({ name: "", notes: "" });
  const [editHolderId, setEditHolderId] = useState(null);
  const [editHolderForm, setEditHolderForm] = useState({});

  // Top-up form
  const [topupForm, setTopupForm] = useState({ holderId: "", date: today(), amount: "", note: "" });
  const [editTopupId, setEditTopupId] = useState(null);
  const [editTopupForm, setEditTopupForm] = useState({});

  // ── Calculations ─────────────────────────────────────────────────────────
  const getHolderStats = (holder) => {
    const topups = pettyTopups.filter((t) => t.holderId === holder.id).sort((a, b) => a.date.localeCompare(b.date));
    const totalTopup = topups.reduce((s, t) => s + (Number(t.amount) || 0), 0);
    // Spending = all expenses tagged to this holder (manual or imported)
    const holderExpenses = expenses.filter((e) => e.holderId === holder.id).sort((a, b) => a.date.localeCompare(b.date));
    const spending = holderExpenses.reduce((s, e) => s + (Number(e.amount) || 0), 0);
    const balance = totalTopup - spending;
    return { topups, totalTopup, spending, balance, holderExpenses };
  };

  // Unassigned imported expenses (multiple holders, not yet assigned)
  const unassignedExpenses = expenses.filter((e) => e.holderId === "unassigned");

  // Grand totals
  const grandTopup   = pettyTopups.reduce((s, t) => s + (Number(t.amount) || 0), 0);
  const grandBalance = pettyHolders.filter((h) => h.active).reduce((s, h) => {
    const { balance } = getHolderStats(h);
    return s + balance;
  }, 0);

  // ── Handlers ──────────────────────────────────────────────────────────────
  const addHolder = () => {
    if (!newHolderForm.name.trim()) { showToast("Enter a name", "error"); return; }
    setPettyHolders([...pettyHolders, { id: genId(), name: newHolderForm.name.trim(), active: true, notes: newHolderForm.notes }]);
    setNewHolderForm({ name: "", notes: "" });
    setAddingHolder(false);
    showToast("Petty cash holder added!");
  };

  const saveEditHolder = () => {
    setPettyHolders(pettyHolders.map((h) => h.id === editHolderId ? { ...h, name: editHolderForm.name, notes: editHolderForm.notes } : h));
    setEditHolderId(null);
    showToast("Updated!");
  };

  const deactivateHolder = (id) => {
    setConfirmModal({
      title: "Deactivate this holder?",
      message: "Their top-up history will be kept. They won't appear in new top-up forms.",
      warning: "You can reactivate from the holder card.",
      onConfirm: () => {
        setPettyHolders(pettyHolders.map((h) => h.id === id ? { ...h, active: false } : h));
        setConfirmModal(null);
        if (activeHolder === id) setActiveHolder(null);
        showToast("Holder deactivated");
      },
    });
  };

  const deleteHolder = (id) => {
    const holder = pettyHolders.find((h) => h.id === id);
    const topupCount = pettyTopups.filter((t) => t.holderId === id).length;
    guardedDelete(`Delete ${holder?.name}? This will permanently delete this holder and all ${topupCount} top-up record${topupCount !== 1 ? "s" : ""} associated with them.`, () => {
      setPettyHolders(pettyHolders.filter((h) => h.id !== id));
      setPettyTopups(pettyTopups.filter((t) => t.holderId !== id));
      logActivity("delete", "petty holder", `Holder ${holder?.name} deleted`);
      if (activeHolder === id) setActiveHolder(null);
      showToast(`${holder?.name} deleted`);
    });
  };

  const addTopup = () => {
    if (!topupForm.holderId || !Number.isFinite(Number(topupForm.amount)) || Number(topupForm.amount) <= 0) { showToast("Select a holder and enter amount", "error"); return; }
    const holderName = pettyHolders.find(h=>h.id===topupForm.holderId)?.name || "";
    const kasId = genId();
    const newTopup = { id: genId(), kasId, holderId: topupForm.holderId, date: topupForm.date, amount: Number(topupForm.amount), note: topupForm.note };
    setPettyTopups([...pettyTopups, newTopup]);
    // Also record as cash-out in the main cash ledger
    setKas([...kas, { id: kasId, date: topupForm.date, description: `Petty cash top-up — ${holderName}${topupForm.note ? " · " + topupForm.note : ""}`, amount: Number(topupForm.amount), type: "out" }]);
    logActivity("add", "petty topup", `Top-up for ${holderName}${topupForm.note ? ": " + topupForm.note : ""}`);
    setTopupForm({ holderId: topupForm.holderId, date: today(), amount: "", note: "" });
    showToast("Top-up recorded + added to cash ledger!");
  };

  const saveEditTopup = () => {
    const topup = pettyTopups.find((t) => t.id === editTopupId);
    const holderName = pettyHolders.find((h) => h.id === topup?.holderId)?.name || "";
    try {
      const next = planTopupChange(pettyTopups, kas, editTopupId, {
        ...editTopupForm,
        description: `Petty cash top-up — ${holderName}${editTopupForm.note ? " · " + editTopupForm.note : ""}`,
      });
      setPettyTopups(next.topups);
      setKas(next.cashEntries);
      logActivity("edit", "petty topup", `Updated top-up and cash entry for ${holderName}`);
      setEditTopupId(null);
      showToast("Top-up and cash ledger updated!");
    } catch (err) { showToast(err.message, "error"); }
  };

  const deleteTopup = (id) => {
    const topup = pettyTopups.find((t) => t.id === id);
    guardedDelete("Delete this top-up and its linked cash ledger entry?", () => {
      try {
        const next = planTopupChange(pettyTopups, kas, id, null);
        setPettyTopups(next.topups);
        setKas(next.cashEntries);
        logActivity("delete", "petty topup", `Deleted top-up and cash entry${topup?.note ? ": " + topup.note : ""}`);
        showToast("Top-up and cash ledger entry deleted");
      } catch (err) { showToast(err.message, "error"); }
    });
  };

  const [filterMonth, setFilterMonth] = useState("");

  const iStyle = { background: "var(--raised)", border: "1px solid rgba(200,168,107,0.4)", color: "var(--ink)", padding: "5px 8px", borderRadius: 3, fontFamily: "inherit", fontSize: 11, width: "100%" };
  const inputStyle = { background: "var(--raised)", border: "1px solid rgba(var(--ink-rgb),0.08)", color: "var(--ink)", padding: "8px 10px", borderRadius: 4, fontFamily: "inherit", fontSize: 12, width: "100%", outline: "none" };

  const currentHolder = activeHolder ? pettyHolders.find((h) => h.id === activeHolder) : null;

  return (
    <div>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
          {activeHolder && (
            <button onClick={() => setActiveHolder(null)} style={{ background: "transparent", border: "1px solid rgba(var(--ink-rgb),0.08)", color: "var(--muted)", padding: "5px 10px", borderRadius: 4, fontSize: 12, cursor: "pointer" }}>
              ← Back
            </button>
          )}
          <h2 style={{ fontFamily: "'Newsreader', Georgia, serif", fontSize: 20, color: "var(--ink)", letterSpacing: 0.3, fontWeight: 700 }}>
            PETTY CASH {currentHolder ? `— ${currentHolder.name}` : ""}
          </h2>
        </div>
        {!activeHolder && (
          <button onClick={() => setAddingHolder(!addingHolder)} style={{ background: addingHolder ? "var(--faint)" : "var(--gold)", color: addingHolder ? "var(--muted)" : "var(--panel)", border: "none", padding: "8px 16px", borderRadius: 4, fontWeight: 700, fontSize: 12, cursor: "pointer" }}>
            {addingHolder ? "✕ Cancel" : "+ Add Holder"}
          </button>
        )}
      </div>

      {/* ── OVERVIEW ── */}
      {!activeHolder && (
        <>
          {/* Add holder form */}
          {addingHolder && (
            <div style={{ background: "var(--panel)", border: "1px solid rgba(200,168,107,0.3)", borderRadius: 8, padding: 20, marginBottom: 20 }}>
              <h3 style={{ fontSize: 12, color: "var(--gold)", marginBottom: 14, fontWeight: 700, textTransform: "none", letterSpacing: 0.5 }}>New Petty Cash Holder</h3>
              <div style={{ display: "grid", gridTemplateColumns: isMobile ? "1fr" : "1fr 2fr", gap: 12 }}>
                <div>
                  <label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>NAME *</label>
                  <input placeholder="Holder name" value={newHolderForm.name} onChange={(e) => setNewHolderForm({ ...newHolderForm, name: e.target.value })} style={inputStyle} />
                </div>
                <div>
                  <label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>Notes</label>
                  <input placeholder="e.g. Handles daily operational expenses" value={newHolderForm.notes} onChange={(e) => setNewHolderForm({ ...newHolderForm, notes: e.target.value })} style={inputStyle} />
                </div>
              </div>
              <button onClick={addHolder} style={{ marginTop: 12, background: "var(--gold)", color: "var(--on-accent)", border: "none", padding: "9px 22px", borderRadius: 4, fontWeight: 700, fontSize: 13, cursor: "pointer" }}>
                + Add Holder
              </button>
            </div>
          )}

          {/* Summary cards */}
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(180px, 1fr))", gap: 12, marginBottom: 24 }}>
            <div style={{ background: "var(--panel)", border: "1px solid rgba(96,165,250,0.3)", borderRadius: 8, padding: 16 }}>
              <div style={{ fontSize: 10, color: "var(--muted)", marginBottom: 4 }}>Total Topped Up</div>
              <div style={{ fontSize: 18, color: "var(--blue)", fontWeight: 600 }}>{fmt(grandTopup)}</div>
            </div>
            <div style={{ background: "var(--panel)", border: "1px solid rgba(200,168,107,0.3)", borderRadius: 8, padding: 16 }}>
              <div style={{ fontSize: 10, color: "var(--muted)", marginBottom: 4 }}>Total Outstanding Balance</div>
              <div style={{ fontSize: 18, color: "var(--gold)", fontWeight: 600 }}>{fmt(grandBalance)}</div>
              <div style={{ fontSize: 10, color: "var(--muted)", marginTop: 4 }}>across {pettyHolders.filter(h=>h.active).length} active holder{pettyHolders.filter(h=>h.active).length !== 1 ? "s" : ""}</div>
            </div>
          </div>

          {/* Holder cards */}
          {/* Unassigned imported expenses */}
          {unassignedExpenses.length > 0 && (
            <div style={{ background: "rgba(245,158,11,0.06)", border: "1px solid color-mix(in srgb, var(--orange) 40%, transparent)", borderRadius: 8, padding: 16, marginBottom: 16 }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
                <div>
                  <div style={{ fontSize: 12, color: "var(--orange)", fontWeight: 700 }}>⚠ {unassignedExpenses.length} Unassigned Expense{unassignedExpenses.length !== 1 ? "s" : ""}</div>
                  <div style={{ fontSize: 11, color: "var(--muted)", marginTop: 2 }}>These were imported but could not be auto-assigned (multiple active holders). Assign them to a holder below.</div>
                </div>
                <div style={{ fontSize: 14, color: "var(--orange)", fontWeight: 700 }}>{fmt(unassignedExpenses.reduce((s,e) => s + (Number(e.amount) || 0), 0))}</div>
              </div>
              <div style={{ maxHeight: 160, overflowY: "auto" }}>
                {unassignedExpenses.map((e) => (
                  <div key={e.id} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "6px 0", borderBottom: "1px solid rgba(var(--ink-rgb),0.08)", fontSize: 12 }}>
                    <span style={{ color: "var(--muted)" }}>{e.date} · {e.description}</span>
                    <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
                      <span style={{ color: "var(--orange)" }}>{fmt(e.amount)}</span>
                      <select
                        value=""
                        onChange={(ev) => {
                          if (!ev.target.value) return;
                          setExpenses(expenses.map((x) => x.id === e.id ? { ...x, holderId: ev.target.value } : x));
                        }}
                        style={{ background: "var(--raised)", border: "1px solid color-mix(in srgb, var(--orange) 40%, transparent)", color: "var(--orange)", padding: "3px 6px", borderRadius: 3, fontSize: 11, fontFamily: "inherit" }}
                      >
                        <option value="">Assign to…</option>
                        {pettyHolders.filter((h) => h.active).map((h) => (
                          <option key={h.id} value={h.id}>{h.name}</option>
                        ))}
                      </select>
                    </div>
                  </div>
                ))}
              </div>
              {pettyHolders.filter((h) => h.active).length > 0 && (
                <button
                  onClick={() => {
                    const firstHolder = pettyHolders.filter((h) => h.active)[0];
                    setExpenses(expenses.map((e) => e.holderId === "unassigned" ? { ...e, holderId: firstHolder.id } : e));
                    showToast(`All assigned to ${firstHolder.name}`);
                  }}
                  style={{ marginTop: 10, background: "var(--orange)", color: "var(--on-solid)", border: "none", padding: "6px 14px", borderRadius: 3, fontSize: 11, fontWeight: 700, cursor: "pointer" }}
                >
                  Assign all to {pettyHolders.filter((h) => h.active)[0]?.name}
                </button>
              )}
            </div>
          )}

          {pettyHolders.length === 0 ? (
            <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 40, textAlign: "center", color: "var(--muted)" }}>
              <div style={{ fontSize: 32, marginBottom: 12 }}>👛</div>
              <div style={{ fontSize: 14, marginBottom: 6 }}>No petty cash holders yet</div>
              <div style={{ fontSize: 12 }}>Click "+ Add Holder" to get started</div>
            </div>
          ) : (
            <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
              {pettyHolders.map((h) => {
                const { totalTopup, spending, balance, topups } = getHolderStats(h);
                const isEditing = editHolderId === h.id;
                return (
                  <div key={h.id} style={{ background: "var(--panel)", border: `1px solid ${h.active ? "rgba(var(--ink-rgb),0.08)" : "var(--raised)"}`, borderRadius: 8, padding: 20, opacity: h.active ? 1 : 0.55 }}>
                    <div style={{ display: "flex", flexDirection: isMobile ? "column" : "row", justifyContent: "space-between", alignItems: isMobile ? "stretch" : "start", marginBottom: 14, gap: isMobile ? 10 : 0 }}>
                      <div style={{ flex: 1 }}>
                        {isEditing ? (
                          <div style={{ display: "flex", flexWrap: "wrap", gap: 8, alignItems: "center" }}>
                            <input value={editHolderForm.name} onChange={(e) => setEditHolderForm({ ...editHolderForm, name: e.target.value })} style={{ ...iStyle, fontSize: 14, fontWeight: 700, width: 140 }} />
                            <input value={editHolderForm.notes} onChange={(e) => setEditHolderForm({ ...editHolderForm, notes: e.target.value })} style={{ ...iStyle, flex: 1, minWidth: 120 }} placeholder="Notes" />
                            <button onClick={saveEditHolder} style={{ background: "var(--positive)", border: "none", color: "var(--on-solid)", padding: "5px 12px", borderRadius: 3, fontSize: 12, cursor: "pointer", fontWeight: 600 }}>✓</button>
                            <button onClick={() => setEditHolderId(null)} style={{ background: "transparent", border: "1px solid rgba(var(--ink-rgb),0.15)", color: "var(--muted)", padding: "4px 10px", borderRadius: 3, fontSize: 12, cursor: "pointer" }}>✕</button>
                          </div>
                        ) : (
                          <>
                            <div style={{ fontFamily: "'Newsreader', Georgia, serif", fontSize: 16, color: "var(--gold)", fontWeight: 700 }}>{h.name}</div>
                            {h.notes && <div style={{ fontSize: 11, color: "var(--muted)", marginTop: 3 }}>{h.notes}</div>}
                          </>
                        )}
                      </div>
                      {!isEditing && (
                        <div style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}>
                          <span style={{ fontSize: 10, background: h.active ? "rgba(52,211,153,0.1)" : "#6b728022", color: h.active ? "var(--positive)" : "var(--muted)", border: `1px solid ${h.active ? "#4A643C44" : "#6b728044"}`, padding: "2px 8px", borderRadius: 3 }}>
                            {h.active ? "ACTIVE" : "INACTIVE"}
                          </span>
                          <button onClick={() => setActiveHolder(h.id)} style={{ background: "var(--gold)", color: "var(--on-accent)", border: "none", padding: "5px 12px", borderRadius: 3, fontSize: 12, cursor: "pointer", fontWeight: 600 }}>
                            View Details →
                          </button>
                          <button onClick={() => { setEditHolderId(h.id); setEditHolderForm({ name: h.name, notes: h.notes || "" }); }} style={{ background: "transparent", border: "1px solid rgba(200,168,107,0.3)", color: "var(--gold)", padding: "4px 8px", borderRadius: 3, fontSize: 12, cursor: "pointer" }}>Edit</button>
                          {h.active && <button onClick={() => deactivateHolder(h.id)} style={{ background: "transparent", border: "1px solid rgba(248,113,113,0.3)", color: "var(--negative)", padding: "4px 8px", borderRadius: 3, fontSize: 12, cursor: "pointer" }} title="Deactivate">⊗</button>}
                          {!h.active && <button onClick={() => setPettyHolders(pettyHolders.map((x) => x.id === h.id ? { ...x, active: true } : x))} style={{ background: "transparent", border: "1px solid rgba(52,211,153,0.25)", color: "var(--positive)", padding: "4px 8px", borderRadius: 3, fontSize: 12, cursor: "pointer" }} title="Reactivate">↺</button>}
                          <button onClick={() => deleteHolder(h.id)} style={{ background: "transparent", border: "1px solid #ef444488", color: "#ef444488", padding: "4px 8px", borderRadius: 3, fontSize: 12, cursor: "pointer" }} title="Delete permanently">Del</button>
                        </div>
                      )}
                    </div>

                    {/* Stats row */}
                    <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(130px, 1fr))", gap: 12, background: "var(--page)", borderRadius: 6, padding: 12 }}>
                      <div>
                        <div style={{ fontSize: 10, color: "var(--muted)" }}>Total Topped Up</div>
                        <div style={{ fontSize: 15, color: "var(--blue)", fontWeight: 600 }}>{fmt(totalTopup)}</div>
                        <div style={{ fontSize: 10, color: "var(--muted)", marginTop: 2 }}>{topups.length} disbursement{topups.length !== 1 ? "s" : ""}</div>
                      </div>
                      <div>
                        <div style={{ fontSize: 10, color: "var(--muted)" }}>Reported Spending</div>
                        <div style={{ fontSize: 15, color: "var(--negative)", fontWeight: 600 }}>{fmt(spending)}</div>
                        <div style={{ fontSize: 10, color: "var(--muted)", marginTop: 2 }}>from expense log</div>
                      </div>
                      <div>
                        <div style={{ fontSize: 10, color: "var(--muted)" }}>Balance Outstanding</div>
                        <div style={{ fontSize: 15, color: balance > 0 ? "var(--gold)" : "var(--positive)", fontWeight: 600 }}>{fmt(balance)}</div>
                        <div style={{ fontSize: 10, color: "var(--muted)", marginTop: 2 }}>{balance > 0 ? "still with holder" : "fully accounted"}</div>
                      </div>
                    </div>

                    {/* OPT 3 — Quick Top-Up inline */}
                    {h.active && (
                    <div style={{ borderTop:"1px solid rgba(var(--ink-rgb),0.07)", marginTop:10, paddingTop:10 }}>
                      <div style={{ fontSize:9, fontWeight:700, color:"var(--faint)", textTransform:"none", letterSpacing:"1px", marginBottom:7 }}>Quick Top-Up</div>
                      <div style={{ display:"flex", gap:6, alignItems:"flex-end" }}>
                        <div style={{ flex:1 }}>
                          <input
                            type="number" placeholder="Amount (Rp)"
                            id={`quick-topup-amt-${h.id}`}
                            style={{ width:"100%", padding:"5px 8px", background:"var(--input)", border:"1px solid rgba(var(--ink-rgb),0.12)", borderRadius:4, fontSize:11, color:"var(--ink)", fontFamily:"inherit" }}
                          />
                        </div>
                        <div style={{ flex:1 }}>
                          <input
                            type="text" placeholder="Note (optional)"
                            id={`quick-topup-note-${h.id}`}
                            style={{ width:"100%", padding:"5px 8px", background:"var(--input)", border:"1px solid rgba(var(--ink-rgb),0.12)", borderRadius:4, fontSize:11, color:"var(--ink)", fontFamily:"inherit" }}
                          />
                        </div>
                        <button
                          onClick={() => {
                            const amt = Number(document.getElementById(`quick-topup-amt-${h.id}`)?.value);
                            const note = document.getElementById(`quick-topup-note-${h.id}`)?.value || "";
                            if (!Number.isFinite(amt) || amt <= 0) return;
                            const kasId = genId();
                            const newTopup = { id: genId(), kasId, holderId: h.id, date: today(), amount: amt, note };
                            setPettyTopups([...pettyTopups, newTopup]);
                            setKas([...kas, { id: kasId, date: today(), description: `Petty cash top-up — ${h.name}${note ? " · "+note : ""}`, amount: amt, type: "out" }]);
                            logActivity("add", "petty topup", `Quick top-up for ${h.name}`);
                            if (document.getElementById(`quick-topup-amt-${h.id}`)) document.getElementById(`quick-topup-amt-${h.id}`).value = "";
                            if (document.getElementById(`quick-topup-note-${h.id}`)) document.getElementById(`quick-topup-note-${h.id}`).value = "";
                            showToast(`Top-up recorded for ${h.name}!`);
                          }}
                          style={{ background:"var(--gold)", border:"none", color:"var(--on-accent)", padding:"6px 12px", borderRadius:4, fontSize:11, fontWeight:700, cursor:"pointer", whiteSpace:"nowrap", fontFamily:"inherit" }}
                        >
                          + Top Up
                        </button>
                      </div>
                    </div>
                    )}
                  </div>
                );
              })}
            </div>
          )}
        </>
      )}

      {/* ── HOLDER DETAIL VIEW ── */}
      {activeHolder && currentHolder && (() => {
        const { topups, totalTopup, spending, balance, holderExpenses } = getHolderStats(currentHolder);

        const filtered = filterMonth
          ? holderExpenses.filter(e => e.date.slice(0, 7) === filterMonth)
          : holderExpenses;

        const driverExp = filtered.filter(e => e.expenseType === "driver").sort((a, b) => a.date.localeCompare(b.date));
        const otherExp  = filtered.filter(e => e.expenseType !== "driver").sort((a, b) => a.date.localeCompare(b.date));
        const driverTotal = driverExp.reduce((s, e) => s + (Number(e.amount) || 0), 0);
        const otherTotal  = otherExp.reduce((s, e) => s + (Number(e.amount) || 0), 0);
        const filteredTotal = driverTotal + otherTotal;

        return (
          <div>
            {/* Summary */}
            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(170px, 1fr))", gap: 12, marginBottom: 20 }}>
              <div style={{ background: "var(--panel)", border: "1px solid rgba(96,165,250,0.3)", borderRadius: 8, padding: 16 }}>
                <div style={{ fontSize: 10, color: "var(--muted)", marginBottom: 4 }}>Total Topped Up</div>
                <div style={{ fontSize: 18, color: "var(--blue)", fontWeight: 600 }}>{fmt(totalTopup)}</div>
              </div>
              <div style={{ background: "var(--panel)", border: "1px solid rgba(248,113,113,0.3)", borderRadius: 8, padding: 16 }}>
                <div style={{ fontSize: 10, color: "var(--muted)", marginBottom: 4 }}>Reported Spending</div>
                <div style={{ fontSize: 18, color: "var(--negative)", fontWeight: 600 }}>{fmt(spending)}</div>
              </div>
              <div style={{ background: "var(--panel)", border: `1px solid ${balance > 0 ? "#A3915944" : "#4A643C44"}`, borderRadius: 8, padding: 16 }}>
                <div style={{ fontSize: 10, color: "var(--muted)", marginBottom: 4 }}>Balance Outstanding</div>
                <div style={{ fontSize: 18, color: balance > 0 ? "var(--gold)" : "var(--positive)", fontWeight: 700 }}>{fmt(balance)}</div>
                <div style={{ fontSize: 10, color: "var(--muted)", marginTop: 4 }}>{balance > 0 ? `${currentHolder.name} still holds this amount` : "Fully accounted ✓"}</div>
              </div>
            </div>

            {/* Top-up history */}
            <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 20, marginBottom: 16 }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 14 }}>
                <h3 style={{ fontSize: 12, color: "var(--gold)", fontWeight: 700, textTransform: "none", letterSpacing: 0.5 }}>
                  Top-up History ({topups.length})
                </h3>
              </div>

              {/* Add top-up */}
              <div style={{ background: "var(--page)", borderRadius: 6, padding: 14, marginBottom: 14 }}>
                <div style={{ fontSize: 11, color: "var(--muted)", marginBottom: 10 }}>Record a new top-up for {currentHolder.name}</div>
                <div style={{ display: "grid", gridTemplateColumns: isMobile ? "1fr 1fr" : "1fr 1fr 2fr auto", gap: 10, alignItems: "end" }}>
                  <div>
                    <label style={{ fontSize: 10, color: "var(--muted)", display: "block", marginBottom: 3 }}>Date</label>
                    <input type="date" value={topupForm.date} onChange={(e) => setTopupForm({ ...topupForm, date: e.target.value, holderId: currentHolder.id })} style={iStyle} />
                  </div>
                  <div>
                    <label style={{ fontSize: 10, color: "var(--muted)", display: "block", marginBottom: 3 }}>AMOUNT (Rp)</label>
                    <input type="number" placeholder="3000000" value={topupForm.amount} onChange={(e) => setTopupForm({ ...topupForm, amount: e.target.value, holderId: currentHolder.id })} style={iStyle} />
                  </div>
                  <div>
                    <label style={{ fontSize: 10, color: "var(--muted)", display: "block", marginBottom: 3 }}>Note</label>
                    <input placeholder="e.g. Operating cash May (3)" value={topupForm.note} onChange={(e) => setTopupForm({ ...topupForm, note: e.target.value, holderId: currentHolder.id })} style={iStyle} />
                  </div>
                  <button onClick={() => { setTopupForm({ ...topupForm, holderId: currentHolder.id }); addTopup(); }} style={{ background: "var(--gold)", border: "none", color: "var(--on-accent)", padding: "7px 16px", borderRadius: 4, fontWeight: 700, fontSize: 12, cursor: "pointer" }}>+ Top Up</button>
                </div>
              </div>

              {topups.length === 0 ? (
                <div style={{ color: "var(--muted)", fontSize: 12, padding: "10px 0" }}>No top-ups yet.</div>
              ) : (
                <div style={{ overflowX: "auto" }}>
                <table style={{ width: "100%", fontSize: 12, borderCollapse: "collapse", minWidth: 320 }}>
                  <thead>
                    <tr style={{ color: "var(--muted)", borderBottom: "1px solid rgba(var(--ink-rgb),0.08)" }}>
                      {["DATE", "NOTE", "AMOUNT", ""].map((h) => (
                        <th key={h} style={{ textAlign: h === "AMOUNT" ? "right" : "left", padding: "5px 8px" }}>{h}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {topups.slice().sort((a, b) => b.date.localeCompare(a.date)).map((t) => {
                      const isEdit = editTopupId === t.id;
                      if (isEdit) return (
                        <tr key={t.id} style={{ borderBottom: "1px solid rgba(var(--ink-rgb),0.05)", background: "var(--raised)" }}>
                          <td style={{ padding: "5px 6px" }}><input type="date" value={editTopupForm.date} onChange={(e) => setEditTopupForm({ ...editTopupForm, date: e.target.value })} style={iStyle} /></td>
                          <td style={{ padding: "5px 6px" }}><input value={editTopupForm.note} onChange={(e) => setEditTopupForm({ ...editTopupForm, note: e.target.value })} style={iStyle} /></td>
                          <td style={{ padding: "5px 6px" }}><input type="number" value={editTopupForm.amount} onChange={(e) => setEditTopupForm({ ...editTopupForm, amount: e.target.value })} style={{ ...iStyle, textAlign: "right" }} /></td>
                          <td style={{ padding: "5px 4px", whiteSpace: "nowrap" }}>
                            <button onClick={saveEditTopup} style={{ background: "var(--positive)", border: "none", color: "var(--on-solid)", padding: "3px 8px", borderRadius: 3, fontSize: 11, cursor: "pointer", fontWeight: 600, marginRight: 4 }}>✓</button>
                            <button onClick={() => setEditTopupId(null)} style={{ background: "transparent", border: "1px solid rgba(var(--ink-rgb),0.15)", color: "var(--muted)", padding: "2px 7px", borderRadius: 3, fontSize: 11, cursor: "pointer" }}>✕</button>
                          </td>
                        </tr>
                      );
                      return (
                        <tr key={t.id} style={{ borderBottom: "1px solid rgba(var(--ink-rgb),0.05)" }}>
                          <td style={{ padding: "7px 8px" }}>{t.date}</td>
                          <td style={{ padding: "7px 8px", color: "var(--muted)" }}>{t.note || "—"}</td>
                          <td style={{ padding: "7px 8px", textAlign: "right", color: "var(--blue)", fontWeight: 600 }}>{fmt(t.amount)}</td>
                          <td style={{ padding: "7px 4px", whiteSpace: "nowrap" }}>
                            <button onClick={() => { setEditTopupId(t.id); setEditTopupForm({ date: t.date, amount: t.amount, note: t.note || "" }); }} style={{ background: "transparent", border: "1px solid rgba(200,168,107,0.3)", color: "var(--gold)", fontSize: 11, padding: "2px 7px", borderRadius: 3, marginRight: 4, cursor: "pointer" }}>Edit</button>
                            <button onClick={() => deleteTopup(t.id)} style={{ background: "transparent", border: "1px solid rgba(248,113,113,0.3)", color: "var(--negative)", fontSize: 11, padding: "2px 7px", borderRadius: 3, cursor: "pointer" }}>Del</button>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                  <tfoot>
                    <tr style={{ borderTop: "2px solid rgba(var(--ink-rgb),0.08)" }}>
                      <td colSpan={2} style={{ padding: "6px 8px", fontSize: 11, color: "var(--muted)" }}>Total</td>
                      <td style={{ padding: "6px 8px", textAlign: "right", color: "var(--blue)", fontWeight: 700 }}>{fmt(totalTopup)}</td>
                      <td></td>
                    </tr>
                  </tfoot>
                </table>
                </div>
              )}
            </div>

            {/* Reported spending — split by type with month filter */}
            <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 20 }}>
              {/* Header + filter */}
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16, flexWrap: "wrap", gap: 10 }}>
                <h3 style={{ fontSize: 12, color: "var(--gold)", fontWeight: 700, textTransform: "none", letterSpacing: 0.5 }}>
                  Reported Spending ({holderExpenses.length} entries total)
                </h3>
                <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                  <label style={{ fontSize: 11, color: "var(--muted)" }}>Filter by month:</label>
                  <input type="month" value={filterMonth} onChange={e => setFilterMonth(e.target.value)}
                    style={{ fontSize: 12, padding: "4px 8px", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 4, background: "var(--raised)", color: "var(--ink)", fontFamily: "inherit" }} />
                  {filterMonth && <button onClick={() => setFilterMonth("")} style={{ fontSize: 11, color: "var(--faint)", background: "transparent", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 3, padding: "3px 8px", cursor: "pointer" }}>Clear</button>}
                </div>
              </div>

              {holderExpenses.length === 0 ? (
                <div style={{ background: "var(--page)", borderRadius: 6, padding: 16, fontSize: 12, color: "var(--muted)", lineHeight: 1.7 }}>
                  <div style={{ marginBottom: 6 }}>No spending reported yet for {currentHolder.name}.</div>
                  <div>Spending is recorded when you import a monthly CSV or manually add an expense tagged to this holder.</div>
                </div>
              ) : (
                <>
                  {filtered.length === 0 && (
                    <div style={{ fontSize: 12, color: "var(--faint)", padding: "10px 0" }}>No entries for this month.</div>
                  )}

                  {/* Section 1 — Trip Driver Costs */}
                  {driverExp.length > 0 && (
                    <div style={{ marginBottom: 20 }}>
                      <div style={{ fontSize: 11, fontWeight: 700, color: "var(--ink)", textTransform: "none", letterSpacing: 1, marginBottom: 8, paddingBottom: 4, borderBottom: "2px solid rgba(var(--ink-rgb),0.06)" }}>
                        Trip Driver Costs — Allowances &amp; Misc
                      </div>
                      <div style={{ overflowX: "auto" }}>
                      <table style={{ width: "100%", fontSize: 12, borderCollapse: "collapse", minWidth: 320 }}>
                        <thead>
                          <tr style={{ color: "var(--muted)", borderBottom: "1px solid rgba(var(--ink-rgb),0.08)" }}>
                            {["DATE", "DESCRIPTION", "TRUCK", "AMOUNT"].map(h => (
                              <th key={h} style={{ textAlign: h === "AMOUNT" ? "right" : "left", padding: "5px 8px" }}>{h}</th>
                            ))}
                          </tr>
                        </thead>
                        <tbody>
                          {driverExp.map(e => (
                            <tr key={e.id} style={{ borderBottom: "1px solid rgba(var(--ink-rgb),0.05)" }}>
                              <td style={{ padding: "6px 8px", whiteSpace: "nowrap" }}>{e.date}</td>
                              <td style={{ padding: "6px 8px" }}>{e.description}</td>
                              <td style={{ padding: "6px 8px", color: "var(--gold)", fontSize: 11 }}>{e.truck || "—"}</td>
                              <td style={{ padding: "6px 8px", textAlign: "right", color: "var(--negative)" }}>{fmt(e.amount)}</td>
                            </tr>
                          ))}
                        </tbody>
                        <tfoot>
                          <tr style={{ borderTop: "1px solid rgba(var(--ink-rgb),0.08)", background: "var(--raised)" }}>
                            <td colSpan={3} style={{ padding: "5px 8px", fontSize: 11, color: "var(--muted)", fontWeight: 600 }}>Subtotal — Trip Costs</td>
                            <td style={{ padding: "5px 8px", textAlign: "right", color: "var(--negative)", fontWeight: 700 }}>{fmt(driverTotal)}</td>
                          </tr>
                        </tfoot>
                      </table>
                      </div>
                    </div>
                  )}

                  {/* Section 2 — Pengeluaran Tambahan */}
                  {otherExp.length > 0 && (
                    <div style={{ marginBottom: 20 }}>
                      <div style={{ fontSize: 11, fontWeight: 700, color: "var(--gold)", textTransform: "none", letterSpacing: 1, marginBottom: 8, paddingBottom: 4, borderBottom: "2px solid #A3915922" }}>
                        Additional Expenses — Operational &amp; Misc
                      </div>
                      <div style={{ overflowX: "auto" }}>
                      <table style={{ width: "100%", fontSize: 12, borderCollapse: "collapse", minWidth: 320 }}>
                        <thead>
                          <tr style={{ color: "var(--muted)", borderBottom: "1px solid rgba(var(--ink-rgb),0.08)" }}>
                            {["DATE", "DESCRIPTION", "CATEGORY", "AMOUNT"].map(h => (
                              <th key={h} style={{ textAlign: h === "AMOUNT" ? "right" : "left", padding: "5px 8px" }}>{h}</th>
                            ))}
                          </tr>
                        </thead>
                        <tbody>
                          {otherExp.map(e => (
                            <tr key={e.id} style={{ borderBottom: "1px solid rgba(var(--ink-rgb),0.05)" }}>
                              <td style={{ padding: "6px 8px", whiteSpace: "nowrap" }}>{e.date}</td>
                              <td style={{ padding: "6px 8px" }}>{e.description}</td>
                              <td style={{ padding: "6px 8px" }}>
                                <span style={{ background: (CAT_COLOR[e.category] || "#6b7280") + "22", color: CAT_COLOR[e.category] || "var(--muted)", border: `1px solid ${(CAT_COLOR[e.category] || "#6b7280")}44`, fontSize: 10, padding: "2px 6px", borderRadius: 3 }}>
                                  {e.category}
                                </span>
                              </td>
                              <td style={{ padding: "6px 8px", textAlign: "right", color: "var(--negative)" }}>{fmt(e.amount)}</td>
                            </tr>
                          ))}
                        </tbody>
                        <tfoot>
                          <tr style={{ borderTop: "1px solid rgba(var(--ink-rgb),0.08)", background: "var(--raised)" }}>
                            <td colSpan={3} style={{ padding: "5px 8px", fontSize: 11, color: "var(--muted)", fontWeight: 600 }}>Subtotal — Pengeluaran Tambahan</td>
                            <td style={{ padding: "5px 8px", textAlign: "right", color: "var(--negative)", fontWeight: 700 }}>{fmt(otherTotal)}</td>
                          </tr>
                        </tfoot>
                      </table>
                      </div>
                    </div>
                  )}

                  {/* Grand total */}
                  {filtered.length > 0 && (
                    <div style={{ display: "flex", justifyContent: "flex-end" }}>
                      <div style={{ background: "var(--nav)", borderRadius: 6, padding: "10px 20px", display: "flex", gap: 32, alignItems: "center" }}>
                        <span style={{ fontSize: 11, color: "var(--muted)", textTransform: "none", letterSpacing: 1 }}>
                          {filterMonth ? `Total ${filterMonth}` : "Grand Total"}
                        </span>
                        <span style={{ fontSize: 16, color: "var(--negative)", fontWeight: 700 }}>{fmt(filteredTotal)}</span>
                      </div>
                    </div>
                  )}
                </>
              )}
            </div>
          </div>
        );
      })()}
    </div>
  );
}

// ── FLEET ─────────────────────────────────────────────────────────────────────
function Fleet({ loans, setLoans, assets, setAssets, loanPayments, setLoanPayments, capital, setCapital, totalCapitalInjected, kas, setKas, showToast, confirmModal, setConfirmModal, guardedDelete, logActivity }) {
  const isMobile = useIsMobile();
  const [editLoanId, setEditLoanId] = useState(null);
  const [editLoanForm, setEditLoanForm] = useState({});
  const [editPayId, setEditPayId] = useState(null);
  const [editPayForm, setEditPayForm] = useState({});
  const [addPayLoanId, setAddPayLoanId] = useState(null);
  const [newPay, setNewPay] = useState({ date: today(), amount: "", note: "" });
  const [linkMode, setLinkMode] = useState(false);
  const [linkedKasId, setLinkedKasId] = useState("");
  const [addingTruck, setAddingTruck] = useState(false);
  const [newTruckForm, setNewTruckForm] = useState({ name: "", nopol: "", purchaseDate: today(), vehicleValue: "", monthlyPayment: "", termMonths: 36, startDate: today(), lender: "", notes: "" });

  // Capital section state
  const [activeSection, setActiveSection] = useState("fleet"); // "fleet" | "capital"
  const [capForm, setCapForm] = useState({ date: today(), source: "", description: "", amount: "", type: "capital" });
  const [editCapId, setEditCapId] = useState(null);
  const [editCapForm, setEditCapForm] = useState({});

  const addCapital = () => {
    if (!capForm.source || !capForm.amount) { showToast("Fill in Source and Amount", "error"); return; }
    setCapital([...capital, { ...capForm, id: genId(), amount: Number(capForm.amount) }]);
    logActivity("add", capForm.type === "capital" ? "capital" : "loan", `${capForm.type === "capital" ? "Capital" : "Loan"} from ${capForm.source}`);
    setCapForm({ date: today(), source: "", description: "", amount: "", type: "capital" });
    showToast(capForm.type === "capital" ? "Capital injection recorded!" : "Loan recorded!");
  };

  const deleteCapital = (id) => {
    const entry = capital.find((c) => c.id === id);
    if (entry?.loanId) { showToast("Linked to a loan — remove via Fleet section", "error"); return; }
    guardedDelete(`Delete capital entry from ${entry?.source || "unknown"}?`, () => {
      setCapital(capital.filter((c) => c.id !== id));
      logActivity("delete", "capital", `Capital entry from ${entry?.source || ""} deleted`);
      showToast("Entry removed");
    });
  };

  const saveEditCap = () => {
    setCapital(capital.map((c) => c.id === editCapId ? {
      ...c,
      date: editCapForm.date,
      source: editCapForm.source,
      description: editCapForm.description,
      amount: Number(editCapForm.amount) || 0,
      type: editCapForm.type,
    } : c));
    setEditCapId(null);
    showToast("Entry updated!");
  };

  const getLoanStats = (loan) => {
    const payments = loanPayments.filter((p) => p.loanId === loan.id).sort((a, b) => a.date.localeCompare(b.date));
    const totalPaid = payments.reduce((s, p) => s + (Number(p.amount) || 0), 0);
    const dpPaid = loan.principal - (loan.vehicleValue || loan.principal);
    const financedAmount = loan.vehicleValue || loan.principal;
    const remaining = Math.max(0, financedAmount - totalPaid);
    const pct = financedAmount > 0 ? Math.min(100, (totalPaid / financedAmount) * 100) : 0;
    const monthsPaid = payments.length;
    const monthsLeft = Math.max(0, (loan.termMonths || 0) - monthsPaid);
    return { payments, totalPaid, remaining, pct, monthsPaid, monthsLeft, financedAmount };
  };

  const startEditLoan = (loan) => {
    setEditLoanId(loan.id);
    setEditLoanForm({ ...loan });
  };
  const cancelEditLoan = () => { setEditLoanId(null); setEditLoanForm({}); };
  const saveEditLoan = () => {
    setLoans(loans.map((l) => l.id === editLoanId ? {
      ...l,
      lender: editLoanForm.lender,
      purpose: editLoanForm.purpose,
      vehicleValue: Number(editLoanForm.vehicleValue) || 0,
      principal: Number(editLoanForm.vehicleValue) || Number(editLoanForm.principal) || 0,
      monthlyPayment: Number(editLoanForm.monthlyPayment) || 0,
      startDate: editLoanForm.startDate,
      termMonths: Number(editLoanForm.termMonths) || 0,
      notes: editLoanForm.notes,
    } : l));
    setEditLoanId(null);
    showToast("Contract updated!");
  };

  const startEditPay = (pay) => { setEditPayId(pay.id); setEditPayForm({ ...pay }); };
  const cancelEditPay = () => { setEditPayId(null); setEditPayForm({}); };
  const saveEditPay = () => {
    const payment = loanPayments.find((p) => p.id === editPayId);
    setLoanPayments(loanPayments.map((p) => p.id === editPayId ? { ...p, date: editPayForm.date, amount: Number(editPayForm.amount) || 0, note: editPayForm.note } : p));
    if (payment?.kasId) setKas(kas.map((k) => k.id === payment.kasId ? { ...k, date: editPayForm.date, amount: Number(editPayForm.amount) || 0 } : k));
    setEditPayId(null);
    showToast("Payment updated!");
  };
  const deletePay = (payId, loanId) => {
    const payment = loanPayments.find((p) => p.id === payId);
    const loan = loans.find((l) => l.id === loanId);
    guardedDelete(`Delete loan payment of ${payment ? fmt(payment.amount) : ""} for ${loan?.lender || "loan"}?`, () => {
      setLoanPayments(loanPayments.filter((p) => p.id !== payId));
      if (payment?.kasId) setKas(kas.filter((k) => k.id !== payment.kasId));
      logActivity("delete", "loan payment", `Payment for ${loan?.lender || "loan"} deleted`);
      showToast("Payment removed");
    });
  };

  const addPayment = (loanId) => {
    if (linkMode) {
      if (!linkedKasId) { showToast("Select a Cash entry to link", "error"); return; }
      const kasEntry = kas.find((k) => k.id === linkedKasId);
      setLoanPayments([...loanPayments, { id: genId(), loanId, date: kasEntry.date, amount: kasEntry.amount, note: newPay.note, kasId: linkedKasId }]);
      setNewPay({ date: today(), amount: "", note: "" });
      setLinkMode(false);
      setLinkedKasId("");
      setAddPayLoanId(null);
      showToast("Payment linked!");
      return;
    }
    if (!newPay.amount) { showToast("Enter an amount", "error"); return; }
    const loan = loans.find((l) => l.id === loanId);
    const kasId = genId();
    setLoanPayments([...loanPayments, { id: genId(), loanId, date: newPay.date, amount: Number(newPay.amount), note: newPay.note, kasId }]);
    setKas([...kas, { id: kasId, date: newPay.date, description: `Loan payment — ${loan?.lender || "loan"}${newPay.note ? " · " + newPay.note : ""}`, amount: Number(newPay.amount), type: "out" }]);
    logActivity("add", "loan payment", `Payment for ${loan?.lender || "loan"}`);
    setNewPay({ date: today(), amount: "", note: "" });
    setAddPayLoanId(null);
    showToast("Payment recorded!");
  };

  const addTruck = () => {
    if (!newTruckForm.nopol || !newTruckForm.vehicleValue) { showToast("Plate number and vehicle value required", "error"); return; }
    const assetId = genId();
    const loanId = genId();
    setAssets([...assets, {
      id: assetId, name: newTruckForm.name || `Truck ${newTruckForm.nopol}`,
      assetType: "Truck", nopol: newTruckForm.nopol, purchaseDate: newTruckForm.purchaseDate,
      purchasePrice: Number(newTruckForm.vehicleValue), financedBy: loanId, status: "active",
      notes: newTruckForm.notes,
    }]);
    setLoans([...loans, {
      id: loanId, lender: newTruckForm.lender, purpose: `Truck ${newTruckForm.nopol}`,
      truckId: assetId, vehicleValue: Number(newTruckForm.vehicleValue),
      principal: Number(newTruckForm.vehicleValue),
      monthlyPayment: Number(newTruckForm.monthlyPayment) || 0,
      startDate: newTruckForm.startDate, termMonths: Number(newTruckForm.termMonths) || 36,
      notes: newTruckForm.notes,
    }]);
    logActivity("add", "truck", `Truck ${newTruckForm.nopol} added`);
    setNewTruckForm({ name: "", nopol: "", purchaseDate: today(), vehicleValue: "", monthlyPayment: "", termMonths: 36, startDate: today(), lender: "", notes: "" });
    setAddingTruck(false);
    showToast("Truck & contract added!");
  };

  const inputStyle = { background: "var(--raised)", border: "1px solid rgba(var(--ink-rgb),0.08)", color: "var(--ink)", padding: "7px 10px", borderRadius: 4, fontFamily: "inherit", fontSize: 12, width: "100%", outline: "none" };
  const editInputStyle = { background: "var(--raised)", border: "1px solid rgba(200,168,107,0.4)", color: "var(--ink)", padding: "5px 8px", borderRadius: 3, fontFamily: "inherit", fontSize: 11, width: "100%" };

  return (
    <div>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16 }}>
        <h2 style={{ fontFamily: "'Newsreader', Georgia, serif", fontSize: 20, color: "var(--ink)", letterSpacing: 0.3, fontWeight: 700 }}>Capital & Fleet</h2>
        {activeSection === "fleet" && (
          <button onClick={() => setAddingTruck(!addingTruck)} style={{ background: addingTruck ? "var(--faint)" : "var(--gold)", color: addingTruck ? "var(--muted)" : "var(--panel)", border: "none", padding: "9px 18px", borderRadius: 4, fontWeight: 700, fontSize: 12, cursor: "pointer" }}>
            {addingTruck ? "✕ Cancel" : "+ Add Truck"}
          </button>
        )}
      </div>

      {/* Section tabs */}
      <div style={{ display: "flex", gap: 0, marginBottom: 24, borderBottom: "1px solid rgba(var(--ink-rgb),0.08)" }}>
        {[
          { key: "fleet", label: "Fleet & Loans", sub: `${loans.length} truck${loans.length !== 1 ? "s" : ""}` },
          { key: "capital", label: "Capital Injections", sub: `${capital.length} entr${capital.length !== 1 ? "ies" : "y"}` },
        ].map((s) => (
          <button key={s.key} onClick={() => setActiveSection(s.key)} style={{
            background: "transparent", border: "none", borderBottom: activeSection === s.key ? "2px solid var(--gold)" : "2px solid transparent",
            color: activeSection === s.key ? "var(--gold)" : "var(--muted)", padding: "10px 20px", fontSize: 13, fontWeight: 600,
            cursor: "pointer", marginBottom: -1, fontFamily: "inherit",
          }}>
            {s.label} <span style={{ fontSize: 11, color: "var(--muted)", marginLeft: 6 }}>({s.sub})</span>
          </button>
        ))}
      </div>

      {activeSection === "capital" && (
        <div>
          {/* Capital summary */}
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(180px, 1fr))", gap: 14, marginBottom: 20 }}>
            <div style={{ background: "var(--panel)", border: "1px solid rgba(52,211,153,0.25)", borderRadius: 8, padding: 16 }}>
              <div style={{ fontSize: 10, color: "var(--muted)", marginBottom: 4 }}>Total Owner Capital</div>
              <div style={{ fontSize: 18, color: "var(--positive)", fontWeight: 600 }}>{fmt(capital.filter((c) => c.type === "capital").reduce((s, c) => s + (Number(c.amount) || 0), 0))}</div>
            </div>
            <div style={{ background: "var(--panel)", border: "1px solid rgba(96,165,250,0.3)", borderRadius: 8, padding: 16 }}>
              <div style={{ fontSize: 10, color: "var(--muted)", marginBottom: 4 }}>Other Loans Received</div>
              <div style={{ fontSize: 18, color: "var(--blue)", fontWeight: 600 }}>{fmt(capital.filter((c) => c.type === "loan").reduce((s, c) => s + (Number(c.amount) || 0), 0))}</div>
            </div>
            <div style={{ background: "var(--panel)", border: "1px solid rgba(200,168,107,0.3)", borderRadius: 8, padding: 16 }}>
              <div style={{ fontSize: 10, color: "var(--muted)", marginBottom: 4 }}>Total Injected</div>
              <div style={{ fontSize: 18, color: "var(--gold)", fontWeight: 600 }}>{fmt(totalCapitalInjected)}</div>
            </div>
          </div>

          {/* Add capital form */}
          <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 20, marginBottom: 20 }}>
            <h3 style={{ fontSize: 12, color: "var(--muted)", marginBottom: 14, textTransform: "none", letterSpacing: 1 }}>Add Capital Entry</h3>
            <div style={{ display: "flex", gap: 8, marginBottom: 14 }}>
              <button onClick={() => setCapForm({ ...capForm, type: "capital" })} style={{ background: capForm.type === "capital" ? "var(--positive)" : "var(--raised)", color: capForm.type === "capital" ? "#fff" : "var(--muted)", border: `1px solid ${capForm.type === "capital" ? "var(--positive)" : "rgba(var(--ink-rgb),0.12)"}`, padding: "7px 16px", borderRadius: 4, fontSize: 12, fontWeight: 600, cursor: "pointer" }}>
                💰 Owner Capital (Modal Sendiri)
              </button>
              <button onClick={() => setCapForm({ ...capForm, type: "loan" })} style={{ background: capForm.type === "loan" ? "var(--blue)" : "var(--raised)", color: capForm.type === "loan" ? "#fff" : "var(--muted)", border: `1px solid ${capForm.type === "loan" ? "var(--blue)" : "rgba(var(--ink-rgb),0.12)"}`, padding: "7px 16px", borderRadius: 4, fontSize: 12, fontWeight: 600, cursor: "pointer" }}>
                🏦 Loan / Other Financing
              </button>
            </div>
            <div style={{ background: "var(--page)", border: "1px solid rgba(var(--ink-rgb),0.05)", borderRadius: 4, padding: 10, fontSize: 11, color: "var(--muted)", marginBottom: 14 }}>
              {capForm.type === "capital" ? "Money you or other owners put into the business. Does not need to be repaid." : "Money from a bank or lender (not a truck installment). For truck loans, use the Fleet tab."}
            </div>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(160px, 1fr))", gap: 12 }}>
              <div><label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>Date</label><input type="date" value={capForm.date} onChange={(e) => setCapForm({ ...capForm, date: e.target.value })} /></div>
              <div><label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>{capForm.type === "capital" ? "FROM (OWNER NAME) *" : "LENDER *"}</label><input placeholder={capForm.type === "capital" ? "e.g. Sintawati" : "e.g. Bank BCA"} value={capForm.source} onChange={(e) => setCapForm({ ...capForm, source: e.target.value })} /></div>
              <div><label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>Description</label><input placeholder="e.g. Initial capital, working capital" value={capForm.description} onChange={(e) => setCapForm({ ...capForm, description: e.target.value })} /></div>
              <div><label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>AMOUNT (Rp) *</label><input type="number" placeholder="500000000" value={capForm.amount} onChange={(e) => setCapForm({ ...capForm, amount: e.target.value })} /></div>
            </div>
            <button onClick={addCapital} style={{ marginTop: 14, background: "var(--gold)", color: "var(--on-accent)", border: "none", padding: "10px 24px", borderRadius: 4, fontWeight: 700, fontSize: 13, cursor: "pointer" }}>
              + Record {capForm.type === "capital" ? "Capital" : "Loan"}
            </button>
          </div>

          {/* Capital table */}
          <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 20 }}>
            <h3 style={{ fontSize: 12, color: "var(--muted)", marginBottom: 14, textTransform: "none", letterSpacing: 1 }}>All Capital & Financing Entries ({capital.length})</h3>
            {capital.length === 0 ? (
              <div style={{ color: "var(--muted)", fontSize: 13, textAlign: "center", padding: 30 }}>No entries yet.</div>
            ) : (
              <div style={{ overflowX: "auto" }}>
              <table style={{ width: "100%", fontSize: 12, borderCollapse: "collapse", minWidth: 480 }}>
                <thead>
                  <tr style={{ color: "var(--muted)", borderBottom: "1px solid rgba(var(--ink-rgb),0.08)" }}>
                    {["DATE", "TYPE", "FROM / LENDER", "DESCRIPTION", "AMOUNT", ""].map((h) => (
                      <th key={h} style={{ textAlign: h === "AMOUNT" ? "right" : "left", padding: "6px 8px" }}>{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {[...capital].sort((a, b) => a.date.localeCompare(b.date)).map((c) => {
                    const isEditing = editCapId === c.id;
                    const iStyle = { background: "var(--raised)", border: "1px solid rgba(200,168,107,0.4)", color: "var(--ink)", padding: "4px 6px", borderRadius: 3, fontSize: 11, fontFamily: "inherit", width: "100%" };
                    if (isEditing) return (
                      <tr key={c.id} style={{ borderBottom: "1px solid rgba(var(--ink-rgb),0.05)", background: "var(--raised)" }}>
                        <td style={{ padding: "5px 6px" }}><input type="date" value={editCapForm.date} onChange={(e) => setEditCapForm({ ...editCapForm, date: e.target.value })} style={iStyle} /></td>
                        <td style={{ padding: "5px 6px" }}>
                          <select value={editCapForm.type} onChange={(e) => setEditCapForm({ ...editCapForm, type: e.target.value })} style={iStyle}>
                            <option value="capital">💰 Capital</option>
                            <option value="loan">🏦 Loan</option>
                          </select>
                        </td>
                        <td style={{ padding: "5px 6px" }}><input value={editCapForm.source} onChange={(e) => setEditCapForm({ ...editCapForm, source: e.target.value })} style={iStyle} /></td>
                        <td style={{ padding: "5px 6px" }}><input value={editCapForm.description} onChange={(e) => setEditCapForm({ ...editCapForm, description: e.target.value })} style={iStyle} /></td>
                        <td style={{ padding: "5px 6px" }}><input type="number" value={editCapForm.amount} onChange={(e) => setEditCapForm({ ...editCapForm, amount: e.target.value })} style={{ ...iStyle, textAlign: "right" }} /></td>
                        <td style={{ padding: "5px 4px", whiteSpace: "nowrap" }}>
                          <button onClick={saveEditCap} style={{ background: "var(--positive)", border: "none", color: "var(--on-solid)", fontSize: 11, padding: "4px 8px", borderRadius: 3, marginRight: 4, cursor: "pointer", fontWeight: 600 }}>✓</button>
                          <button onClick={() => setEditCapId(null)} style={{ background: "transparent", border: "1px solid rgba(var(--ink-rgb),0.15)", color: "var(--muted)", fontSize: 11, padding: "3px 8px", borderRadius: 3, cursor: "pointer" }}>✕</button>
                        </td>
                      </tr>
                    );
                    return (
                      <tr key={c.id} style={{ borderBottom: "1px solid rgba(var(--ink-rgb),0.05)" }}>
                        <td style={{ padding: "8px 8px" }}>{c.date}</td>
                        <td style={{ padding: "8px 8px" }}>
                          <span className="tag" style={{ background: c.type === "capital" ? "rgba(52,211,153,0.1)" : "rgba(var(--ink-rgb),0.06)", color: c.type === "capital" ? "var(--positive)" : "var(--nav)", border: `1px solid ${c.type === "capital" ? "#4A643C44" : "#1B3F6044"}` }}>
                            {c.type === "capital" ? "Capital" : "Loan"}
                          </span>
                        </td>
                        <td style={{ padding: "8px 8px", color: "var(--gold)" }}>{c.source}</td>
                        <td style={{ padding: "8px 8px", color: "var(--muted)" }}>{c.description}</td>
                        <td style={{ padding: "8px 8px", textAlign: "right", color: c.type === "capital" ? "var(--positive)" : "var(--blue)", fontWeight: 600 }}>{fmt(c.amount)}</td>
                        <td style={{ padding: "8px 4px", whiteSpace: "nowrap" }}>
                          <button onClick={() => { setEditCapId(c.id); setEditCapForm({ ...c }); }} style={{ background: "transparent", border: "1px solid rgba(200,168,107,0.3)", color: "var(--gold)", fontSize: 11, padding: "3px 8px", borderRadius: 3, marginRight: 4, cursor: "pointer" }}>Edit</button>
                          <button onClick={() => deleteCapital(c.id)} style={{ background: "transparent", border: "1px solid rgba(248,113,113,0.3)", color: "var(--negative)", fontSize: 11, padding: "3px 8px", borderRadius: 3, cursor: "pointer" }}>Del</button>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
                <tfoot>
                  <tr style={{ borderTop: "2px solid rgba(var(--ink-rgb),0.08)" }}>
                    <td colSpan={4} style={{ padding: "8px 8px", fontSize: 12, color: "var(--muted)" }}>Total</td>
                    <td style={{ padding: "8px 8px", textAlign: "right", color: "var(--gold)", fontWeight: 700, fontSize: 13 }}>{fmt(capital.reduce((s, c) => s + (Number(c.amount) || 0), 0))}</td>
                    <td></td>
                  </tr>
                </tfoot>
              </table>
              </div>
            )}
          </div>
        </div>
      )}

      {activeSection === "fleet" && (
      <div>

      {/* Add New Truck Form */}
      {addingTruck && (
        <div style={{ background: "var(--panel)", border: "1px solid rgba(200,168,107,0.3)", borderRadius: 8, padding: 20, marginBottom: 24 }}>
          <h3 style={{ fontSize: 12, color: "var(--gold)", marginBottom: 14, textTransform: "none", letterSpacing: 0.5, fontWeight: 700 }}>New Truck & Contract</h3>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(180px, 1fr))", gap: 12 }}>
            {[
              ["PLATE NUMBER *", "nopol", "text", "e.g. B9674UEJ"],
              ["TRUCK NAME", "name", "text", "e.g. Hino 500 2023"],
              ["VEHICLE VALUE (Rp) *", "vehicleValue", "number", "e.g. 390000000"],
              ["MONTHLY PAYMENT (Rp)", "monthlyPayment", "number", "e.g. 10877000"],
              ["TERM (MONTHS)", "termMonths", "number", "36"],
              ["CONTRACT START", "startDate", "date", ""],
              ["PURCHASE DATE", "purchaseDate", "date", ""],
              ["LENDER / DEALER", "lender", "text", "e.g. Arthadina Langgeng"],
            ].map(([label, key, type, ph]) => (
              <div key={key}>
                <label style={{ fontSize: 10, color: "var(--muted)", display: "block", marginBottom: 4 }}>{label}</label>
                <input type={type} placeholder={ph} value={newTruckForm[key]} onChange={(e) => setNewTruckForm({ ...newTruckForm, [key]: e.target.value })} style={inputStyle} />
              </div>
            ))}
            <div style={{ gridColumn: "1 / -1" }}>
              <label style={{ fontSize: 10, color: "var(--muted)", display: "block", marginBottom: 4 }}>Notes</label>
              <input placeholder="Any additional notes about this truck or contract" value={newTruckForm.notes} onChange={(e) => setNewTruckForm({ ...newTruckForm, notes: e.target.value })} style={inputStyle} />
            </div>
          </div>
          <button onClick={addTruck} style={{ marginTop: 14, background: "var(--gold)", color: "var(--on-accent)", border: "none", padding: "10px 24px", borderRadius: 4, fontWeight: 700, fontSize: 13, cursor: "pointer" }}>
            + Add Truck & Contract
          </button>
        </div>
      )}

      {/* Fleet Summary */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(160px, 1fr))", gap: 12, marginBottom: 24 }}>
        <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 16 }}>
          <div style={{ fontSize: 10, color: "var(--muted)", marginBottom: 4 }}>Total Trucks</div>
          <div style={{ fontSize: 18, color: "var(--gold)", fontWeight: 700 }}>{loans.length}</div>
        </div>
        <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 16 }}>
          <div style={{ fontSize: 10, color: "var(--muted)", marginBottom: 4 }}>Total Fleet Value</div>
          <div style={{ fontSize: 16, color: "var(--positive)" }}>{fmt(loans.reduce((s, l) => s + (l.vehicleValue || 0), 0))}</div>
        </div>
        <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 16 }}>
          <div style={{ fontSize: 10, color: "var(--muted)", marginBottom: 4 }}>Total Paid So Far</div>
          <div style={{ fontSize: 16, color: "var(--blue)" }}>{fmt(loanPayments.reduce((s, p) => s + (Number(p.amount) || 0), 0))}</div>
        </div>
        <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 16 }}>
          <div style={{ fontSize: 10, color: "var(--muted)", marginBottom: 4 }}>Monthly Obligations</div>
          <div style={{ fontSize: 16, color: "var(--pink)" }}>{fmt(loans.reduce((s, l) => s + (l.monthlyPayment || 0), 0))}</div>
        </div>
        <div style={{ background: "var(--panel)", border: "1px solid rgba(248,113,113,0.3)", borderRadius: 8, padding: 16 }}>
          <div style={{ fontSize: 10, color: "var(--muted)", marginBottom: 4 }}>Remaining Balance</div>
          <div style={{ fontSize: 16, color: "var(--negative)" }}>{fmt(loans.reduce((s, l) => {
            const paid = loanPayments.filter((p) => p.loanId === l.id).reduce((a, p) => a + p.amount, 0);
            return s + Math.max(0, (l.vehicleValue || l.principal) - paid);
          }, 0))}</div>
        </div>
      </div>

      {/* Truck Cards */}
      {loans.map((loan) => {
        const stats = getLoanStats(loan);
        const asset = assets.find((a) => a.id === loan.truckId || a.financedBy === loan.id);
        const isEditingContract = editLoanId === loan.id;

        return (
          <div key={loan.id} style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 10, padding: 24, marginBottom: 20 }}>
            {/* Truck Header */}
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "start", marginBottom: 18 }}>
              <div>
                <div style={{ fontFamily: "'Newsreader', Georgia, serif", fontSize: 18, color: "var(--gold)", fontWeight: 700 }}>{loan.purpose || asset?.name || "Truck"}</div>
                <div style={{ fontSize: 12, color: "var(--muted)", marginTop: 4 }}>Lender: <span style={{ color: "var(--muted)" }}>{loan.lender || "—"}</span></div>
              </div>
              <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
                <span style={{ background: "rgba(52,211,153,0.1)", color: "var(--positive)", border: "1px solid rgba(52,211,153,0.25)", padding: "3px 10px", borderRadius: 3, fontSize: 11, fontWeight: 600 }}>
                  ACTIVE
                </span>
                {!isEditingContract && (
                  <button onClick={() => startEditLoan(loan)} style={{ background: "transparent", border: "1px solid rgba(200,168,107,0.3)", color: "var(--gold)", fontSize: 11, padding: "4px 10px", borderRadius: 3, cursor: "pointer" }}>
                    Edit Contract
                  </button>
                )}
              </div>
            </div>

            {/* Contract Details — view or edit mode */}
            {isEditingContract ? (
              <div style={{ background: "var(--raised)", border: "1px solid rgba(200,168,107,0.3)", borderRadius: 6, padding: 16, marginBottom: 16 }}>
                <div style={{ fontSize: 12, color: "var(--gold)", marginBottom: 12, fontWeight: 600 }}>Editing Contract</div>
                <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(180px, 1fr))", gap: 10 }}>
                  {[
                    ["Purpose / Name", "purpose"], ["Lender", "lender"], ["Vehicle Value (Rp)", "vehicleValue"],
                    ["Monthly Payment (Rp)", "monthlyPayment"], ["Term (Months)", "termMonths"], ["Start Date", "startDate"],
                  ].map(([label, key]) => (
                    <div key={key}>
                      <label style={{ fontSize: 10, color: "var(--muted)", display: "block", marginBottom: 3 }}>{label}</label>
                      <input
                        type={["vehicleValue","monthlyPayment","termMonths"].includes(key) ? "number" : key === "startDate" ? "date" : "text"}
                        value={editLoanForm[key] || ""}
                        onChange={(e) => setEditLoanForm({ ...editLoanForm, [key]: e.target.value })}
                        style={editInputStyle}
                      />
                    </div>
                  ))}
                  <div style={{ gridColumn: "1 / -1" }}>
                    <label style={{ fontSize: 10, color: "var(--muted)", display: "block", marginBottom: 3 }}>Notes</label>
                    <input value={editLoanForm.notes || ""} onChange={(e) => setEditLoanForm({ ...editLoanForm, notes: e.target.value })} style={editInputStyle} />
                  </div>
                </div>
                <div style={{ display: "flex", gap: 8, marginTop: 12 }}>
                  <button onClick={saveEditLoan} style={{ background: "var(--positive)", border: "none", color: "var(--on-solid)", padding: "8px 18px", borderRadius: 4, fontWeight: 600, fontSize: 12, cursor: "pointer" }}>✓ Save Contract</button>
                  <button onClick={cancelEditLoan} style={{ background: "transparent", border: "1px solid rgba(var(--ink-rgb),0.15)", color: "var(--muted)", padding: "7px 16px", borderRadius: 4, fontSize: 12, cursor: "pointer" }}>Cancel</button>
                </div>
              </div>
            ) : (
              <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(140px, 1fr))", gap: 14, marginBottom: 16, background: "var(--page)", borderRadius: 6, padding: 14 }}>
                {[
                  ["Vehicle Value", fmt(loan.vehicleValue || loan.principal)],
                  ["Monthly Payment", fmt(loan.monthlyPayment)],
                  ["Term", `${loan.termMonths} months`],
                  ["Start Date", loan.startDate],
                  ["Months Paid", `${stats.monthsPaid} / ${loan.termMonths}`],
                  ["Months Left", `${stats.monthsLeft}`],
                  ["Total Paid", fmt(stats.totalPaid)],
                  ["Remaining", fmt(stats.remaining)],
                ].map(([label, val]) => (
                  <div key={label}>
                    <div style={{ fontSize: 10, color: "var(--muted)", marginBottom: 3 }}>{label}</div>
                    <div style={{ fontSize: 13, color: label === "Remaining" ? "var(--negative)" : label === "Total Paid" ? "var(--positive)" : "var(--ink)" }}>{val}</div>
                  </div>
                ))}
                {loan.notes && (
                  <div style={{ gridColumn: "1 / -1" }}>
                    <div style={{ fontSize: 10, color: "var(--muted)", marginBottom: 3 }}>Notes</div>
                    <div style={{ fontSize: 11, color: "var(--muted)" }}>{loan.notes}</div>
                  </div>
                )}
              </div>
            )}

            {/* Progress Bar */}
            <div style={{ marginBottom: 16 }}>
              <div style={{ display: "flex", justifyContent: "space-between", fontSize: 11, color: "var(--muted)", marginBottom: 6 }}>
                <span style={{ color: "var(--positive)" }}>{stats.pct.toFixed(1)}% paid</span>
                <span>{fmt(stats.totalPaid)} / {fmt(loan.vehicleValue || loan.principal)}</span>
              </div>
              <div style={{ background: "rgba(var(--ink-rgb),0.08)", borderRadius: 4, height: 10, overflow: "hidden" }}>
                <div style={{ width: `${stats.pct}%`, background: stats.pct >= 100 ? "var(--positive)" : "var(--gold)", height: 10, borderRadius: 4, transition: "width .5s" }} />
              </div>
            </div>

            {/* Payment History */}
            <div style={{ background: "var(--page)", borderRadius: 6, padding: 14 }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
                <div style={{ fontSize: 11, color: "var(--gold)", fontWeight: 700, textTransform: "none", letterSpacing: 0.5 }}>
                  Payment History ({stats.payments.length})
                </div>
                <button
                  onClick={() => { setAddPayLoanId(addPayLoanId === loan.id ? null : loan.id); setNewPay({ date: today(), amount: String(loan.monthlyPayment || ""), note: "" }); }}
                  style={{ background: "var(--gold)", color: "var(--on-accent)", border: "none", padding: "5px 12px", borderRadius: 3, fontSize: 11, fontWeight: 700, cursor: "pointer" }}
                >
                  + Add Payment
                </button>
              </div>

              {/* Add payment inline form */}
              {addPayLoanId === loan.id && (
                <div style={{ background: "var(--panel)", border: "1px solid rgba(200,168,107,0.2)", borderRadius: 4, padding: 12, marginBottom: 10 }}>
                  <div style={{ display: "grid", gridTemplateColumns: isMobile ? "1fr 1fr" : "1fr 1fr 2fr auto", gap: 8, alignItems: "end" }}>
                    <div>
                      <label style={{ fontSize: 10, color: "var(--muted)", display: "block", marginBottom: 3 }}>Date</label>
                      <input type="date" value={newPay.date} onChange={(e) => setNewPay({ ...newPay, date: e.target.value })} style={editInputStyle} />
                    </div>
                    <div>
                      <label style={{ fontSize: 10, color: "var(--muted)", display: "block", marginBottom: 3 }}>AMOUNT (Rp)</label>
                      <input type="number" value={newPay.amount} onChange={(e) => setNewPay({ ...newPay, amount: e.target.value })} style={editInputStyle} />
                    </div>
                    <div>
                      <label style={{ fontSize: 10, color: "var(--muted)", display: "block", marginBottom: 3 }}>Note</label>
                      <input placeholder="e.g. Installment #2" value={newPay.note} onChange={(e) => setNewPay({ ...newPay, note: e.target.value })} style={editInputStyle} />
                    </div>
                    <button onClick={() => addPayment(loan.id)} style={{ background: "var(--positive)", border: "none", color: "var(--on-solid)", padding: "6px 14px", borderRadius: 3, fontWeight: 600, fontSize: 12, cursor: "pointer" }}>✓</button>
                  </div>
                </div>
              )}

              {stats.payments.length === 0 ? (
                <div style={{ color: "var(--muted)", fontSize: 12, padding: "10px 0" }}>No payments recorded yet.</div>
              ) : (
                <div style={{ overflowX: "auto" }}>
                <table style={{ width: "100%", fontSize: 12, borderCollapse: "collapse", minWidth: 360 }}>
                  <thead>
                    <tr style={{ color: "var(--faint)" }}>
                      <th style={{ textAlign: "left", padding: "5px 6px" }}>#</th>
                      <th style={{ textAlign: "left", padding: "5px 6px" }}>Date</th>
                      <th style={{ textAlign: "left", padding: "5px 6px" }}>Note</th>
                      <th style={{ textAlign: "right", padding: "5px 6px" }}>Amount</th>
                      <th style={{ padding: "5px 6px" }}></th>
                    </tr>
                  </thead>
                  <tbody>
                    {stats.payments.map((p, idx) => {
                      const isEditingPay = editPayId === p.id;
                      if (isEditingPay) return (
                        <tr key={p.id} style={{ borderTop: "1px solid rgba(var(--ink-rgb),0.05)", background: "var(--raised)" }}>
                          <td style={{ padding: "5px 6px", color: "var(--muted)" }}>{idx + 1}</td>
                          <td style={{ padding: "5px 6px" }}><input type="date" value={editPayForm.date} onChange={(e) => setEditPayForm({ ...editPayForm, date: e.target.value })} style={{ ...editInputStyle, width: 130 }} /></td>
                          <td style={{ padding: "5px 6px" }}><input value={editPayForm.note} onChange={(e) => setEditPayForm({ ...editPayForm, note: e.target.value })} style={editInputStyle} /></td>
                          <td style={{ padding: "5px 6px" }}><input type="number" value={editPayForm.amount} onChange={(e) => setEditPayForm({ ...editPayForm, amount: e.target.value })} style={{ ...editInputStyle, textAlign: "right", width: 120 }} /></td>
                          <td style={{ padding: "5px 6px", whiteSpace: "nowrap" }}>
                            <button onClick={saveEditPay} style={{ background: "var(--positive)", border: "none", color: "var(--on-solid)", padding: "3px 8px", borderRadius: 3, fontSize: 11, cursor: "pointer", marginRight: 4 }}>✓</button>
                            <button onClick={cancelEditPay} style={{ background: "transparent", border: "1px solid rgba(var(--ink-rgb),0.15)", color: "var(--muted)", padding: "2px 7px", borderRadius: 3, fontSize: 11, cursor: "pointer" }}>✕</button>
                          </td>
                        </tr>
                      );
                      return (
                        <tr key={p.id} style={{ borderTop: "1px solid rgba(var(--ink-rgb),0.05)" }}>
                          <td style={{ padding: "6px 6px", color: "var(--muted)" }}>{idx + 1}</td>
                          <td style={{ padding: "6px 6px" }}>{p.date}</td>
                          <td style={{ padding: "6px 6px", color: "var(--muted)" }}>{p.note || "—"}</td>
                          <td style={{ padding: "6px 6px", textAlign: "right", color: "var(--positive)", fontWeight: 600 }}>{fmt(p.amount)}</td>
                          <td style={{ padding: "6px 6px", whiteSpace: "nowrap" }}>
                            <button onClick={() => startEditPay(p)} style={{ background: "transparent", border: "1px solid rgba(200,168,107,0.3)", color: "var(--gold)", fontSize: 11, padding: "2px 7px", borderRadius: 3, marginRight: 4, cursor: "pointer" }}>Edit</button>
                            <button onClick={() => deletePay(p.id, loan.id)} style={{ background: "transparent", border: "1px solid rgba(248,113,113,0.3)", color: "var(--negative)", fontSize: 11, padding: "2px 7px", borderRadius: 3, cursor: "pointer" }}>Del</button>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                  <tfoot>
                    <tr style={{ borderTop: "2px solid rgba(var(--ink-rgb),0.08)" }}>
                      <td colSpan={3} style={{ padding: "6px 6px", fontSize: 11, color: "var(--muted)" }}>Total paid</td>
                      <td style={{ padding: "6px 6px", textAlign: "right", color: "var(--positive)", fontWeight: 700 }}>{fmt(stats.totalPaid)}</td>
                      <td></td>
                    </tr>
                  </tfoot>
                </table>
                </div>
              )}
            </div>
          </div>
        );
      })}

      {loans.length === 0 && (
        <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 40, textAlign: "center", color: "var(--muted)" }}>
          <div style={{ fontSize: 32, marginBottom: 12 }}>🚚</div>
          <div style={{ fontSize: 14, marginBottom: 8 }}>No trucks added yet</div>
          <div style={{ fontSize: 12 }}>Click "+ Add Truck" to register your first truck and contract</div>
        </div>
      )}
      </div>
      )}
    </div>
  );
}


// ── BUSINESS METRICS ──────────────────────────────────────────────────────────
function BusinessMetrics({ trips, expenses, kas, loans, loanPayments, assets, capital,
  fTotalRevenue, fGrossProfit, fNetProfit, fTripCosts, fTruckOpsExpenses, fOverheadExpenses,
  fKasBalance, totalAssetsValue, totalLoanPrincipalRemaining, totalCapitalInjected, periodLabel }) {

  const isMobile = useIsMobile();
  const [chartGranularity, setChartGranularity] = useState("monthly"); // weekly | monthly | quarterly | yearly
  const [activeMetrics, setActiveMetrics] = useState(["gpPct", "netPct"]);
  const [activeAbsMetrics, setActiveAbsMetrics] = useState(["netRevenue", "grossProfitAbs"]);

  // ── Cumulative balance sheet figures (always all-time) ────────────────────
  // Formal ratios require a reconciled balance sheet and principal/interest split.
  const debtToAsset = null, debtToEquity = null, currentRatio = null;

  // ── Ratio computations (for selected period) ──────────────────────────────
  const gpPct       = fTotalRevenue > 0 ? (fGrossProfit / fTotalRevenue) * 100 : null;
  const netPct      = fTotalRevenue > 0 ? (fNetProfit / fTotalRevenue) * 100 : null;
  const opPct       = fTotalRevenue > 0 ? ((fGrossProfit - fTruckOpsExpenses) / fTotalRevenue) * 100 : null;
  const cogs_pct    = fTotalRevenue > 0 ? (fTripCosts / fTotalRevenue) * 100 : null;
  const opex_pct    = fTotalRevenue > 0 ? ((fTruckOpsExpenses + fOverheadExpenses) / fTotalRevenue) * 100 : null;
  const { revenuePerTrip, profitPerTrip } = perTripMetrics(fTotalRevenue, fNetProfit, trips);

  // ── Build time-series data from ALL trips + expenses ─────────────────────
  const buildTimeSeries = () => {
    const buckets = {};

    const getBucket = (dateStr) => {
      if (!dateStr) return null;
      const d = new Date(dateStr + "T00:00:00Z");
      if (isNaN(d)) return null;
      if (chartGranularity === "weekly") {
        // ISO week: year-W##
        const thursday = new Date(d);
        thursday.setUTCDate(d.getUTCDate() + 4 - (d.getUTCDay() || 7));
        const jan1 = new Date(Date.UTC(thursday.getUTCFullYear(), 0, 1));
        const week = Math.ceil(((thursday - jan1) / 86400000 + 1) / 7);
        return `${thursday.getUTCFullYear()}-W${String(week).padStart(2, "0")}`;
      }
      if (chartGranularity === "monthly")   return `${d.getUTCFullYear()}-${String(d.getUTCMonth()+1).padStart(2,"0")}`;
      if (chartGranularity === "quarterly") return `${d.getUTCFullYear()}-Q${Math.floor(d.getUTCMonth()/3)+1}`;
      if (chartGranularity === "yearly")    return `${d.getUTCFullYear()}`;
      return null;
    };

    // Revenue + costs from trips
    for (const t of trips) {
      const bk = getBucket(t.date);
      if (!bk) continue;
      if (!buckets[bk]) buckets[bk] = { period: bk, revenue: 0, cogs: 0, truckOps: 0, overhead: 0 };
      buckets[bk].revenue  += t.jual  || 0;
      buckets[bk].cogs     += t.total || 0;
    }
    // Driver expenses mirror trip costs and must not be deducted twice.
    for (const e of expenses.filter((x) => x.expenseType !== "driver")) {
      const bk = getBucket(e.date);
      if (!bk) continue;
      if (!buckets[bk]) buckets[bk] = { period: bk, revenue: 0, cogs: 0, truckOps: 0, overhead: 0 };
      if ((e.expenseType || "truck") === "truck") buckets[bk].truckOps += e.amount || 0;
      else if (e.expenseType === "overhead") buckets[bk].overhead += Number(e.amount) || 0;
    }

    return Object.values(buckets)
      .sort((a, b) => a.period.localeCompare(b.period))
      .map((b) => {
        const gp   = b.revenue - b.cogs;
        const op   = gp - b.truckOps;
        const net  = op - b.overhead;
        const total_exp = b.truckOps + b.overhead;
        return {
          ...b,
          grossProfit: gp,
          operatingProfit: op,
          netProfit: net,
          gpPct:        b.revenue > 0 ? +((gp / b.revenue) * 100).toFixed(1) : null,
          netPct:       b.revenue > 0 ? +((net / b.revenue) * 100).toFixed(1) : null,
          opPct:        b.revenue > 0 ? +((op / b.revenue) * 100).toFixed(1) : null,
          opexPct:      b.revenue > 0 ? +((total_exp / b.revenue) * 100).toFixed(1) : null,
          // Absolute series for secondary Y-axis (in millions for readability)
          netRevenue:   +(b.revenue / 1000000).toFixed(2),
          grossProfitAbs: +(gp / 1000000).toFixed(2),
        };
      });
  };

  const timeSeries = buildTimeSeries();

  // ── Metric config ─────────────────────────────────────────────────────────
  const METRIC_CONFIG = [
    { key: "gpPct",    label: "Gross Profit %",    color: "var(--positive)", unit: "%", ideal: "> 30%",  good: v => v >= 30,  yAxisId: "left" },
    { key: "opPct",    label: "Fleet Operating Margin %", color: "var(--blue)", unit: "%", ideal: "> 20%",  good: v => v >= 20, yAxisId: "left" },
    { key: "netPct",   label: "Recorded Margin %",       color: "var(--purple)", unit: "%", ideal: "> 15%",  good: v => v >= 15, yAxisId: "left" },
    { key: "opexPct",  label: "OpEx / Revenue %",   color: "var(--orange)", unit: "%", ideal: "< 50%",  good: v => v <= 50, yAxisId: "left" },
  ];

  const ABS_METRIC_CONFIG = [
    { key: "netRevenue",     label: "Invoiced Revenue (M)",    color: "var(--blue)", unit: "M" },
    { key: "grossProfitAbs", label: "Gross Profit (M)",   color: "var(--positive)", unit: "M" },
  ];

  const toggleAbsMetric = (key) => {
    setActiveAbsMetrics(prev =>
      prev.includes(key) ? prev.filter(k => k !== key) : [...prev, key]
    );
  };

  const RATIO_CARDS = [
    {
      label: "Gross Profit Margin",
      value: gpPct,
      unit: "%",
      ideal: "> 30%",
      good: v => v >= 30,
      color: "var(--positive)",
      desc: "Revenue kept after paying drivers & direct trip costs",
      formula: "Gross Profit / Revenue",
    },
    {
      label: "Fleet Operating Margin",
      value: opPct,
      unit: "%",
      ideal: "> 20%",
      good: v => v >= 20,
      color: "var(--blue)",
      desc: "Profit after truck operating expenses",
      formula: "(GP − Truck Ops) / Revenue",
    },
    {
      label: "Recorded Profit Margin",
      value: netPct,
      unit: "%",
      ideal: "> 15%",
      good: v => v >= 15,
      color: "var(--purple)",
      desc: "Recorded revenue less recorded trip, fleet and overhead costs",
      formula: "Recorded Profit / Revenue",
    },
    {
      label: "Direct Trip Cost Ratio",
      value: cogs_pct,
      unit: "%",
      ideal: "< 60%",
      good: v => v <= 60,
      color: "var(--pink)",
      desc: "Direct trip costs as % of revenue",
      formula: "Trip Costs / Revenue",
    },
    {
      label: "Debt-to-Asset Ratio",
      value: debtToAsset,
      unit: "%",
      ideal: "< 50%",
      good: v => v <= 50,
      color: "var(--negative)",
      desc: "How much of your assets are financed by debt",
      formula: "Total Debt / Total Assets",
      cumulative: true,
    },
    {
      label: "Debt-to-Equity",
      value: debtToEquity,
      unit: "%",
      ideal: "< 200%",
      good: v => v <= 200,
      color: "var(--orange)",
      desc: "Leverage — how much debt vs owner's equity",
      formula: "Total Debt / Equity",
      cumulative: true,
    },
    {
      label: "Current Ratio",
      value: currentRatio,
      unit: "x",
      ideal: "> 1.5x",
      good: v => v >= 1.5,
      color: "#06b6d4",
      desc: "Requires current assets and current liabilities",
      formula: "Current Assets / Current Liabilities",
      cumulative: true,
    },
    {
      label: "Revenue per Trip",
      value: revenuePerTrip,
      unit: "Rp",
      ideal: "maximise",
      good: () => true,
      color: "var(--gold)",
      desc: "Average invoiced amount per delivery",
      formula: "Total Revenue / # Trips",
    },
    {
      label: "Profit per Trip",
      value: profitPerTrip,
      unit: "Rp",
      ideal: "maximise",
      good: v => v > 0,
      color: "var(--positive)",
      desc: "Recorded profit per trip",
      formula: "Recorded Profit / # Trips",
    },
  ];

  const fmtVal = (v, unit) => {
    if (v === null || !Number.isFinite(v)) return "N/A";
    if (unit === "Rp") return fmt(Math.round(v));
    if (unit === "x") return `${v.toFixed(2)}x`;
    return `${v.toFixed(1)}%`;
  };

  const toggleMetric = (key) => {
    setActiveMetrics(prev =>
      prev.includes(key) ? prev.filter(k => k !== key) : [...prev, key]
    );
  };

  const COLORS = { "var(--positive)": "var(--positive)", "var(--blue)": "var(--blue)", "var(--purple)": "var(--purple)", "var(--orange)": "var(--orange)" };

  const CustomTooltip = ({ active, payload, label }) => {
    if (!active || !payload?.length) return null;
    return (
      <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 6, padding: "10px 14px", fontSize: 11 }}>
        <div style={{ color: "var(--gold)", fontWeight: 700, marginBottom: 6 }}>{label}</div>
        {payload.map((p, i) => {
          const isAbs = ABS_METRIC_CONFIG.some(m => m.key === p.dataKey);
          const displayVal = p.value == null ? "N/A" : isAbs ? `${p.value?.toFixed(2)}M` : `${p.value?.toFixed(1)}%`;
          return (
            <div key={i} style={{ color: p.color, marginBottom: 2 }}>
              {p.name}: <strong>{displayVal}</strong>
            </div>
          );
        })}
      </div>
    );
  };

  return (
    <div style={{ marginBottom: 24 }}>
      <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 20, marginBottom: 20 }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20, flexWrap: "wrap", gap: 12 }}>
          <div>
            <h3 style={{ fontFamily: "'Newsreader', Georgia, serif", fontSize: 14, color: "var(--gold)", fontWeight: 700, textTransform: "none", letterSpacing: 0.5 }}>
              Business Metrics
            </h3>
            <div style={{ fontSize: 11, color: "var(--muted)", marginTop: 3 }}>Ratios for {periodLabel} · Management reporting basis</div>
          </div>
        </div>

        <h3 style={{marginBottom:10}}>Profitability & Efficiency</h3>
        <div className="ratio-grid">{RATIO_CARDS.filter(m=>!m.cumulative).map(m=>{
          const na=m.value===null||!Number.isFinite(m.value);
          const isPerTrip=m.unit==="Rp";
          const good=!na&&m.good(m.value);
          const color=na?"var(--muted)":isPerTrip?"var(--ink)":good?"var(--positive)":"var(--negative)";
          return <article className="editorial-kpi" key={m.label}><div className="editorial-caption">{m.label}</div><div className="editorial-number" style={{color}}>{na?"N/A":fmtVal(m.value,m.unit)}</div><div className="editorial-caption">{m.desc}</div><details className="metric-definition"><summary>Definition & Target</summary><div>{m.formula}</div><div>Management target: {m.ideal}{!na&&!isPerTrip?(good?" · Meets target":" · Review"):""}</div></details></article>;
        })}</div>
        <section className="financial-health"><h3>Financial Health</h3><p className="editorial-caption">Formal leverage and liquidity ratios require a reconciled balance sheet, current liabilities and verified loan principal. These indicators are not estimated from incomplete records.</p>{RATIO_CARDS.filter(m=>m.cumulative).map(m=><div className="editorial-line" key={m.label}><span>{m.label}</span><span className="editorial-caption">{m.formula}</span><strong>Unavailable</strong></div>)}</section>

        {/* Trend Chart */}
        <div style={{ background: "var(--page)", borderRadius: 6, padding: 16 }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 14, flexWrap: "wrap", gap: 10 }}>
            <div style={{ fontSize: 12, color: "var(--gold)", fontWeight: 600, textTransform: "none", letterSpacing: 0.5 }}>
              Margin Trends Over Time
            </div>
            <div style={{ display: "flex", gap: 16, alignItems: "center", flexWrap: "wrap" }}>
              {/* Granularity selector */}
              <div style={{ display: "flex", gap: 4 }}>
                {["weekly", "monthly", "quarterly", "yearly"].map((g) => (
                  <button key={g} onClick={() => setChartGranularity(g)} style={{
                    background: chartGranularity === g ? "var(--gold)" : "transparent",
                    color: chartGranularity === g ? "var(--page)" : "var(--muted)",
                    border: `1px solid ${chartGranularity === g ? "var(--gold)" : "rgba(var(--ink-rgb),0.12)"}`,
                    padding: "4px 10px", borderRadius: 3, fontSize: 11, fontWeight: 600, cursor: "pointer", textTransform: "capitalize",
                  }}>
                    {g === "weekly" ? "Wk" : g === "monthly" ? "Mo" : g === "quarterly" ? "Qtr" : "Yr"}
                  </button>
                ))}
              </div>
              {/* Metric toggles */}
              <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
                {METRIC_CONFIG.map((m) => (
                  <button key={m.key} onClick={() => toggleMetric(m.key)} style={{
                    background: activeMetrics.includes(m.key) ? "color-mix(in srgb, " + m.color + " 13%, transparent)" : "transparent",
                    color: activeMetrics.includes(m.key) ? m.color : "var(--muted)",
                    border: `1px solid ${activeMetrics.includes(m.key) ? "color-mix(in srgb, " + m.color + " 40%, transparent)" : "rgba(var(--ink-rgb),0.12)"}`,
                    padding: "4px 10px", borderRadius: 3, fontSize: 11, cursor: "pointer", fontWeight: activeMetrics.includes(m.key) ? 600 : 400,
                  }}>
                    {m.label}
                  </button>
                ))}
                <span style={{ color: "rgba(var(--ink-rgb),0.2)", fontSize: 11, padding: "4px 2px" }}>|</span>
                {ABS_METRIC_CONFIG.map((m) => (
                  <button key={m.key} onClick={() => toggleAbsMetric(m.key)} style={{
                    background: activeAbsMetrics.includes(m.key) ? "color-mix(in srgb, " + m.color + " 13%, transparent)" : "transparent",
                    color: activeAbsMetrics.includes(m.key) ? m.color : "var(--muted)",
                    border: `1px solid ${activeAbsMetrics.includes(m.key) ? "color-mix(in srgb, " + m.color + " 40%, transparent)" : "rgba(var(--ink-rgb),0.12)"}`,
                    padding: "4px 10px", borderRadius: 3, fontSize: 11, cursor: "pointer", fontWeight: activeAbsMetrics.includes(m.key) ? 600 : 400,
                  }}>
                    {m.label}
                  </button>
                ))}
              </div>
            </div>
          </div>

          {timeSeries.length < 2 ? (
            <div style={{ textAlign: "center", color: "var(--muted)", fontSize: 12, padding: "40px 0" }}>
              Not enough data to draw a trend yet — import more months to see trends.
            </div>
          ) : (
            <>
              {activeAbsMetrics.length > 0 && (
                <div style={{ fontSize: 10, color: "var(--faint)", marginBottom: 4, textAlign: "right" }}>
                  Left axis: % · Right axis: millions (Rp)
                </div>
              )}
              <ResponsiveContainer width="100%" height={280}>
                <LineChart data={timeSeries} margin={{ top: 5, right: activeAbsMetrics.length > 0 ? 50 : 20, bottom: 5, left: 0 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke="var(--raised)" />
                  <XAxis dataKey="period" tick={{ fill: "var(--muted)", fontSize: 10 }} />
                  <YAxis yAxisId="left" tick={{ fill: "var(--muted)", fontSize: 10 }} unit="%" domain={["auto", "auto"]} />
                  {activeAbsMetrics.length > 0 && (
                    <YAxis yAxisId="right" orientation="right" tick={{ fill: "var(--faint)", fontSize: 10 }} unit="M" domain={["auto", "auto"]} />
                  )}
                  <Tooltip content={<CustomTooltip />} />
                  <Legend wrapperStyle={{ fontSize: 11, color: "var(--muted)" }} />
                  <ReferenceLine yAxisId="left" y={0} stroke="var(--faint)" strokeDasharray="4 2" />
                  {METRIC_CONFIG.filter(m => activeMetrics.includes(m.key)).map((m) => (
                    <Line
                      key={m.key}
                      yAxisId="left"
                      type="monotone"
                      dataKey={m.key}
                      name={m.label}
                      stroke={m.color}
                      strokeWidth={2}
                      dot={{ fill: m.color, r: 4 }}
                      activeDot={{ r: 6 }}
                    />
                  ))}
                  {ABS_METRIC_CONFIG.filter(m => activeAbsMetrics.includes(m.key)).map((m) => (
                    <Line
                      key={m.key}
                      yAxisId="right"
                      type="monotone"
                      dataKey={m.key}
                      name={m.label}
                      stroke={m.color}
                      strokeWidth={2}
                      strokeDasharray="5 3"
                      dot={{ fill: m.color, r: 3 }}
                      activeDot={{ r: 5 }}
                    />
                  ))}
                </LineChart>
              </ResponsiveContainer>
            </>
          )}

          {/* Revenue vs Cost bars */}
          <div style={{ marginTop: 24 }}>
            <div style={{ fontSize: 11, color: "var(--muted)", marginBottom: 10 }}>Invoiced Revenue vs Costs (Rp)</div>
            <ResponsiveContainer width="100%" height={200}>
              <BarChart data={timeSeries} margin={{ top: 0, right: 20, bottom: 0, left: 0 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="var(--raised)" />
                <XAxis dataKey="period" tick={{ fill: "var(--muted)", fontSize: 10 }} />
                <YAxis tick={{ fill: "var(--muted)", fontSize: 10 }} tickFormatter={(v) => v >= 1000000 ? `${(v/1000000).toFixed(1)}M` : `${(v/1000).toFixed(0)}K`} />
                <Tooltip
                  formatter={(v, name, props) => {
                    const row = props?.payload || {};
                    if (name === "Invoiced Revenue" && row.revenue > 0) {
                      const gm = ((row.grossProfit / row.revenue) * 100).toFixed(1);
                      return [`${fmt(v)} (Gross Margin: ${gm}%)`, name];
                    }
                    return [fmt(v), name];
                  }}
                  contentStyle={{ background: "var(--nav)", border: "1px solid rgba(var(--ink-rgb),0.08)", fontSize: 11 }}
                />
                <Legend wrapperStyle={{ fontSize: 11, color: "var(--muted)" }} />
                <Bar dataKey="revenue"      name="Invoiced Revenue"  fill="var(--positive)" radius={[3,3,0,0]} />
                <Bar dataKey="grossProfit"  name="Gross Profit" fill="var(--blue)" radius={[3,3,0,0]} />
                <Bar dataKey="cogs"         name="Trip Costs"   fill="var(--negative)" radius={[3,3,0,0]} />
                <Bar dataKey="truckOps"     name="Truck Ops"    fill="var(--orange)" radius={[3,3,0,0]} />
                <Bar dataKey="overhead"     name="Overhead"     fill="var(--pink)" radius={[3,3,0,0]} />
                <Bar dataKey="netProfit"    name="Recorded Profit"   fill="var(--purple)" radius={[3,3,0,0]} />
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>
      </div>
    </div>
  );
}

// ── REPORTS ──────────────────────────────────────────────────────────────────
function Reports({ trips, expenses, kas, capital, loans, assets, loanPayments, grossProfit, netProfit, totalRevenue, totalExpenses, truckOpsExpenses, overheadExpenses, tripCosts, totalCapitalInjected, totalLoansReceived, totalLoanPrincipalRemaining, totalLoanPaymentsMade, totalAssetsValue }) {
  const isMobile = useIsMobile();
  // ── Date range state ───────────────────────────────────────────────────────
  const [dateFrom, setDateFrom] = useState("");
  const [dateTo, setDateTo] = useState("");
  const [preset, setPreset] = useState("all");
  const applyPreset = (key) => {
    setPreset(key);
    if (key === "custom") return;
    const { from, to } = reportPeriodBounds(key);
    setDateFrom(from); setDateTo(to);
  };

  const inRange = (dateStr) => {
    if (!dateStr) return !dateFrom && !dateTo;
    if (dateFrom && dateStr < dateFrom) return false;
    if (dateTo && dateStr > dateTo) return false;
    return true;
  };

  // ── Filter all data by date range ──────────────────────────────────────────
  const fTrips = trips.filter((t) => inRange(t.date));
  const fExpenses = expenses.filter((e) => inRange(e.date));
  const fKas = kas.filter((k) => inRange(k.date));
  const fCapital = capital.filter((c) => inRange(c.date));
  const fLoanPayments = loanPayments.filter((p) => inRange(p.date));
  const fAssets = assets.filter((a) => inRange(a.purchaseDate));

  // ── Filtered aggregates ────────────────────────────────────────────────────
  const fTotalRevenue = fTrips.reduce((s, t) => s + t.jual, 0);
  const fTripCosts = fTrips.reduce((s, t) => s + t.total, 0);
  const fGrossProfit = fTotalRevenue - fTripCosts;
  const fTruckOpsExpenses = fExpenses.filter((e) => (e.expenseType || "truck") === "truck").reduce((s, e) => s + (Number(e.amount) || 0), 0);
  const fOverheadExpenses = fExpenses.filter((e) => e.expenseType === "overhead").reduce((s, e) => s + (Number(e.amount) || 0), 0);
  const fTotalExpenses = fTruckOpsExpenses + fOverheadExpenses;
  const fNetProfit = fGrossProfit - fTotalExpenses;
  const fCapitalInjected = fCapital.filter((c) => c.type === "capital").reduce((s, c) => s + (Number(c.amount) || 0), 0);
  const fLoansReceived = fCapital.filter((c) => c.type === "loan").reduce((s, c) => s + (Number(c.amount) || 0), 0);
  const fLoanPaymentsMade = fLoanPayments.reduce((s, p) => s + (Number(p.amount) || 0), 0);
  const fAssetsValue = fAssets.reduce((s, a) => s + (a.purchasePrice || 0), 0);
  const fKasIn = fKas.filter((k) => k.type === "in").reduce((s, k) => s + (Number(k.amount) || 0), 0);
  const fKasOut = fKas.filter((k) => k.type === "out").reduce((s, k) => s + (Number(k.amount) || 0), 0);
  const fKasBalance = fKasIn - fKasOut;
  const cashSummary = recordedCashSummary(kas, dateFrom, dateTo);
  const asOf = dateTo || today();
  const position = recordedPosition(assets, capital, loans, loanPayments, kas, asOf);
  const managementNote = "Management figures only; depreciation, accruals, tax, prepayments and interest are not independently reconciled.";
  const unclassified = fExpenses.filter(e => !["truck","overhead","driver"].includes(e.expenseType || "truck"));

  const fTruckExpByCategory = {};
  for (const e of fExpenses.filter((x) => (x.expenseType || "truck") === "truck")) fTruckExpByCategory[e.category] = (fTruckExpByCategory[e.category] || 0) + (Number(e.amount) || 0);
  const fOverheadExpByCategory = {};
  for (const e of fExpenses.filter((x) => x.expenseType === "overhead")) fOverheadExpByCategory[e.category] = (fOverheadExpByCategory[e.category] || 0) + (Number(e.amount) || 0);

  const periodLabel = (dateFrom || dateTo) ? `${dateFrom || "earliest"} to ${dateTo || "today"}` : "All time";
  const fileLabel = (dateFrom || dateTo) ? `${dateFrom || "all"}_to_${dateTo || "today"}` : "all_time";

  // ── Build individual report builders ───────────────────────────────────────
  const buildPL = () => {
    const operatingProfit = fGrossProfit - fTruckOpsExpenses;
    return [
      ["Kin Kin Trukindo, Ltd. — PROFIT & LOSS STATEMENT"],
      ["Period:", periodLabel],
      ["Basis:", managementNote],
      ["Generated:", new Date().toLocaleDateString("en-US")],
      [],
      ["", "", "AMOUNT (IDR)"],
      ["REVENUE", "", ""],
      ["  Freight Revenue (Invoiced)", "", fTotalRevenue],
      ["TOTAL REVENUE", "", fTotalRevenue],
      [],
      ["COST OF SERVICES (Direct Trip Costs)", "", ""],
      ["  Driver Allowances", "", fTrips.reduce((s, t) => s + t.sangu, 0)],
      ["  Trip Misc Costs", "", fTrips.reduce((s, t) => s + t.lainAmt, 0)],
      ["TOTAL COST OF SERVICES", "", fTripCosts],
      [],
      ["GROSS PROFIT", "", fGrossProfit],
      ["Gross Margin %", "", fTotalRevenue > 0 ? `${((fGrossProfit / fTotalRevenue) * 100).toFixed(1)}%` : "—"],
      [],
      ["TRUCK OPERATING EXPENSES", "", ""],
      ...Object.entries(fTruckExpByCategory).map(([cat, amt]) => [`  ${cat}`, "", amt]),
      ["TOTAL TRUCK OPS EXPENSES", "", fTruckOpsExpenses],
      [],
      ["Fleet Operating Profit", "", operatingProfit],
      [],
      ["OVERHEAD EXPENSES (SG&A)", "", ""],
      ...Object.entries(fOverheadExpByCategory).map(([cat, amt]) => [`  ${cat}`, "", amt]),
      ["TOTAL OVERHEAD EXPENSES", "", fOverheadExpenses],
      [],
      ["Recorded Profit / (Loss)", "", fNetProfit],
      ["Recorded Margin %", "", fTotalRevenue > 0 ? `${((fNetProfit / fTotalRevenue) * 100).toFixed(1)}%` : "—"],
    ];
  };

  const buildIncomeStatement = () => {
    const operatingProfit = fGrossProfit - fTruckOpsExpenses;
    return [
      ["Kin Kin Trukindo, Ltd. — INCOME STATEMENT"],
      ["Period:", periodLabel],
      ["Basis:", managementNote],
      ["Generated:", new Date().toLocaleDateString("en-US")],
      [],
      ["REVENUE DETAIL (from Trips)", "", "", "", ""],
      ["DATE", "INVOICE NO", "DESTINATION", "TRUCK", "AMOUNT (IDR)"],
      ...fTrips.map((t) => [t.date, t.invNo, t.destination, t.nopol, t.jual]),
      ["TOTAL REVENUE", "", "", "", fTotalRevenue],
      [],
      ["INCOME STATEMENT SUMMARY", "", "", "", ""],
      ["Total Revenue", "", "", "", fTotalRevenue],
      ["Less: Cost of Services", "", "", "", -fTripCosts],
      ["Gross Profit", "", "", "", fGrossProfit],
      ["Less: Truck Operating Expenses", "", "", "", -fTruckOpsExpenses],
      ["Fleet Operating Profit", "", "", "", operatingProfit],
      ["Less: Overhead Expenses", "", "", "", -fOverheadExpenses],
      ["Recorded Profit", "", "", "", fNetProfit],
    ];
  };

  const buildCashFlow = () => [
    ["Kin Kin Trukindo, Ltd. — RECORDED CASH MOVEMENTS"],
    ["Period:", periodLabel],
    ["Basis:", "Main cash ledger only; not a classified statutory cash flow statement. Internal transfers may be included. No inferred customer collections."],
    ["Excluded invalid/undated cash rows:", cashSummary.excluded],
    ["Opening recorded cash", "", cashSummary.opening],
    ["Recorded cash inflows", "", cashSummary.inflows],
    ["Recorded cash outflows", "", -cashSummary.outflows],
    ["Net recorded movement", "", cashSummary.net],
    ["Closing recorded cash", "", cashSummary.closing],
    [],
    ["DATE","DESCRIPTION","TYPE","AMOUNT (IDR)"],
    ...fKas.map(k => [k.date,k.description,k.type,k.amount]),
  ];

  const buildBalanceSheet = () => [
    ["Kin Kin Trukindo, Ltd. — RECORDED FINANCIAL POSITION (PROVISIONAL)"],
    ["As of:", asOf],
    ["Basis:", "Recorded main cash and historical purchase cost only; not a complete balance sheet. Undated entries excluded from position."],
    ["Cash ledger balance", "", position.cash],
    ["Fleet historical purchase cost", "", position.fleetCost],
    ["Recorded owner capital", "", position.ownerCapital],
    ["Recorded original loan amounts (unverified)", "", position.loanRecorded],
    ["Recorded loan installments (principal and interest not split)", "", position.loanInstallments],
    ["Outstanding principal", "", "Unavailable — lender reconciliation required"],
    ["Total assets, liabilities, equity and retained earnings", "", "Unavailable — complete reconciled accounts required"],
    ["Current ratio and leverage ratios", "", "Unavailable"],
  ];

  const buildTripLog = () => [
    ["Kin Kin Trukindo, Ltd. — TRIP LOG"],
    ["Period:", periodLabel],
    [],
    ["DATE", "INV NO", "DESTINATION", "PLATE", "CONTAINER", "DRIVER ALLOW.", "MISC LABEL", "MISC AMT", "TOTAL COST", "INVOICED", "PROFIT"],
    ...fTrips.map((t) => [t.date, t.invNo, t.destination, t.nopol, t.contNo, t.sangu, t.lainLabel, t.lainAmt, t.total, t.jual, t.profit]),
    [],
    ["TOTALS", "", "", "", "", fTrips.reduce((s, t) => s + t.sangu, 0), "", fTrips.reduce((s, t) => s + t.lainAmt, 0), fTripCosts, fTotalRevenue, fGrossProfit],
  ];

  const buildExpenseLog = () => [
    ["Kin Kin Trukindo, Ltd. — EXPENSE LOG"],
    ["Period:", periodLabel],
    [],
    ["DATE", "TYPE", "CATEGORY", "DESCRIPTION", "TRUCK / VENDOR", "AMOUNT"],
    ...fExpenses.map((e) => [e.date, e.expenseType === "driver" ? "Direct trip cost (mirror)" : e.expenseType === "overhead" ? "Overhead" : (e.expenseType || "truck") === "truck" ? "Truck" : "Unclassified", e.category, e.description, e.expenseType === "overhead" ? (e.vendor || "") : (e.truck || ""), e.amount]),
    [],
    ["SUBTOTAL — TRUCK OPS", "", "", "", "", fTruckOpsExpenses],
    ["SUBTOTAL — OVERHEAD", "", "", "", "", fOverheadExpenses],
    ["SUBTOTAL — DIRECT TRIP COST MIRRORS (not added to P&L again)", "", "", "", "", fExpenses.filter(e => e.expenseType === "driver").reduce((n,e) => n+Number(e.amount || 0),0)],
    ["TOTAL ALL EXPENSE LOG ROWS", "", "", "", "", fExpenses.reduce((n,e) => n+Number(e.amount || 0),0)],
    ["TOTAL ADDITIONAL P&L EXPENSES", "", "", "", "", fTotalExpenses],
  ];

  // ── Preview + Download state ──────────────────────────────────────────────
  const [reportPreview, setReportPreview] = useState(null); // { title, icon, color, rows, downloadFn }

  const openPreview = (title, icon, color, buildFn, downloadFn) => {
    setReportPreview({ title, icon, color, rows: buildFn(), downloadFn });
  };

  // ── Download functions ────────────────────────────────────────────────────
  const downloadSingle = async (reportName, buildFn, sheetName) => {
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(buildFn());
    ws["!cols"] = [{ wch: 40 }, { wch: 20 }, { wch: 20 }, { wch: 20 }, { wch: 20 }];
    XLSX.utils.book_append_sheet(wb, ws, sheetName);
    XLSX.writeFile(wb, `KinKin_${reportName}_${fileLabel}.xlsx`);
  };

  const downloadAll = async () => {
    const wb = XLSX.utils.book_new();
    const sheets = [
      ["P&L", buildPL()],
      ["Income Statement", buildIncomeStatement()],
      ["Cash Flow", buildCashFlow()],
      ["Balance Sheet", buildBalanceSheet()],
      ["Trip Log", buildTripLog()],
      ["Expense Log", buildExpenseLog()],
    ];
    for (const [name, data] of sheets) {
      const ws = XLSX.utils.aoa_to_sheet(data);
      ws["!cols"] = [{ wch: 40 }, { wch: 20 }, { wch: 20 }, { wch: 20 }, { wch: 20 }];
      XLSX.utils.book_append_sheet(wb, ws, name);
    }
    XLSX.writeFile(wb, `KinKin_Full_Reports_${fileLabel}.xlsx`);
  };

  const Section = ({ title, rows, total, totalLabel = "TOTAL", color = "var(--positive)" }) => (
    <div style={{ marginBottom: 8 }}>
      <div style={{ fontSize: 11, color: "var(--gold)", marginBottom: 6, textTransform: "none", letterSpacing: 0.5, borderBottom: "1px solid rgba(var(--ink-rgb),0.08)", paddingBottom: 4, fontWeight: 600 }}>{title}</div>
      {rows.map(([label, amt], i) => (
        <div key={i} style={{ display: "flex", justifyContent: "space-between", padding: "4px 0", fontSize: 13, color: "var(--muted)" }}>
          <span>{label}</span><span>{fmt(amt)}</span>
        </div>
      ))}
      <div style={{ display: "flex", justifyContent: "space-between", padding: "6px 0", fontSize: 13, fontWeight: 600, color, borderTop: "1px solid rgba(var(--ink-rgb),0.08)", marginTop: 4 }}>
        <span>{totalLabel}</span><span>{fmt(total)}</span>
      </div>
    </div>
  );

  const ReportCard = ({ title, description, buildFn, downloadFn }) => (
    <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 18, display: "flex", flexDirection: "column", gap: 12 }}>
      <div>
        <div style={{ fontSize: 14, color: "var(--gold)", fontWeight: 700, fontFamily: "'Newsreader', Georgia, serif", marginBottom: 4 }}>{title}</div>
        <div style={{ fontSize: 11, color: "var(--muted)" }}>{description}</div>
      </div>
      <div style={{ display: "flex", gap: 8, marginTop: "auto" }}>
        <button onClick={() => openPreview(title, "", "var(--gold)", buildFn, downloadFn)} style={{ flex: 1, background: "rgba(var(--ink-rgb),0.06)", color: "var(--ink)", border: "1px solid rgba(var(--ink-rgb),0.12)", padding: "8px 12px", borderRadius: 4, fontWeight: 600, fontSize: 12, cursor: "pointer" }}>
          Preview
        </button>
        <button onClick={downloadFn} style={{ flex: 1, background: "var(--gold)", color: "var(--on-accent)", border: "none", padding: "8px 12px", borderRadius: 4, fontWeight: 600, fontSize: 12, cursor: "pointer" }}>
          Download
        </button>
      </div>
    </div>
  );

  // ── Report Preview Modal ──────────────────────────────────────────────────
  const ReportPreviewModal = () => {
    if (!reportPreview) return null;
    const { title, icon, color, rows, downloadFn } = reportPreview;
    const columnCount = rows.reduce((max,row)=>Math.max(max,row.length),5);

    // Determine if a row is a header/total row (empty value or string value in col 2)
    const isSectionHeader = (row) => row.length >= 1 && (row[1] === "" || row[1] == null) && row[2] == null && row[0] && typeof row[0] === "string" && !row[0].startsWith(" ");
    const isTotalRow = (row) => typeof row[0] === "string" && (row[0].startsWith("Recorded Profit") || row[0].startsWith("Fleet Operating Profit") || row[0].toUpperCase().startsWith("TOTAL") || row[0].toUpperCase().startsWith("NET ") || row[0].toUpperCase().startsWith("GROSS ") || row[0].toUpperCase().startsWith("OPERATING "));
    const isEmpty = (row) => row.every((c) => c === "" || c == null);

    return (
      <div className="mobile-overlay" style={{ position: "fixed", top: 0, left: 0, right: 0, bottom: 0, background: "rgba(0,0,0,0.88)", zIndex: 1200, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
        <div className="report-preview" role="dialog" aria-modal="true" aria-label={title} style={{ background: "var(--page)", border: `1px solid color-mix(in srgb, ${color} 53%, transparent)`, borderRadius: 10, width: "100%", maxWidth: 900, maxHeight: "92vh", display: "flex", flexDirection: "column" }}>

          {/* Modal header */}
          <div className="report-preview-header" style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "18px 24px", borderBottom: "1px solid rgba(var(--ink-rgb),0.08)" }}>
            <div>
              <div style={{ fontFamily: "'Newsreader', Georgia, serif", fontSize: 18, color: "var(--gold)", fontWeight: 700 }}>{title}</div>
              <div style={{ fontSize: 11, color: "var(--muted)", marginTop: 2 }}>Period: {periodLabel}</div>
            </div>
            <div style={{ display: "flex", gap: 8 }}>
              <button onClick={downloadFn} style={{ background: "var(--gold)", color: "var(--on-accent)", border: "none", padding: "9px 20px", borderRadius: 4, fontWeight: 700, fontSize: 12, cursor: "pointer" }}>
                Download Excel
              </button>
              <button onClick={() => setReportPreview(null)} style={{ background: "transparent", color: "var(--muted)", border: "1px solid rgba(var(--ink-rgb),0.08)", padding: "8px 14px", borderRadius: 4, fontSize: 12, cursor: "pointer" }}>
                ✕ Close
              </button>
            </div>
          </div>

          {/* Table */}
          <div className="report-preview-scroll" tabIndex={0} aria-label="Scrollable report table" style={{ overflow:"auto",minHeight:0,padding: "16px 24px", flex: 1 }}>
            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
              <tbody>
                {rows.map((row, i) => {
                  if (isEmpty(row)) return <tr key={i}><td colSpan={columnCount} style={{ padding: "5px 0" }}></td></tr>;

                  const isHeader = isSectionHeader(row);
                  const isTotal = isTotalRow(row);
                  const isTitle = i === 0; // First row is always the report title
                  const isSubLabel = typeof row[0] === "string" && row[0].startsWith("  "); // indented

                  if (isTitle) return (
                    <tr key={i}>
                      <td colSpan={columnCount} style={{ padding: "6px 8px 14px", fontFamily: "'Newsreader', Georgia, serif", fontSize: 15, color, fontWeight: 700 }}>{row[0]}</td>
                    </tr>
                  );

                  if (isHeader) return (
                    <tr key={i}>
                      <td colSpan={columnCount} style={{ padding: "14px 8px 4px", fontSize: 11, color: "var(--gold)", fontWeight: 700, textTransform: "none", letterSpacing: 0.5, borderBottom: "1px solid rgba(var(--ink-rgb),0.08)" }}>
                        {row[0]}
                      </td>
                    </tr>
                  );

                  // Normal data row — up to 5 columns
                  const cells = Array.from({ length: columnCount }, (_, j) => row[j] ?? "");
                  const hasAmount = cells.some((c, j) => j > 0 && typeof c === "number");
                  const lastNumIdx = cells.map((c) => typeof c === "number").lastIndexOf(true);

                  return (
                    <tr key={i} style={{
                      borderBottom: isTotal ? "2px solid rgba(var(--ink-rgb),0.12)" : "1px solid rgba(var(--ink-rgb),0.05)",
                      background: isTotal ? "var(--page)" : "transparent",
                    }}>
                      {cells.map((cell, j) => {
                        const isNum = typeof cell === "number";
                        const isAmtCol = j === lastNumIdx && isNum;
                        return (
                          <td key={j} style={{
                            padding: isTotal ? "8px 8px" : "5px 8px",
                            textAlign: isNum ? "right" : "left",
                            color: isTotal && isAmtCol
                              ? (cell < 0 ? "var(--negative)" : "var(--positive)")
                              : isNum
                              ? (cell < 0 ? "#ef444499" : "var(--muted)")
                              : isSubLabel && j === 0 ? "var(--muted)" : "var(--ink)",
                            fontWeight: isTotal ? 700 : 400,
                            fontSize: isTotal ? 13 : 12,
                            paddingLeft: isSubLabel && j === 0 ? 20 : undefined,
                            fontFamily: "inherit",
                          }}>
                            {isNum
                              ? cell < 0
                                ? `(${fmt(Math.abs(cell))})`
                                : fmt(cell)
                              : cell}
                          </td>
                        );
                      })}
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          {/* Footer */}
          <div style={{ padding: "12px 24px", borderTop: "1px solid rgba(var(--ink-rgb),0.08)", fontSize: 11, color: "var(--muted)", display: "flex", justifyContent: "space-between" }}>
            <span>{rows.filter((r) => !r.every((c) => c === "" || c == null)).length} rows</span>
            <span>Generated {new Date().toLocaleString("en-US", { dateStyle: "medium", timeStyle: "short" })}</span>
          </div>
        </div>
      </div>
    );
  };


  const operatingProfit = fGrossProfit - fTruckOpsExpenses;

  return (
    <div>
      {/* Report Preview Modal */}
      <ReportPreviewModal />
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
        <h2 style={{ fontFamily: "'Newsreader', Georgia, serif", fontSize: 20, color: "var(--ink)", letterSpacing: 0.3, fontWeight: 700 }}>Financial Reports</h2>
      </div>

      <p style={{ fontSize: 13, marginBottom: 16 }}>{managementNote} {unclassified.length > 0 && <strong>{unclassified.length} unclassified expense rows excluded from the management P&L.</strong>}</p>
      {/* Date Range Picker */}
      <div style={{ background: "var(--panel)", border: "1px solid rgba(200,168,107,0.3)", borderRadius: 8, padding: 20, marginBottom: 24 }}>
        <div style={{ fontSize: 12, color: "var(--gold)", marginBottom: 12, fontWeight: 600, textTransform: "none", letterSpacing: 0.5 }}>Report Period</div>

        <div style={{ display: "flex", gap: 6, marginBottom: 14, flexWrap: "wrap" }}>
          {[
            { key: "all", label: "All Time" },
            { key: "thisMonth", label: "This Month" },
            { key: "lastMonth", label: "Last Month" },
            { key: "thisQuarter", label: "This Quarter" },
            { key: "ytd", label: "Year to Date" },
            { key: "lastYear", label: "Last Year" },
            { key: "custom", label: "Custom" },
          ].map((p) => (
            <button key={p.key} onClick={() => applyPreset(p.key)} style={{
              background: preset === p.key ? "var(--gold)" : "var(--raised)",
              color: preset === p.key ? "var(--page)" : "var(--muted)",
              border: `1px solid ${preset === p.key ? "var(--gold)" : "rgba(var(--ink-rgb),0.12)"}`,
              padding: "6px 12px", borderRadius: 4, fontSize: 11, fontWeight: 600
            }}>
              {p.label}
            </button>
          ))}
        </div>

        <div style={{ display: "grid", gridTemplateColumns: isMobile ? "1fr 1fr" : "1fr 1fr 2fr", gap: 12, alignItems: "end" }}>
          <div>
            <label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>From Date</label>
            <input type="date" value={dateFrom} onChange={(e) => { setDateFrom(e.target.value); setPreset("custom"); }} />
          </div>
          <div>
            <label style={{ fontSize: 11, color: "var(--muted)", display: "block", marginBottom: 4 }}>To Date</label>
            <input type="date" value={dateTo} onChange={(e) => { setDateTo(e.target.value); setPreset("custom"); }} />
          </div>
          <div style={{ background: "var(--page)", padding: 10, borderRadius: 4, fontSize: 11, color: "var(--muted)", gridColumn: isMobile ? "1 / -1" : "auto" }}>
            <strong style={{ color: "var(--gold)" }}>Active period:</strong> {periodLabel}<br />
            <span style={{ color: "var(--muted)" }}>{fTrips.length} trips · {fExpenses.length} expenses</span>
          </div>
        </div>
      </div>

      <h3>Financial Performance</h3>
      <EditorialKpis items={[["Invoiced Revenue",fmt(fTotalRevenue),"var(--blue)"],["Trip Gross Profit",fmt(fGrossProfit),"var(--positive)"],["Fleet Operating Profit",fmt(operatingProfit),"var(--blue)"],["Recorded Profit",fmt(fNetProfit),fNetProfit>=0?"var(--positive)":"var(--negative)"],["Recorded Margin",fTotalRevenue>0?(fNetProfit/fTotalRevenue*100).toFixed(1)+"%":"N/A","var(--gold-text)"]]} />
      <RevenueComposition revenue={fTotalRevenue} tripCosts={fTripCosts} truckOps={fTruckOpsExpenses} overhead={fOverheadExpenses} recordedProfit={fNetProfit} />

      {/* ── BUSINESS METRICS ────────────────────────────────────────────────── */}
      <BusinessMetrics
        trips={fTrips}
        expenses={fExpenses}
        kas={kas}
        loans={loans}
        loanPayments={loanPayments}
        assets={assets}
        capital={capital}
        fTotalRevenue={fTotalRevenue}
        fGrossProfit={fGrossProfit}
        fNetProfit={fNetProfit}
        fTripCosts={fTripCosts}
        fTruckOpsExpenses={fTruckOpsExpenses}
        fOverheadExpenses={fOverheadExpenses}
        fKasBalance={fKasBalance}
        totalAssetsValue={totalAssetsValue}
        totalLoanPrincipalRemaining={totalLoanPrincipalRemaining}
        totalCapitalInjected={totalCapitalInjected}
        periodLabel={periodLabel}
      />

      {/* Individual Report Download Cards */}
      <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 20, marginBottom: 24 }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 14 }}>
          <div>
            <h3 style={{ fontFamily: "'Newsreader', Georgia, serif", fontSize: 14, color: "var(--gold)", fontWeight: 700, textTransform: "none", letterSpacing: 0.5 }}>Financial Statements & Logs</h3>
            <div style={{ fontSize: 11, color: "var(--muted)", marginTop: 4 }}>Period reports use the selected dates; financial position uses the end date.</div>
          </div>
          <button onClick={downloadAll} style={{ background: "var(--gold)", color: "var(--on-accent)", border: "none", padding: "10px 20px", borderRadius: 4, fontWeight: 700, fontSize: 12 }}>
            Download All as One File
          </button>
        </div>

        <div style={{ display: "grid", gridTemplateColumns: isMobile ? "1fr" : "1fr 1fr", gap: 12 }}>
          <ReportCard title="Profit & Loss (Management)" description="Management P&L; recorded revenue and costs, not statutory profit" buildFn={buildPL} downloadFn={() => downloadSingle("Profit_Loss", buildPL, "P&L")} />
          <ReportCard title="Income Statement" description="Revenue detail from trips + summary income breakdown" buildFn={buildIncomeStatement} downloadFn={() => downloadSingle("Income_Statement", buildIncomeStatement, "Income Statement")} />
          <ReportCard title="Cash Flow Statement (Provisional)" description="Actual main cash ledger movements; classification pending" buildFn={buildCashFlow} downloadFn={() => downloadSingle("Cash_Flow", buildCashFlow, "Cash Flow")} />
          <ReportCard title="Balance Sheet (Provisional)" description="Recorded position as of report end; reconciliation required" buildFn={buildBalanceSheet} downloadFn={() => downloadSingle("Balance_Sheet", buildBalanceSheet, "Balance Sheet")} />
          <ReportCard title="Trip Log" description="Detailed trip-by-trip breakdown with all costs and invoice amounts" buildFn={buildTripLog} downloadFn={() => downloadSingle("Trip_Log", buildTripLog, "Trip Log")} />
          <ReportCard title="Expense Log" description="All truck & overhead expenses itemized by category" buildFn={buildExpenseLog} downloadFn={() => downloadSingle("Expense_Log", buildExpenseLog, "Expense Log")} />
        </div>
      </div>

      {/* Visual P&L Preview */}
      <div style={{ display: "grid", gridTemplateColumns: isMobile ? "1fr" : "1fr 1fr", gap: 20 }}>
        <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 24 }}>
          <h3 style={{ fontFamily: "'Newsreader', Georgia, serif", fontSize: 16, color: "var(--gold)", letterSpacing: 0.3, fontWeight: 700, marginBottom: 18 }}>Profit & Loss Preview</h3>
          <Section title="Revenue" rows={[["Freight Revenue", fTotalRevenue]]} total={fTotalRevenue} totalLabel="GROSS REVENUE" />
          <Section title="Cost of Services" rows={[["Driver Allowances", fTrips.reduce((s, t) => s + t.sangu, 0)], ["Misc Trip Costs", fTrips.reduce((s, t) => s + t.lainAmt, 0)]]} total={fTripCosts} totalLabel="TOTAL COGS" color="var(--negative)" />
          <div style={{ display: "flex", justifyContent: "space-between", padding: "10px 0", fontSize: 15, fontWeight: 700, color: "var(--blue)", borderTop: "2px solid rgba(var(--ink-rgb),0.12)", marginTop: 8 }}>
            <span>Gross Profit</span><span>{fmt(fGrossProfit)}</span>
          </div>
          <Section title="Truck Operating Expenses" rows={Object.entries(fTruckExpByCategory).length ? Object.entries(fTruckExpByCategory) : [["No truck expenses", 0]]} total={fTruckOpsExpenses} totalLabel="TOTAL TRUCK OPS" color="var(--gold)" />
          <div style={{ display: "flex", justifyContent: "space-between", padding: "10px 0", fontSize: 15, fontWeight: 700, color: "var(--blue)", borderTop: "1px solid rgba(var(--ink-rgb),0.12)", marginTop: 8 }}>
            <span>Fleet Operating Profit</span><span>{fmt(operatingProfit)}</span>
          </div>
          <Section title="Overhead (SG&A)" rows={Object.entries(fOverheadExpByCategory).length ? Object.entries(fOverheadExpByCategory) : [["No overhead", 0]]} total={fOverheadExpenses} totalLabel="TOTAL OVERHEAD" color="var(--muted)" />
          <div style={{ display: "flex", justifyContent: "space-between", padding: "10px 0", fontSize: 16, fontWeight: 700, color: fNetProfit >= 0 ? "var(--positive)" : "var(--negative)", borderTop: "2px solid rgba(200,168,107,0.35)", marginTop: 8 }}>
            <span>Recorded Profit / (Loss)</span><span>{fmt(fNetProfit)}</span>
          </div>
        </div>

        <div style={{ display: "flex", flexDirection: "column", gap: 20 }}>
          <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 24 }}>
            <h3>Recorded Cash Movements</h3>
            <p style={{ fontSize: 12, margin: "8px 0" }}>Main cash ledger only; internal transfers may be included. Not a classified cash flow statement.</p>
            <Section title="Cash Ledger" rows={[["Opening Recorded Cash", cashSummary.opening], ["Inflows", cashSummary.inflows], ["Outflows", -cashSummary.outflows], ["Net Movement", cashSummary.net]]} total={cashSummary.closing} totalLabel="Closing Recorded Cash" />
            {cashSummary.excluded > 0 && <p role="alert">{cashSummary.excluded} invalid or undated cash entries excluded.</p>}
          </div>
          <div style={{ background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 24 }}>
            <h3>Recorded Financial Position</h3>
            <p style={{ fontSize: 12, margin: "8px 0" }}>As of {asOf} · provisional, not a complete balance sheet.</p>
            {[["Main Cash",position.cash],["Fleet Purchase Cost",position.fleetCost],["Recorded Owner Capital",position.ownerCapital],["Original Recorded Loan Amounts",position.loanRecorded],["Recorded Installments",position.loanInstallments]].map(([label,amount]) => <div key={label} style={{display:"flex",justifyContent:"space-between",gap:12,padding:"8px 0",borderBottom:"1px solid rgba(var(--ink-rgb),0.08)"}}><span>{label}</span><strong>{fmt(amount)}</strong></div>)}
            <p style={{ fontSize: 12, marginTop: 12 }}>Outstanding principal, net assets, retained earnings and equity are unavailable until loan, asset and accrual records are reconciled.</p>
          </div>
        </div>
      </div>
    </div>
  );
}

// ── SETTINGS ──────────────────────────────────────────────────────────────────
function DashboardAccess() {
  const [emails, setEmails] = useState([]);
  const [email, setEmail] = useState("");
  const [busy, setBusy] = useState(false);
  const [loaded, setLoaded] = useState(false);
  const [message, setMessage] = useState("");
  const [remove, setRemove] = useState(null);
  async function refresh() {
    const { data, error } = await supabase.rpc("kinkin_list_dashboard_access");
    if (error) throw error;
    setEmails(data || []); setLoaded(true);
  }
  useEffect(() => { refresh().catch(() => setMessage("Access settings could not be loaded. Check the connection and database migration, then retry.")); }, []);
  async function save(address, allowed) {
    setBusy(true); setMessage("");
    try {
      const { error } = await supabase.rpc("kinkin_set_dashboard_access", { p_email: address.trim().toLowerCase(), p_allowed: allowed });
      if (error) throw error;
      setEmail(""); setRemove(null);
      await refresh();
      setMessage(allowed ? "Email authorized. They can select ‘Email me a sign-in link’ on the login page. No invitation was sent." : "Dashboard access removed.");
    } catch (error) { setMessage(error.message || "Could not update access. Please retry."); }
    finally { setBusy(false); }
  }
  return <section style={{ background: "var(--panel)", border: "1px solid color-mix(in srgb, var(--gold) 33%, transparent)", borderRadius: 8, padding: 22, marginBottom: 20 }}>
    <h3 style={{ marginTop: 0, color: "var(--gold)" }}>Dashboard Access</h3>
    <p style={{ fontSize: 13, lineHeight: 1.6 }}>Authorize individual email addresses. Added users can view, edit, import, and delete accounting records. Only the owner can manage access.</p>
    <form onSubmit={e => { e.preventDefault(); save(email, true); }}>
      <label htmlFor="access-email">Email address</label>
      <input id="access-email" type="email" required maxLength={254} value={email} onChange={e => setEmail(e.target.value)} placeholder="name@company.com" style={authInput} />
      <button style={authButton} disabled={busy || !loaded}>Add authorized email</button>
    </form>
    {!loaded && <button style={{ ...authButton, marginTop: 12 }} disabled={busy} onClick={() => { setBusy(true); refresh().catch(() => setMessage("Could not load access settings.")).finally(() => setBusy(false)); }}>Retry loading</button>}
    <ul style={{ padding: 0, listStyle: "none" }}>{emails.map(entry => <li key={entry.email} style={{ padding: "14px 0", borderBottom: "1px solid var(--rule)", display: "flex", gap: 12, justifyContent: "space-between", flexWrap: "wrap" }}>
      <div style={{ overflowWrap: "anywhere" }}>{entry.email}<small style={{ display: "block", opacity: .65, marginTop: 4 }}>{entry.role === "owner" ? "Owner · protected" : entry.status}</small></div>
      {entry.role !== "owner" && <button style={{ ...authButton, background: "#4b2430", color: "#fecaca" }} disabled={busy} onClick={() => setRemove(entry.email)}>Remove</button>}
    </li>)}</ul>
    {remove && <div role="alertdialog" aria-label="Remove dashboard access" style={{ padding: 16, border: "1px solid var(--negative)", borderRadius: 6 }}>
      <p>Remove access for {remove}? Their next request to load or save records will be blocked.</p>
      <button style={authButton} disabled={busy} onClick={() => save(remove, false)}>Remove access</button>{" "}<button style={authButton} disabled={busy} onClick={() => setRemove(null)}>Cancel</button>
    </div>}
    {message && <p role="status" style={{ fontSize: 13 }}>{message}</p>}
  </section>;
}

function Settings({ isOwner, activityLog, kas, expenses, trips, pettyHolders, pettyTopups, loans, loanPayments, kasBalance, showToast, importLogs, undoImport, resetAll }) {
  const [curPwd, setCurPwd] = useState("");
  const [newPwd, setNewPwd] = useState("");
  const [confPwd, setConfPwd] = useState("");
  const [pwdErr, setPwdErr] = useState("");
  const [actPage, setActPage] = useState(25);
  const [auditResults, setAuditResults] = useState(null);
  const [auditing, setAuditing] = useState(false);
  const [importHistoryOpen, setImportHistoryOpen] = useState(false);
  const [undoTarget, setUndoTarget] = useState(null);
  const [undoPwd, setUndoPwd] = useState("");
  const [undoErr, setUndoErr] = useState("");
  const [showReset, setShowReset] = useState(false);
  const [resetPwd, setResetPwd] = useState("");
  const [resetErr, setResetErr] = useState("");

  async function handleChangePwd(e) {
    e.preventDefault();
    if (newPwd.length < 12) { setPwdErr("New password must be at least 12 characters."); return; }
    if (newPwd !== confPwd) { setPwdErr("New passwords do not match."); return; }
    const { error } = await supabase.auth.updateUser({ password: newPwd, current_password: curPwd });
    if (error) { setPwdErr(error.message); return; }
    setCurPwd(""); setNewPwd(""); setConfPwd(""); setPwdErr("");
    showToast("Password updated!");
  }

  function runAudit() {
    setAuditing(true);
    setTimeout(() => {
      const results = [];

      // Check 1 — Cash balance integrity
      const computed = kas.reduce((s, k) => s + (k.type === "in" ? k.amount : -k.amount), 0);
      const diff = Math.abs(computed - kasBalance);
      results.push({ label: "Cash Balance Integrity", status: diff < 1 ? "pass" : "fail", detail: diff < 1 ? `Balance matches: ${fmt(kasBalance)}` : `Expected ${fmt(computed)}, stored ${fmt(kasBalance)} — diff ${fmt(diff)}` });

      // Check 2 — Duplicate kas entries
      const dupPairs = [];
      for (let i = 0; i < kas.length; i++) {
        for (let j = i + 1; j < kas.length; j++) {
          if (kas[i].date === kas[j].date && kas[i].amount === kas[j].amount && kas[i].type === kas[j].type) {
            dupPairs.push(`${kas[i].date} · ${fmt(kas[i].amount)} (${kas[i].type}) — "${kas[i].description}" & "${kas[j].description}"`);
          }
        }
      }
      results.push({ label: "Duplicate Cash Entries", status: dupPairs.length === 0 ? "pass" : "warn", detail: dupPairs.length === 0 ? "No duplicates found." : dupPairs });

      // Check 3 — Stale driver-cost entries
      const staleDC = kas.filter((k) => k.description && k.description.startsWith("Driver costs —"));
      results.push({ label: "Stale Driver-Cost Cash Entries", status: staleDC.length === 0 ? "pass" : "warn", detail: staleDC.length === 0 ? "None found." : staleDC.map((k) => `${k.date} · ${fmt(k.amount)} — "${k.description}"`) });

      // Check 4 — Manual expenses without kas entry
      const manualExp = expenses.filter((e) => e.source !== "import" && (e.expenseType === "truck" || e.expenseType === "overhead"));
      const missingKas = manualExp.filter((e) => !kas.some((k) => k.type === "out" && k.amount === e.amount && k.date === e.date));
      results.push({ label: "Manual Expenses Missing Cash Entry", status: missingKas.length === 0 ? "pass" : "warn", detail: missingKas.length === 0 ? "All manual expenses have matching cash entries." : missingKas.map((e) => `${e.date} · ${fmt(e.amount)} — ${e.description}`) });

      // Check 5 — Petty cash reconciliation
      const activeHolders = pettyHolders.filter((h) => h.active);
      const pettyIssues = [];
      for (const h of activeHolders) {
        const topups = pettyTopups.filter((t) => t.holderId === h.id).reduce((s, t) => s + (Number(t.amount) || 0), 0);
        const spending = expenses.filter((e) => e.holderId === h.id).reduce((s, e) => s + (Number(e.amount) || 0), 0);
        if (topups - spending < 0) pettyIssues.push(`${h.name}: topups ${fmt(topups)}, spending ${fmt(spending)}, balance ${fmt(topups - spending)}`);
      }
      results.push({ label: "Petty Cash Reconciliation", status: pettyIssues.length === 0 ? "pass" : "warn", detail: pettyIssues.length === 0 ? "All active holders have non-negative balances." : pettyIssues });

      // Check 6 — Unassigned imported expenses
      const unassigned = expenses.filter((e) => e.holderId === "unassigned").length;
      results.push({ label: "Unassigned Imported Expenses", status: unassigned === 0 ? "pass" : "warn", detail: unassigned === 0 ? "No unassigned expenses." : `${unassigned} expense(s) need holder assignment in Petty Cash tab.` });

      // Check 7 — Loan overpayment
      const loanIssues = [];
      for (const loan of loans) {
        const paid = loanPayments.filter((p) => p.loanId === loan.id).reduce((s, p) => s + (Number(p.amount) || 0), 0);
        if (paid > loan.principal) loanIssues.push(`${loan.lender}: principal ${fmt(loan.principal)}, paid ${fmt(paid)}`);
      }
      results.push({ label: "Loan Overpayment", status: loanIssues.length === 0 ? "pass" : "fail", detail: loanIssues.length === 0 ? "No loans overpaid." : loanIssues });

      setAuditResults(results);
      setAuditing(false);
    }, 0);
  }

  const passed = auditResults ? auditResults.filter((r) => r.status === "pass").length : 0;
  const warned = auditResults ? auditResults.filter((r) => r.status === "warn").length : 0;
  const failed = auditResults ? auditResults.filter((r) => r.status === "fail").length : 0;

  const card = { background: "var(--panel)", border: "1px solid rgba(var(--ink-rgb),0.08)", borderRadius: 8, padding: 20, marginBottom: 16 };
  const sectionTitle = { fontSize: 13, color: "var(--gold)", letterSpacing: 1, textTransform: "none", fontWeight: 700, margin: "0 0 16px 0" };
  const inputStyle = { width: "100%", padding: "8px 10px", border: "1px solid rgba(var(--ink-rgb),0.12)", borderRadius: 5, fontSize: 13, outline: "none", boxSizing: "border-box", marginBottom: 10 };

  return (
    <div style={{ maxWidth: 640, margin: "0 auto" }}>
      {isOwner && <DashboardAccess />}
      {/* Section A — Change Password */}
      <div style={card}>
        <h3 style={sectionTitle}>Change Password</h3>
        <form onSubmit={handleChangePwd}>
          <label style={{ fontSize: 12, color: "var(--muted)", display: "block", marginBottom: 3 }}>Current Password</label>
          <input type="password" value={curPwd} onChange={(e) => { setCurPwd(e.target.value); setPwdErr(""); }} style={inputStyle} autoComplete="current-password" />
          <label style={{ fontSize: 12, color: "var(--muted)", display: "block", marginBottom: 3 }}>New Password</label>
          <input type="password" value={newPwd} onChange={(e) => { setNewPwd(e.target.value); setPwdErr(""); }} style={inputStyle} autoComplete="new-password" />
          <label style={{ fontSize: 12, color: "var(--muted)", display: "block", marginBottom: 3 }}>Confirm New Password</label>
          <input type="password" value={confPwd} onChange={(e) => { setConfPwd(e.target.value); setPwdErr(""); }} style={{ ...inputStyle, marginBottom: 4 }} autoComplete="new-password" />
          {pwdErr && <div style={{ fontSize: 12, color: "var(--negative)", marginBottom: 10 }}>{pwdErr}</div>}
          <button type="submit" style={{ background: "var(--gold)", color: "var(--on-accent)", border: "none", padding: "9px 20px", borderRadius: 5, fontSize: 13, fontWeight: 700, cursor: "pointer" }}>Update Password</button>
        </form>
      </div>

      {/* Section B — Activity Log */}
      <div style={card}>
        <h3 style={sectionTitle}>Activity Log <span style={{ fontWeight: 400, fontSize: 11, color: "var(--faint)" }}>({activityLog ? activityLog.length : 0} entries)</span></h3>
        {(!activityLog || activityLog.length === 0) ? (
          <div style={{ fontSize: 12, color: "var(--muted)" }}>No activity recorded yet.</div>
        ) : (
          <>
            <div style={{ overflowX: "auto" }}>
              <table style={{ width: "100%", fontSize: 12, borderCollapse: "collapse" }}>
                <thead>
                  <tr style={{ color: "var(--muted)", borderBottom: "1px solid rgba(var(--ink-rgb),0.08)" }}>
                    <th style={{ textAlign: "left", padding: "5px 8px", whiteSpace: "nowrap" }}>Time</th>
                    <th style={{ textAlign: "left", padding: "5px 8px", whiteSpace: "nowrap" }}>Action</th>
                    <th style={{ textAlign: "left", padding: "5px 8px", whiteSpace: "nowrap" }}>Type</th>
                    <th style={{ textAlign: "left", padding: "5px 8px" }}>Description</th>
                  </tr>
                </thead>
                <tbody>
                  {[...activityLog].slice(0, actPage).map((entry) => {
                    const bc = entry.action === "add" ? "var(--positive)" : entry.action === "delete" ? "var(--negative)" : entry.action === "import" ? "var(--nav)" : entry.action === "undo" ? "var(--orange)" : entry.action === "migration" ? "var(--muted)" : "var(--orange)";
                    return (
                      <tr key={entry.id} style={{ borderBottom: "1px solid rgba(var(--ink-rgb),0.05)" }}>
                        <td style={{ padding: "6px 8px", color: "var(--muted)", fontSize: 11, whiteSpace: "nowrap" }}>{new Date(entry.at).toLocaleString("en-US", { dateStyle: "short", timeStyle: "short" })}</td>
                        <td style={{ padding: "6px 8px" }}>
                          <span style={{ background: "color-mix(in srgb, " + bc + " 13%, transparent)", color: bc, border: `1px solid color-mix(in srgb, ${bc} 27%, transparent)`, padding: "2px 7px", borderRadius: 3, fontSize: 11, fontWeight: 700, textTransform: "none" }}>{entry.action}</span>
                        </td>
                        <td style={{ padding: "6px 8px", color: "var(--muted)", fontSize: 11 }}>{entry.type}</td>
                        <td style={{ padding: "6px 8px", color: "var(--ink)", fontSize: 12 }}>{entry.description}</td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
            {activityLog.length > actPage && (
              <button onClick={() => setActPage((p) => p + 25)} style={{ marginTop: 12, background: "transparent", border: "1px solid rgba(200,168,107,0.3)", color: "var(--gold)", padding: "6px 16px", borderRadius: 4, fontSize: 12, cursor: "pointer" }}>
                Load more ({activityLog.length - actPage} remaining)
              </button>
            )}
          </>
        )}
      </div>

      {/* Section C — Financial Audit */}
      <div style={card}>
        <h3 style={sectionTitle}>Financial Audit</h3>
        <button onClick={runAudit} disabled={auditing} style={{ background: "var(--nav)", color: "var(--ink)", border: "none", padding: "9px 20px", borderRadius: 5, fontSize: 13, fontWeight: 700, cursor: auditing ? "not-allowed" : "pointer", opacity: auditing ? 0.7 : 1, marginBottom: auditResults ? 16 : 0 }}>
          {auditing ? "Running..." : "Run Audit"}
        </button>
        {auditResults && (
          <>
            <div style={{ marginBottom: 12, fontSize: 13 }}>
              <span style={{ color: "var(--positive)", fontWeight: 700 }}>{passed} passed</span>
              {warned > 0 && <span style={{ color: "var(--orange)", fontWeight: 700 }}> · {warned} warning{warned !== 1 ? "s" : ""}</span>}
              {failed > 0 && <span style={{ color: "var(--negative)", fontWeight: 700 }}> · {failed} issue{failed !== 1 ? "s" : ""}</span>}
            </div>
            <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
              {auditResults.map((r, i) => {
                const statusColor = r.status === "pass" ? "var(--positive)" : r.status === "warn" ? "var(--orange)" : "var(--negative)";
                const statusLabel = r.status === "pass" ? "PASS" : r.status === "warn" ? "WARN" : "FAIL";
                const detailArr = Array.isArray(r.detail) ? r.detail : null;
                return (
                  <div key={i} style={{ border: `1px solid color-mix(in srgb, ${statusColor} 27%, transparent)`, borderRadius: 6, padding: "12px 16px", background: "color-mix(in srgb, " + statusColor + " 3%, transparent)" }}>
                    <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: detailArr ? 8 : 2 }}>
                      <span style={{ background: statusColor, color: "var(--on-solid)", fontSize: 10, fontWeight: 800, letterSpacing: 1, padding: "2px 8px", borderRadius: 3, minWidth: 36, textAlign: "center" }}>{statusLabel}</span>
                      <span style={{ fontSize: 13, color: "var(--ink)", fontWeight: 600 }}>{r.label}</span>
                    </div>
                    {detailArr ? (
                      <ul style={{ margin: "4px 0 0 46px", padding: 0, fontSize: 12, color: "var(--muted)", lineHeight: 1.6 }}>
                        {detailArr.map((d, j) => <li key={j}>{d}</li>)}
                      </ul>
                    ) : (
                      <div style={{ fontSize: 12, color: "var(--muted)", marginLeft: 46 }}>{r.detail}</div>
                    )}
                  </div>
                );
              })}
            </div>
          </>
        )}
      </div>

      {/* Section D — Import History */}
      <div style={{ background:"var(--panel)", border:"1px solid rgba(var(--ink-rgb),0.08)", borderRadius:8, overflow:"hidden", marginBottom:16 }}>
        <div onClick={() => setImportHistoryOpen(o => !o)} style={{ display:"flex", justifyContent:"space-between", alignItems:"center", padding:"14px 20px", cursor:"pointer" }}>
          <h3 style={{ fontSize:13, color:"var(--gold)", letterSpacing:1, textTransform:"none", fontWeight:700, margin:0 }}>Import History</h3>
          <div style={{ display:"flex", alignItems:"center", gap:10 }}>
            <span style={{ fontSize:11, background:"rgba(200,168,107,0.13)", color:"var(--gold)", border:"1px solid rgba(200,168,107,0.3)", padding:"2px 8px", borderRadius:3 }}>
              {importLogs ? importLogs.length : 0} import{(!importLogs || importLogs.length !== 1) ? "s" : ""}
            </span>
            <span style={{ fontSize:13, color:"var(--gold)" }}>{importHistoryOpen ? "▼" : "▶"}</span>
          </div>
        </div>
        {importHistoryOpen && importLogs && importLogs.length > 0 && (
          <div style={{ padding:"0 20px 20px", borderTop:"1px solid rgba(var(--ink-rgb),0.08)" }}>
            <div style={{ overflowX:"auto", marginTop:14 }}>
              <table style={{ width:"100%", fontSize:12, borderCollapse:"collapse", minWidth:540 }}>
                <thead>
                  <tr style={{ color:"var(--muted)", borderBottom:"1px solid rgba(var(--ink-rgb),0.08)" }}>
                    <th style={{ textAlign:"left", padding:"6px 8px", whiteSpace:"nowrap" }}>Imported At</th>
                    <th style={{ textAlign:"left", padding:"6px 8px" }}>Period</th>
                    <th style={{ textAlign:"left", padding:"6px 8px" }}>File</th>
                    <th style={{ textAlign:"right", padding:"6px 8px" }}>Trips</th>
                    <th style={{ textAlign:"right", padding:"6px 8px" }}>Expenses</th>
                    <th style={{ textAlign:"center", padding:"6px 8px" }}>Action</th>
                  </tr>
                </thead>
                <tbody>
                  {importLogs.map(log => (
                    <tr key={log.id} style={{ borderBottom:"1px solid rgba(var(--ink-rgb),0.05)" }}>
                      <td style={{ padding:"8px", color:"var(--muted)", fontSize:11, whiteSpace:"nowrap" }}>
                        {new Date(log.importedAt).toLocaleString("en-US", { dateStyle:"short", timeStyle:"short" })}
                      </td>
                      <td style={{ padding:"8px", color:"var(--gold)", fontWeight:600 }}>{log.monthYear}</td>
                      <td style={{ padding:"8px", color:"var(--muted)", fontSize:11 }} title={log.fileName}>
                        {log.fileName.length > 28 ? log.fileName.slice(0,25)+"..." : log.fileName}
                      </td>
                      <td style={{ padding:"8px", textAlign:"right", color:"var(--positive)" }}>{log.summary.tripCount}</td>
                      <td style={{ padding:"8px", textAlign:"right", color:"var(--orange)" }}>{log.summary.expenseCount}</td>
                      <td style={{ padding:"8px", textAlign:"center" }}>
                        <button
                          onClick={() => setUndoTarget(log.id)}
                          style={{ background:"transparent", border:"1px solid rgba(248,113,113,0.4)", color:"var(--negative)", padding:"4px 10px", borderRadius:3, fontSize:11, cursor:"pointer" }}
                        >Undo</button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}
        {importHistoryOpen && (!importLogs || importLogs.length === 0) && (
          <div style={{ padding:"14px 20px", borderTop:"1px solid rgba(var(--ink-rgb),0.08)", fontSize:12, color:"var(--muted)" }}>No imports yet.</div>
        )}
      </div>

      {/* Undo confirmation inline */}
      {undoTarget && (
        <div style={{ background:"rgba(248,113,113,0.08)", border:"1px solid rgba(248,113,113,0.3)", borderRadius:8, padding:16, marginBottom:16 }}>
          <div style={{ fontSize:13, color:"var(--negative)", fontWeight:700, marginBottom:10 }}>Confirm undo import</div>
          <input type="text" placeholder="Type UNDO" value={undoPwd} onChange={e => setUndoPwd(e.target.value)}
            style={{ width:"100%", padding:"8px 10px", background:"var(--input)", border:`1px solid ${undoErr?"var(--negative)":"rgba(var(--ink-rgb),0.12)"}`, borderRadius:4, color:"var(--ink)", fontSize:12, boxSizing:"border-box", marginBottom:8, fontFamily:"inherit" }} />
          {undoErr && <div style={{ fontSize:11, color:"var(--negative)", marginBottom:8 }}>{undoErr}</div>}
          <div style={{ display:"flex", gap:8 }}>
            <button onClick={() => { setUndoTarget(null); setUndoPwd(""); setUndoErr(""); }} style={{ background:"transparent", border:"1px solid rgba(var(--ink-rgb),0.12)", color:"var(--muted)", padding:"7px 16px", borderRadius:4, fontSize:12, cursor:"pointer" }}>Cancel</button>
            <button onClick={() => {
              if (undoPwd === "UNDO") { undoImport(undoTarget); setUndoTarget(null); setUndoPwd(""); setUndoErr(""); showToast("Import undone!"); }
              else setUndoErr("Type UNDO exactly");
            }} style={{ background:"var(--negative)", border:"none", color:"#fff", padding:"7px 16px", borderRadius:4, fontSize:12, fontWeight:700, cursor:"pointer" }}>Confirm Undo</button>
          </div>
        </div>
      )}

      {/* Section E — Danger Zone */}
      <div style={{ borderTop:"2px solid rgba(248,113,113,0.2)", paddingTop:20 }}>
        <div style={{ fontSize:11, color:"var(--negative)", fontWeight:700, textTransform:"none", letterSpacing:1, marginBottom:12 }}>Danger Zone</div>
        <div style={{ background:"rgba(248,113,113,0.05)", border:"1px solid rgba(248,113,113,0.2)", borderRadius:8, padding:16, display:"flex", justifyContent:"space-between", alignItems:"center", flexWrap:"wrap", gap:12 }}>
          <div>
            <div style={{ fontSize:13, color:"var(--ink)", fontWeight:600 }}>Reset All Data</div>
            <div style={{ fontSize:12, color:"var(--muted)", marginTop:4 }}>Permanently delete all trips, expenses, cash entries, loans, assets, capital, and import history.</div>
          </div>
          <button onClick={() => setShowReset(true)} style={{ background:"rgba(248,113,113,0.1)", border:"1px solid rgba(248,113,113,0.4)", color:"var(--negative)", padding:"10px 20px", borderRadius:6, fontSize:13, fontWeight:700, cursor:"pointer", flexShrink:0 }}>
            Reset All Data
          </button>
        </div>
        {showReset && (
          <div style={{ background:"rgba(248,113,113,0.08)", border:"1px solid rgba(248,113,113,0.3)", borderRadius:8, padding:16, marginTop:12 }}>
            <div style={{ fontSize:13, color:"var(--negative)", fontWeight:700, marginBottom:10 }}>Type RESET to confirm full reset</div>
            <input type="text" placeholder="Type RESET" value={resetPwd} onChange={e => setResetPwd(e.target.value)}
              style={{ width:"100%", padding:"8px 10px", background:"var(--input)", border:`1px solid ${resetErr?"var(--negative)":"rgba(var(--ink-rgb),0.12)"}`, borderRadius:4, color:"var(--ink)", fontSize:12, boxSizing:"border-box", marginBottom:8, fontFamily:"inherit" }} />
            {resetErr && <div style={{ fontSize:11, color:"var(--negative)", marginBottom:8 }}>{resetErr}</div>}
            <div style={{ display:"flex", gap:8 }}>
              <button onClick={() => { setShowReset(false); setResetPwd(""); setResetErr(""); }} style={{ background:"transparent", border:"1px solid rgba(var(--ink-rgb),0.12)", color:"var(--muted)", padding:"7px 16px", borderRadius:4, fontSize:12, cursor:"pointer" }}>Cancel</button>
              <button onClick={() => {
                if (resetPwd !== "RESET") { setResetErr("Type RESET exactly"); return; }
                resetAll();
                showToast("All data has been reset.", "error");
                setShowReset(false); setResetPwd(""); setResetErr("");
              }} style={{ background:"var(--negative)", border:"none", color:"#fff", padding:"7px 16px", borderRadius:4, fontSize:12, fontWeight:700, cursor:"pointer" }}>Yes, Reset Everything</button>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

// Authentication grants access only after the database verifies owner membership.
function AuthPanel({ children }) {
  return <main className="kinkin-auth" style={{ minHeight: "100svh", boxSizing: "border-box", display: "grid", placeItems: "center", background: "var(--page)", color: "var(--ink)", colorScheme: "inherit", fontFamily: "Source Sans 3, sans-serif", padding: "24px 16px", textAlign: "left" }}>
    <style>{`
      .kinkin-auth h2 { color: var(--ink); font-family: Newsreader, Georgia, serif; font-size: 20px; font-weight: 700; line-height: 1.3; margin: 0 0 20px; text-align: center; }
      .kinkin-auth form { display: grid; gap: 16px; }
      .kinkin-auth form label { display: block; font-size: 13px; font-weight: 600; line-height: 1.5; }
      .kinkin-auth form input { margin: 7px 0 0 !important; min-height: 46px; }
      .kinkin-auth button { font-family: inherit; font-size: 14px; line-height: 1.4; min-height: 44px; box-sizing: border-box; }
      .kinkin-auth form button { width: 100%; }
      .kinkin-auth button:disabled { opacity: .6; cursor: not-allowed !important; }
      .kinkin-auth :is(button, input, a):focus-visible { outline: 2px solid var(--gold-text); outline-offset: 3px; }
      .kinkin-auth [role="status"], .kinkin-auth [role="alert"] { font-size: 13px; line-height: 1.5; overflow-wrap: anywhere; }
    `}</style>
    <section style={{ width: "100%", maxWidth: 420, boxSizing: "border-box", background: "var(--panel)", border: "1px solid color-mix(in srgb, var(--gold) 27%, transparent)", borderRadius: 16, padding: "clamp(20px, 5vw, 32px)", boxShadow: "0 16px 48px #0003" }}>
      <div style={{display:"flex",justifyContent:"flex-end",marginBottom:12}}><AppearanceControl /></div><header style={{ textAlign: "center", marginBottom: 26 }}>
        <img src="/logo-light.png" alt="Kin Kin Trukindo logo" style={{ display: "block", margin: "0 auto", width: 96, maxWidth: "100%", background: "white", padding: 8, borderRadius: 10, boxSizing: "border-box" }} />
        <h1 style={{ fontFamily: "'Newsreader', Georgia, serif", fontSize: "clamp(17px, 4.5vw, 23px)", fontWeight: 800, letterSpacing: 1, lineHeight: 1.3, margin: "16px 0 6px", color: "var(--gold)" }}>KIN KIN TRUKINDO</h1>
        <p style={{ fontFamily: "'Newsreader', Georgia, serif", fontSize: 13, fontWeight: 500, margin: 0, color: "var(--muted)" }}>Admin Dashboard</p>
      </header>{children}
      <div style={{ marginTop: 22, paddingTop: 18, borderTop: "1px solid var(--rule)", textAlign: "center" }}><CustomerWebsiteLink /></div>
    </section>
  </main>;
}
const authInput = { display: "block", width: "100%", boxSizing: "border-box", margin: "8px 0 18px", padding: 12, borderRadius: 6, border: "1px solid #536176", background: "var(--page)", color: "white", fontSize: 16 };
const authButton = { padding: "12px 18px", background: "var(--gold)", color: "var(--on-accent)", border: 0, borderRadius: 6, cursor: "pointer", fontWeight: 700 };
function LoginGate() {
  const [email, setEmail] = useState("");
  const [password, setPassword] = useState("");
  const [message, setMessage] = useState(invalidAuthLink ? "This sign-in link is invalid or expired. Request a new password reset link." : "");
  const [busy, setBusy] = useState(false);
  const [reset, setReset] = useState(false);
  async function emailLink() {
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email.trim())) { setMessage("Enter your email address first."); return; }
    setBusy(true); setMessage("");
    try {
      const { error } = await supabase.auth.signInWithOtp({ email: email.trim().toLowerCase(), options: { emailRedirectTo: `${window.location.origin}/admin.html`, shouldCreateUser: true } });
      if (error) throw error;
      setMessage("Check your inbox for a sign-in link. Dashboard access requires owner approval.");
    } catch { setMessage("Could not send a sign-in link. Please try again later or contact the owner."); }
    finally { setBusy(false); }
  }
  async function submit(event) {
    event.preventDefault(); setBusy(true); setMessage("");
    try {
      if (reset) {
        const { error } = await supabase.auth.resetPasswordForEmail(email.trim(), { redirectTo: `${window.location.origin}/admin.html` });
        if (error) throw error;
        setMessage("If this address has an account, a password reset link will arrive by email.");
      } else {
        const { error } = await supabase.auth.signInWithPassword({ email: email.trim(), password });
        if (error) throw new Error("Unable to sign in. Check your email and password, or reset your password.");
      }
    } catch (error) { setMessage(error.message); }
    finally { setBusy(false); setPassword(""); }
  }
  return <AuthPanel><h2>{reset ? "Reset Password" : "Log In"}</h2><form onSubmit={submit}>
    <label>Email<input style={authInput} type="email" autoComplete="username" required value={email} onChange={e => setEmail(e.target.value)} /></label>
    {!reset && <label>Password<input style={authInput} type="password" autoComplete="current-password" required value={password} onChange={e => setPassword(e.target.value)} /></label>}
    <button style={authButton} disabled={busy}>{busy ? "Please wait…" : reset ? "Send reset link" : "Sign in"}</button>
    {message && <p role="status">{message}</p>}
  </form>
    <div style={{ display: "grid", gap: 8, marginTop: 12 }}>
      {!reset && <button type="button" disabled={busy} style={{ ...authButton, width: "100%", background: "transparent", border: "1px solid color-mix(in srgb, var(--gold) 53%, transparent)", color: "var(--gold-text)" }} onClick={emailLink}>Email me a sign-in link</button>}
      <button type="button" disabled={busy} onClick={() => { setReset(!reset); setMessage(""); }} style={{ ...authButton, width: "100%", background: "transparent", color: "var(--gold-text)", padding: "8px 12px" }}>{reset ? "Back to sign in" : "Forgot password?"}</button>
    </div></AuthPanel>;
}
function SetAccountPassword({ onComplete, onSignOut }) {
  const [password, setPassword] = useState("");
  const [confirm, setConfirm] = useState("");
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  return <AuthPanel><h2>Set your password</h2><form onSubmit={async e => {
    e.preventDefault();
    if (password !== confirm) { setError("Passwords do not match."); return; }
    setBusy(true); setError("");
    try {
      const { error: failure } = await supabase.auth.updateUser({ password });
      if (failure) throw failure;
      setPassword(""); setConfirm(""); onComplete();
    } catch (failure) { setError(failure.message); }
    finally { setBusy(false); }
  }}>
    <label>New password<input style={authInput} required minLength={12} type="password" autoComplete="new-password" value={password} onChange={e => setPassword(e.target.value)} /></label>
    <label>Confirm password<input style={authInput} required minLength={12} type="password" autoComplete="new-password" value={confirm} onChange={e => setConfirm(e.target.value)} /></label>
    <p>Use at least 12 characters. A password manager can generate and save it.</p>
    {error && <p role="alert">{error}</p>}<button style={authButton} disabled={busy}>{busy ? "Saving…" : "Save password"}</button>
  </form><button style={{ ...authButton, marginTop: 16 }} onClick={onSignOut}>Cancel and sign out</button></AuthPanel>;
}
function resolveAppearance(mode,hour){return mode==="dark"||(mode==="auto"&&(hour<6||hour>=18))?"dark":"light";}
const AppearanceContext=createContext({mode:"auto",setMode:()=>{}});
function AppearanceControl(){const {mode,setMode}=useContext(AppearanceContext);return <label style={{display:"inline-flex",alignItems:"center",gap:8,fontSize:13}}>Appearance <select aria-label="Appearance" style={{width:"auto"}} value={mode} onChange={e=>setMode(e.target.value)}><option value="auto">Auto</option><option value="light">Light</option><option value="dark">Dark</option></select></label>;}
function mobileViewportMetrics(layoutHeight, visibleHeight, offsetTop, focused) {
  const height=Math.max(0,Math.min(layoutHeight,visibleHeight||layoutHeight));
  const top=Math.max(0,offsetTop||0);
  const keyboard=!!focused && layoutHeight-height>120;
  return {height,top,bottom:Math.max(0,layoutHeight-height-top),keyboard};
}
function useMobileViewport(){
  useEffect(()=>{
    const root=document.documentElement;
    const viewport=window.visualViewport;
    const update=()=>{
      const focused=document.activeElement?.matches("input:not([type=checkbox]):not([type=radio]):not([type=file]),textarea,[contenteditable=true]");
      const metrics=mobileViewportMetrics(window.innerHeight,viewport?.height||window.innerHeight,viewport?.offsetTop||0,focused);
      root.style.setProperty("--kk-visible-height",metrics.height+"px");
      root.style.setProperty("--kk-visible-top",metrics.top+"px");
      root.style.setProperty("--kk-keyboard-bottom",metrics.bottom+"px");
      root.dataset.kkKeyboard=metrics.keyboard?"open":"closed";
    };
    update();
    viewport?.addEventListener("resize",update);viewport?.addEventListener("scroll",update);
    window.addEventListener("resize",update);document.addEventListener("focusin",update);document.addEventListener("focusout",update);
    return()=>{viewport?.removeEventListener("resize",update);viewport?.removeEventListener("scroll",update);window.removeEventListener("resize",update);document.removeEventListener("focusin",update);document.removeEventListener("focusout",update);delete root.dataset.kkKeyboard;["--kk-visible-height","--kk-visible-top","--kk-keyboard-bottom"].forEach(k=>root.style.removeProperty(k));};
  },[]);
}
function EditorialAppearance({children}){
 useMobileViewport();
 const [mode,setMode]=useState(()=>{try{const m=localStorage.getItem("kkAppearance");return ["auto","light","dark"].includes(m)?m:"auto";}catch{return "auto";}});
 const [hour,setHour]=useState(()=>new Date().getHours());
 useEffect(()=>{const update=()=>setHour(new Date().getHours());const timer=setInterval(update,15000);window.addEventListener("focus",update);document.addEventListener("visibilitychange",update);return()=>{clearInterval(timer);window.removeEventListener("focus",update);document.removeEventListener("visibilitychange",update);};},[]);
 useEffect(()=>{try{localStorage.setItem("kkAppearance",mode);}catch{}},[mode]);
 const theme=resolveAppearance(mode,hour);
 useEffect(()=>{document.documentElement.dataset.kkTheme=theme;return()=>delete document.documentElement.dataset.kkTheme;},[theme]);
 return <AppearanceContext.Provider value={{mode,setMode}}><div className="kk-editorial" data-theme={theme}><style>{`
 @import url('https://fonts.googleapis.com/css2?family=Montserrat:wght@700;800&family=Newsreader:wght@400;500;600;700&family=Source+Sans+3:wght@400;500;600;700&display=swap');
 html[data-kk-theme],.kk-editorial{--page:#0c1420;--panel:#162030;--raised:#1e2d3e;--nav:#0d1e30;--input:#0f1c2a;--ink:#e2e8f0;--muted:#a6b4c6;--faint:#8998aa;--gold:#c8a86b;--gold-text:#e4c58a;--positive:#34d399;--negative:#f87171;--blue:#60a5fa;--purple:#a78bfa;--orange:#f59e0b;--pink:#ec4899;--on-accent:#0c1420;--on-solid:#0c1420;--rule:#ffffff20;--track:#ffffff12;--ink-rgb:255,255,255;--green-panel:#102a29;color-scheme:dark}
 html[data-kk-theme="light"],.kk-editorial[data-theme="light"]{--page:#f7f4ee;--panel:#fffdfa;--raised:#ede9df;--nav:#e9e5da;--input:#fffdfa;--ink:#1b3f60;--muted:#526575;--faint:#647481;--gold:#a39159;--gold-text:#756331;--positive:#4a643c;--negative:#a04b40;--blue:#1b3f60;--purple:#725b91;--orange:#94600e;--pink:#9e526b;--on-accent:#172d3c;--on-solid:#fffdfa;--rule:#1b3f6028;--track:#1b3f6010;--ink-rgb:27,63,96;--green-panel:#edf1e8;color-scheme:light}
 html[data-kk-theme],html[data-kk-theme] body{background:var(--page)!important;color:var(--ink)!important;margin:0}
 .kk-editorial{min-height:100vh;background:var(--page);color:var(--ink);font:15px/1.45 "Source Sans 3",Arial,sans-serif;text-align:left;font-variant-numeric:tabular-nums}
 .kk-editorial *{box-sizing:border-box}
 .kk-editorial h1,.kk-editorial h2,.kk-editorial h3,.kk-editorial h4{font-family:"Newsreader",Georgia,serif!important;text-transform:none!important;letter-spacing:0!important;text-align:left;line-height:1.2;color:var(--ink)!important}
 .kk-editorial h2{font-size:clamp(25px,3vw,36px)!important;font-weight:600!important}
 .kk-editorial h3{font-size:21px!important;font-weight:600!important}
 .kk-editorial :is(button,input,select,textarea,table){font-family:"Source Sans 3",Arial,sans-serif!important;font-variant-numeric:tabular-nums}
 .kk-editorial :is(input,select,textarea){color:var(--ink)!important;background:var(--input)!important;border-color:var(--rule)!important}
 .kk-editorial input::placeholder{color:var(--faint)!important}
 .kk-editorial :is(input[type=checkbox],input[type=radio]){width:auto!important;accent-color:var(--gold-text)}
 .kk-editorial :is(button,input,select,textarea,a,summary):focus-visible{outline:2px solid var(--gold-text);outline-offset:3px}
 .kk-editorial button:disabled{opacity:.5;cursor:not-allowed}
 .kk-editorial table{font-size:13px!important}.kk-editorial th{font-size:12px!important}
 .kk-editorial .workspace{max-width:1600px;margin:auto}
 .kk-editorial .kinkin-auth h1{font-family:Montserrat,Arial,sans-serif!important;text-align:center}
 .kk-editorial .kinkin-auth h2{text-align:center}
 .kk-editorial .share-overview svg{width:min(100%,340px);height:auto}
 .kk-editorial .editorial-kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,215px),1fr));gap:14px;margin:18px 0 24px}
 .kk-editorial .editorial-kpi{padding:16px;background:var(--panel);border-top:2px solid var(--gold);border-bottom:1px solid var(--rule);min-width:0}
 .kk-editorial .editorial-number{font:600 clamp(22px,2vw,30px)/1.2 Newsreader,Georgia,serif;overflow-wrap:anywhere}
 .kk-editorial .editorial-toolbar{display:flex;align-items:center;gap:10px;flex-wrap:wrap;margin:12px 0}
 .kk-editorial .editorial-toolbar input,.kk-editorial .editorial-toolbar select{width:auto;max-width:100%}
 .kk-editorial .editorial-button{padding:8px 14px;border:1px solid var(--rule);background:var(--raised);color:var(--ink);border-radius:5px}
 .kk-editorial .trip-mobile{display:none}
 .kk-editorial{letter-spacing:0}
 html[data-kk-theme] #root{background:var(--page);width:100%;max-width:none;border:0;text-align:left}
 .kk-editorial .editorial-caption{font-size:13px;color:var(--muted);line-height:1.45}
 .kk-editorial .editorial-section{padding:20px;background:var(--panel);border-top:1px solid var(--gold);margin:18px 0 24px;min-width:0}
 .kk-editorial .editorial-section h3,.kk-editorial .financial-health h3{margin:0 0 6px}
 .kk-editorial .editorial-kpi{border-radius:3px;min-width:0}
 .kk-editorial .dashboard-kpis{grid-template-columns:repeat(3,minmax(0,1fr))}
 .kk-editorial .dashboard-kpi{border-radius:3px!important}
 .kk-editorial .dashboard-kpi:nth-child(-n+2) .editorial-number{font-size:clamp(23px,2.6vw,34px)}
 .kk-editorial .operational-summary{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:16px;padding:14px 0;border-bottom:1px solid var(--rule)}
 .kk-editorial .editorial-tooltip{padding:10px 14px;background:var(--panel);color:var(--ink);border:1px solid var(--rule);border-radius:4px}
 .kk-editorial .trip-table-wrap{overflow-x:auto}
 .kk-editorial .trip-card-fields{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:8px;margin:10px 0}
 .kk-editorial .trip-misc{font-size:11px;color:var(--muted);max-width:160px;white-space:normal;margin-left:auto}
 .kk-editorial .ratio-grid{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px;margin:12px 0 24px}
 .kk-editorial .metric-definition{font-size:12px;color:var(--muted);margin-top:10px}
 .kk-editorial summary{cursor:pointer}
 .kk-editorial .financial-health{border-top:1px solid var(--gold);padding:16px 0;margin:16px 0}
 .kk-editorial .editorial-line{display:grid;grid-template-columns:minmax(0,1.3fr) minmax(0,1fr) auto;gap:10px;align-items:center;padding:10px 0;border-bottom:1px solid var(--rule);font-size:13px}
 .kk-editorial .editorial-line strong{text-align:right;overflow-wrap:anywhere}
 .kk-editorial .editorial-line i{display:inline-block;width:9px;height:9px;border-radius:2px;margin-right:8px}
 .kk-editorial .revenue-composition{height:26px;display:flex;overflow:hidden;border-radius:3px;margin:16px 0}
 .kk-editorial .expense-chart-panel{container-type:inline-size}
 .kk-editorial .expense-share-chart .share-overview svg{width:min(100%,340px);height:auto;aspect-ratio:1}
 @container (min-width:740px){.kk-editorial .expense-share-chart{grid-template-columns:minmax(0,.8fr) minmax(0,1.2fr)!important}}
 .kk-editorial .import-dialog h2{font-size:23px!important}
 .kk-editorial .import-dialog h3{font-size:17px!important}
 .kk-editorial .import-dialog h4{font-size:14px!important}
 .kk-editorial .kinkin-auth h2{font-size:25px!important}
 @media(max-width:767px){.kk-editorial .dashboard-kpis,.kk-editorial .ratio-grid{grid-template-columns:repeat(2,minmax(0,1fr))}.kk-editorial .editorial-kpi{padding:12px}.kk-editorial .editorial-section{padding:14px}.kk-editorial .editorial-line{grid-template-columns:minmax(0,1fr) auto;gap:5px 8px}.kk-editorial .financial-health .editorial-line>span:nth-child(2){grid-row:2;grid-column:1/-1}.kk-editorial .revenue-legend .editorial-line>span:last-child{grid-column:2;text-align:right}.kk-editorial .dashboard-kpi .editorial-number{font-size:22px!important}}

 @media(max-width:767px){.kk-editorial .editorial-kpis{grid-template-columns:repeat(2,minmax(0,1fr));gap:8px}}

 /* Mobile browser layout: iOS Safari, Android Chrome and tablet portrait. */
 .kk-editorial{min-height:100svh;-webkit-text-size-adjust:100%;text-size-adjust:100%}
 .kk-editorial .admin-header{height:auto!important;min-height:56px;padding-top:env(safe-area-inset-top,0px)!important;padding-left:max(12px,env(safe-area-inset-left,0px))!important;padding-right:max(12px,env(safe-area-inset-right,0px))!important}
 .kk-editorial .admin-brand{min-width:0;flex-shrink:0}
 .kk-editorial .admin-brand img{flex-shrink:0}
 .kk-editorial .workspace,.kk-editorial .workspace>div,.kk-editorial .workspace div[style*="display: grid"]>*{min-width:0}
 .kk-editorial .workspace div[style*="overflow-x: auto"],.kk-editorial .trip-table-wrap,.kk-editorial .report-preview-scroll{max-width:100%;-webkit-overflow-scrolling:touch}
 .kk-editorial .kpi-breakdown{overscroll-behavior:contain}
 .kk-editorial .dashboard-kpi:nth-child(3n) .kpi-breakdown{left:auto!important;right:0}
 .kk-editorial .account-email{overflow-wrap:anywhere;min-width:0}
 .kk-editorial .mobile-navigation{display:none}
 .kk-editorial .fab-form{max-width:100%;overflow:auto}
 .kk-editorial .report-preview-scroll{overflow:auto!important}
 .kk-editorial .report-preview-header{flex-wrap:wrap;gap:10px}
 .kk-editorial .report-preview-header>div{min-width:0;flex-wrap:wrap}
 .kk-editorial .mobile-overlay>div,.kk-editorial .mobile-overlay>section{min-width:0;max-width:100%}
 .kk-editorial .mobile-save{background:var(--positive);color:var(--on-solid)}
 .kk-editorial .mobile-edit-fields{display:grid;gap:12px}
 .kk-editorial .mobile-edit-fields label{display:grid;gap:5px;font-size:14px;color:var(--muted)}
 @media(max-width:1023px){
   .kk-editorial .workspace{padding-left:max(12px,env(safe-area-inset-left,0px))!important;padding-right:max(12px,env(safe-area-inset-right,0px))!important;padding-bottom:calc(128px + env(safe-area-inset-bottom,0px))!important}
   .kk-editorial .admin-brand{flex-shrink:1;gap:7px!important}
   .kk-editorial .admin-brand>div{min-width:0;overflow-wrap:anywhere}
   .kk-editorial .admin-brand>div:last-child{flex-shrink:0;margin-left:0!important}
   .kk-editorial .account-toolbar{gap:8px!important;justify-content:space-between!important}
   .kk-editorial .account-email{order:-1;flex:1 1 100%}
   .kk-editorial :is(input:not([type=checkbox]):not([type=radio]):not([type=file]),select,textarea){font-size:16px!important;min-height:44px;min-width:0;max-width:100%;scroll-margin-block:24px}
   .kk-editorial input[type=date],.kk-editorial input[type=month]{-webkit-appearance:none;appearance:none;display:block;min-inline-size:0;text-align:left}
   .kk-editorial input::-webkit-date-and-time-value{text-align:left;min-height:1.2em}
   .kk-editorial button{min-height:44px;min-width:44px;touch-action:manipulation;white-space:normal}
   .kk-editorial .editorial-toolbar{gap:8px}
   .kk-editorial .editorial-toolbar>input{flex-basis:100%!important;width:100%!important}
   .kk-editorial .editorial-toolbar>select{flex:1 1 120px}
   .kk-editorial .mobile-navigation{display:block;position:fixed;bottom:0;left:0;right:0;z-index:500;padding:0 max(6px,env(safe-area-inset-right,0px)) env(safe-area-inset-bottom,0px) max(6px,env(safe-area-inset-left,0px));background:var(--nav);border-top:1px solid var(--gold)}
   .kk-editorial .mobile-nav-items{display:grid;grid-template-columns:repeat(5,minmax(0,1fr));position:relative;z-index:2;background:var(--nav)}
   .kk-editorial .mobile-nav-items button{min-width:0;min-height:56px;border:0;border-top:3px solid transparent;background:transparent;color:var(--muted);font-size:12px;padding:4px 2px;line-height:1.15}
   .kk-editorial .mobile-nav-items button[aria-current=page],.kk-editorial .mobile-nav-items button[data-active=true]{color:var(--ink);border-top-color:var(--gold);font-weight:700}
   .kk-editorial .mobile-nav-backdrop{position:fixed;inset:0;background:#0005;border:0;z-index:0}
   .kk-editorial .mobile-nav-menu{position:absolute;bottom:calc(100% + 8px);right:max(10px,env(safe-area-inset-right,0px));width:min(280px,calc(100% - 20px));background:var(--panel);border:1px solid var(--rule);border-radius:8px;padding:6px;z-index:1;box-shadow:0 8px 24px #0004;max-height:calc(var(--kk-visible-height,100vh) - 90px);overflow:auto}
   .kk-editorial .mobile-nav-menu button{display:block;width:100%;text-align:left;border:0;background:transparent;color:var(--ink);padding:10px 14px;font-size:16px}
   .kk-editorial .mobile-nav-menu button[aria-current=page]{background:var(--raised);font-weight:700}
   .kk-editorial .admin-fab{bottom:calc(70px + env(safe-area-inset-bottom,0px))!important;right:max(12px,env(safe-area-inset-right,0px))!important;max-width:calc(100% - 24px)}
   .kk-editorial .fab-form{width:min(340px,calc(100vw - 24px))!important;max-height:calc(var(--kk-visible-height,100vh) - 155px)}
   html[data-kk-keyboard=open] .mobile-navigation,html[data-kk-keyboard=open] .admin-fab:not(.fab-form-open){visibility:hidden}
   html[data-kk-keyboard=open] .admin-fab.fab-form-open{bottom:calc(var(--kk-keyboard-bottom,0px) + 8px)!important}
   html[data-kk-keyboard=open] .fab-form-open .fab-trigger{display:none!important}
   html[data-kk-keyboard=open] .fab-form{max-height:calc(var(--kk-visible-height,100vh) - 20px)}
   .kk-editorial .admin-toast{top:max(12px,env(safe-area-inset-top,0px))!important;right:12px!important;left:12px;overflow-wrap:anywhere}
   .kk-editorial .mobile-overlay{top:var(--kk-visible-top,0px)!important;bottom:auto!important;height:var(--kk-visible-height,100vh);padding:max(8px,env(safe-area-inset-top,0px)) max(8px,env(safe-area-inset-right,0px)) max(8px,env(safe-area-inset-bottom,0px)) max(8px,env(safe-area-inset-left,0px))!important;overflow:auto}
   .kk-editorial .mobile-overlay>div,.kk-editorial .mobile-overlay>section{max-height:100%!important;overflow:auto;overscroll-behavior:contain}
   .kk-editorial .mobile-overlay .import-dialog,.kk-editorial .mobile-overlay .report-preview{overflow:hidden}
   .kk-editorial .report-preview-header{padding:12px!important}
   .kk-editorial .report-preview-scroll{padding:12px!important}
   .kk-editorial .report-preview-scroll table{min-width:480px}
   .kk-editorial .import-dialog .imp-header,.kk-editorial .import-dialog .imp-footer{flex-shrink:0;padding:10px!important}
   .kk-editorial .import-dialog .imp-body{overscroll-behavior:contain}
   .kk-editorial .kpi-breakdown{position:fixed!important;top:var(--kk-visible-top,0px)!important;bottom:0;left:0!important;right:0!important;margin:auto;width:min(92vw,480px)!important;height:max-content;max-height:calc(var(--kk-visible-height,100vh) - 32px)!important;z-index:600!important;overflow:auto}
   .kk-editorial .trip-mobile{display:grid;gap:10px}
   .kk-editorial .trip-table-wrap,.kk-editorial .trip-table-wrap.editing{display:none!important}
   .kk-editorial .workspace table:not(.mobile-expense-table) td{overflow-wrap:anywhere}
   .kk-editorial .workspace div[style*="grid-template-columns: repeat(auto-fit"]{grid-template-columns:repeat(auto-fit,minmax(min(100%,160px),1fr))!important}
   .kk-editorial .workspace div[style*="grid-template-columns: 1fr 1fr"]{grid-template-columns:repeat(2,minmax(0,1fr))!important}
   .kk-editorial .workspace div[style*="display: flex"][style*="justify-content: space-between"]{flex-wrap:wrap;gap:8px}
 }
 @media(max-width:767px){
   .kk-editorial .dashboard-kpis,.kk-editorial .ratio-grid,.kk-editorial .editorial-kpis{grid-template-columns:repeat(2,minmax(0,1fr))}
   .kk-editorial .dashboard-kpi{padding:12px!important}
   .kk-editorial .editorial-number{font-size:clamp(19px,5vw,24px)!important}
   .kk-editorial .workspace div[style*="grid-template-columns: 1fr 1fr"]{grid-template-columns:minmax(0,1fr)!important}
   .kk-editorial .mobile-expense-table{display:block;min-width:0!important;width:100%}
   .kk-editorial .mobile-expense-table thead{position:absolute;width:1px;height:1px;overflow:hidden;clip-path:inset(50%);white-space:nowrap}
   .kk-editorial .mobile-expense-table tbody{display:grid;gap:12px}
   .kk-editorial .mobile-expense-table tr{display:grid;border:1px solid var(--rule)!important;border-radius:6px;padding:10px;min-width:0}
   .kk-editorial .mobile-expense-table td{display:grid;grid-template-columns:minmax(0,85px) minmax(0,1fr);gap:8px;align-items:center;white-space:normal!important;text-align:left!important;padding:5px 0!important;overflow-wrap:anywhere;min-width:0}
   .kk-editorial .mobile-expense-table td::before{font-size:12px;color:var(--muted)}
   .kk-editorial .mobile-expense-table td:nth-child(1)::before{content:"Date"}
   .kk-editorial .mobile-expense-table td:nth-child(2)::before{content:"Type"}
   .kk-editorial .mobile-expense-table td:nth-child(3)::before{content:"Category"}
   .kk-editorial .mobile-expense-table td:nth-child(4)::before{content:"Description"}
   .kk-editorial .mobile-expense-table td:nth-child(5)::before{content:"Truck / Vendor"}
   .kk-editorial .mobile-expense-table td:nth-child(6)::before{content:"Amount"}
   .kk-editorial .mobile-expense-table td:nth-child(7){display:flex;flex-wrap:wrap;gap:6px;border-top:1px solid var(--rule);margin-top:5px}
   .kk-editorial .mobile-expense-table td:nth-child(7) button{font-size:13px}
 }
 @media(max-width:360px){.kk-editorial .mobile-nav-items button{font-size:11px}.kk-editorial .editorial-number{font-size:19px!important}.kk-editorial .operational-summary{grid-template-columns:1fr}.kk-editorial .admin-brand>div{font-size:12px!important}}
 @media(max-height:450px) and (max-width:1023px){.kk-editorial .mobile-overlay .imp-header,.kk-editorial .mobile-overlay .imp-footer{padding:6px!important}.kk-editorial .mobile-overlay .imp-steps{display:none}.kk-editorial .fab-form{max-height:calc(var(--kk-visible-height,100vh) - 100px)}}

 `}</style>{children}</div></AppearanceContext.Provider>;
}
export default function App() {return <EditorialAppearance><AuthenticatedApp /></EditorialAppearance>;}
function AuthenticatedApp() {
  const [session, setSession] = useState(null);
  const [ready, setReady] = useState(false);
  const [recovery, setRecovery] = useState(passwordLink);
  const [member, setMember] = useState(null);
  const [accessError, setAccessError] = useState("");
  const previousUser = useRef(null);
  const userId = session?.user.id;
  useEffect(() => {
    let active = true;
    const { data: { subscription } } = supabase.auth.onAuthStateChange((event, nextSession) => {
      if (!active) return;
      if (previousUser.current !== nextSession?.user.id) {
        setMember(null); setAccessError(""); previousUser.current = nextSession?.user.id;
      }
      setSession(nextSession); setReady(true);
      if (event === "PASSWORD_RECOVERY") setRecovery(true);
      if (event === "SIGNED_OUT") { setMember(null); setRecovery(false); }
    });
    return () => { active = false; subscription.unsubscribe(); };
  }, []);
  useEffect(() => {
    let active = true;
    if (userId) supabase.rpc("kinkin_current_member").then(({ data, error }) => {
      if (!active) return;
      if (error || !data?.user_id) setAccessError("This account does not have dashboard access. Contact the owner.");
      else setMember(data);
    }).catch(() => { if (active) setAccessError("Unable to verify access. Please sign out and try again."); });
    return () => { active = false; };
  }, [userId]);
  async function signOut() {
    const { error } = await supabase.auth.signOut({ scope: "local" });
    if (error) { setAccessError("Sign out failed. Please try again."); return; }
    setSession(null); setMember(null); setRecovery(false);
  }
  if (!ready) return <AuthPanel><p>Checking session…</p></AuthPanel>;
  if (!session) return <LoginGate />;
  if (recovery) return <SetAccountPassword onComplete={() => { window.history.replaceState(null, "", window.location.pathname); setRecovery(false); }} onSignOut={signOut} />;
  if (accessError || !member || member.user_id !== session.user.id) return <AuthPanel><p role="status">{accessError || "Checking dashboard access…"}</p><button style={authButton} onClick={signOut}>Sign Out</button></AuthPanel>;
  return <KinKinApp key={session.user.id} session={session} onSignOut={signOut} member={member} />;
}
