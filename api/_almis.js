// api/_almis.js — Ashok Leyland Sales MIS: shared storage, calculations and chart renderer.
// Replaces the manual "AL (FY26-28).xlsx" workbook. Imported by api/alsales.js (screens/CRUD)
// and api/index.js (the 3-graph Dashboard report: PNG, email, WhatsApp, cron).
// Files in /api starting with "_" are NOT deployed as their own serverless functions.
// build 2026-12-12a — report image now also carries the full PO STATUS (MIS) table (marker: ALMIS-1212A)

// ---------- storage ----------
// One generic row table for every list-type sheet, plus one grid table for the free-form calc sheets.
export const SHEETS = ["vendors", "plan", "dispatch", "po", "daily", "complaints", "tests"];
export const GRIDS = ["price", "req", "patra", "gp350", "gimis", "hrpo", "pricing"];
let _ensured = false;
export async function ensureAlMis(sql) {
  if (_ensured) return;
  await sql`create table if not exists al_mis_rows (
    id serial primary key, sheet text not null, pos integer default 0,
    data jsonb not null default '{}'::jsonb, updated_at timestamptz default now(), updated_by text )`;
  await sql`create index if not exists al_mis_rows_sheet on al_mis_rows(sheet)`;
  await sql`create table if not exists al_mis_grid (
    key text primary key, grid jsonb not null default '{}'::jsonb, updated_at timestamptz default now(), updated_by text )`;
  _ensured = true;
}
export async function loadAll(sql) {
  await ensureAlMis(sql);
  const rows = await sql`select id, sheet, pos, data, updated_at from al_mis_rows order by sheet, pos, id`;
  const grids = await sql`select key, grid, updated_at from al_mis_grid`;
  const D = { rows: {}, grids: {} };
  for (const s of SHEETS) D.rows[s] = [];
  for (const r of rows) { if (!D.rows[r.sheet]) D.rows[r.sheet] = []; D.rows[r.sheet].push({ ...(r.data || {}), id: r.id, pos: r.pos }); }
  for (const g of grids) D.grids[g.key] = g.grid || {};
  return D;
}

// ---------- small helpers ----------
export const n = v => { if (v === null || v === undefined || v === "") return 0; const x = parseFloat(String(v).replace(/,/g, "")); return isFinite(x) ? x : 0; };
const r2 = x => Math.round(x * 100) / 100;
const r3 = x => Math.round(x * 1000) / 1000;
export function isoDate(v) {
  if (!v) return "";
  if (v instanceof Date) return isNaN(v) ? "" : v.toISOString().slice(0, 10);
  const s = String(v).trim();
  let m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s); if (m) return `${m[1]}-${m[2]}-${m[3]}`;
  m = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/.exec(s); if (m) return `${m[3]}-${m[2].padStart(2, "0")}-${m[1].padStart(2, "0")}`;
  const MON = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
  m = /^(\d{1,2})[- ]([A-Za-z]{3})[a-z]*[- ](\d{2,4})$/.exec(s);
  if (m && MON[m[2].toLowerCase()]) { const y = m[3].length === 2 ? "20" + m[3] : m[3]; return `${y}-${String(MON[m[2].toLowerCase()]).padStart(2, "0")}-${m[1].padStart(2, "0")}`; }
  return "";
}
export function istToday() {
  const o = {}; new Intl.DateTimeFormat("en-CA", { timeZone: "Asia/Kolkata", year: "numeric", month: "2-digit", day: "2-digit" }).formatToParts(new Date()).forEach(x => o[x.type] = x.value);
  return `${o.year}-${o.month}-${o.day}`;
}
const MON3 = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
export const FY_MONTHS = ["Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec", "Jan", "Feb", "Mar"];
// "26-27" for any date in Apr-2026..Mar-2027 — same rule as the workbook's FY column
export function fyOf(iso) { if (!iso) return ""; const y = +iso.slice(0, 4), m = +iso.slice(5, 7); const s = m >= 4 ? y : y - 1; return String(s - 2000).padStart(2, "0") + "-" + String(s - 1999).padStart(2, "0"); }
const addDays = (iso, k) => { const d = new Date(iso + "T00:00:00Z"); d.setUTCDate(d.getUTCDate() + k); return d.toISOString().slice(0, 10); };
const monthStart = iso => iso.slice(0, 8) + "01";
const prevMonthStart = iso => { const d = new Date(monthStart(iso) + "T00:00:00Z"); d.setUTCMonth(d.getUTCMonth() - 1); return d.toISOString().slice(0, 10); };
const monthEnd = iso => { const d = new Date(monthStart(iso) + "T00:00:00Z"); d.setUTCMonth(d.getUTCMonth() + 1); d.setUTCDate(0); return d.toISOString().slice(0, 10); };
const ddmmm = iso => iso ? `${iso.slice(8, 10)}-${MON3[+iso.slice(5, 7) - 1]}-${iso.slice(2, 4)}` : "";
const normName = s => String(s || "").replace(/\s+/g, " ").trim().toUpperCase();

// ---------- the calculations (everything the workbook did with formulas) ----------
export function buildModel(D, today) {
  today = today || istToday();
  const R = D.rows || {};
  const cancelledSet = new Set(((D.grids || {}).sapcancelled || {}).inv || []);
  const dispAll = (R.dispatch || []).map(r => ({ ...r, inv_date: isoDate(r.inv_date), po_date: isoDate(r.po_date), qty: n(r.qty) }))
    .map(r => ({ ...r, fy: fyOf(r.inv_date), month: r.inv_date ? MON3[+r.inv_date.slice(5, 7) - 1] : "",
      cancelled: r.cancelled === true || r.cancelled === "true" || cancelledSet.has(String(r.inv_no || "").trim()) }));
  const disp = dispAll.filter(r => !r.cancelled);     // cancelled invoices: shown, never counted

  // ---- MIS: PO-line status ----  billed = invoices for that material + PO no (+ manual adjustment)
  const billedBy = {};
  for (const d of disp) { const k = String(d.material || "").trim().toUpperCase() + "|" + String(d.po_no || "").trim(); billedBy[k] = (billedBy[k] || 0) + d.qty; }
  const po = (R.po || []).map(p => {
    const k = String(p.material || "").trim().toUpperCase() + "|" + String(p.po_no || "").trim();
    const billed = r3((billedBy[k] || 0) + n(p.billed_adj));
    const sc = p.short_close === true || p.short_close === "true" || p.short_close === 1;
    const bal = r2(n(p.po_qty) - billed);
    const status = sc ? "Short closed" : (bal <= 0.005 ? "Completed" : "Open");
    const openBal = status === "Open" ? bal : 0;
    return { ...p, po_date: isoDate(p.po_date), billed, balance: bal, short_close: sc, status, open_balance: openBal,
      bal_less_stock: status === "Open" ? r2(openBal - n(p.stock)) : null, value: r2(openBal * n(p.price)) };
  }).sort((a, b) => (a.po_date || "").localeCompare(b.po_date || "") || String(a.po_no).localeCompare(String(b.po_no)));
  const poTot = { po_qty: 0, billed: 0, open_balance: 0, stock: 0, ctl_plan: 0, in_transit: 0, a0_30: 0, a31_60: 0, a60: 0, value: 0 };
  for (const p of po) { for (const k of Object.keys(poTot)) poTot[k] += (k === "billed" || k === "open_balance" || k === "value") ? p[k] : n(p[k]); }
  for (const k of Object.keys(poTot)) poTot[k] = r2(poTot[k]);
  const openPOs = po.filter(p => p.status === "Open").length;

  // ---- daily dispatch + month-to-date cumulative (DASHBOARD sheet) ----
  const dayQty = {}; for (const d of disp) if (d.inv_date) dayQty[d.inv_date] = (dayQty[d.inv_date] || 0) + d.qty;
  const dailyRows = {}; for (const r of (R.daily || [])) { const dt = isoDate(r.date); if (dt) dailyRows[dt] = r; }
  const blank = v => v === null || v === undefined || v === "";
  // every calendar day from the first known date to today
  const allDates = Object.keys(dailyRows).concat(Object.keys(dayQty)).filter(Boolean).sort();
  const first = allDates[0] || monthStart(today);
  const daily = []; let cum = 0, lastPOB = null, lastStock = null;
  for (let dt = first; dt <= today; dt = addDays(dt, 1)) {
    if (dt.slice(8) === "01") cum = 0;
    const q = r3(dayQty[dt] || 0); cum = r3(cum + q);
    const e = dailyRows[dt] || {};
    let pob = blank(e.po_balance) ? null : Math.round(n(e.po_balance)), stock = blank(e.stock) ? null : Math.round(n(e.stock));
    let auto_pob = false, carry_stock = false;
    if (pob === null && dt === today) { pob = Math.round(poTot.open_balance); auto_pob = true; }
    if (pob === null && lastPOB !== null) { pob = lastPOB; auto_pob = true; }
    if (stock === null && lastStock !== null) { stock = lastStock; carry_stock = true; }
    if (pob !== null) lastPOB = pob; if (stock !== null) lastStock = stock;
    daily.push({ date: dt, id: e.id || null, po_balance: pob, auto_pob, stock, carry_stock, cutting_plan: blank(e.cutting_plan) ? null : Math.round(n(e.cutting_plan)),
      dispatch: q, cum_sales: cum, remarks: e.remarks || "" });
  }

  // ---- TREND CHART window: the current month only, 1st -> today (starts fresh every month, as the user's Excel does)
  const tFrom = monthStart(today), tTo = today;
  const trend = daily.filter(r => r.date >= tFrom && r.date <= tTo);

  // ---- MIS SUMMARY: month-wise per FY + daily cumulative grid ----
  const curFY = fyOf(today);
  const fyList = Array.from(new Set(["25-26", "26-27", "27-28", curFY].concat(disp.map(d => d.fy).filter(Boolean)))).sort();
  const monthly = {}; // fy -> [12] in FY order
  for (const fy of fyList) monthly[fy] = FY_MONTHS.map(() => 0);
  for (const d of disp) if (d.fy && monthly[d.fy]) monthly[d.fy][FY_MONTHS.indexOf(d.month)] += d.qty;
  const monthlyCum = {};
  for (const fy of fyList) { let c = 0; monthlyCum[fy] = monthly[fy].map(v => (c = r3(c + v))); monthly[fy] = monthly[fy].map(r3); }
  // FY chart: cumulative through the current month only
  const fyStartYear = 2000 + parseInt(curFY.slice(0, 2), 10);
  const curIdx = FY_MONTHS.indexOf(MON3[+today.slice(5, 7) - 1]);
  // FY chart: completed months only (the running month joins once it is over); in April show April so far
  const fyUpto = curIdx === 0 ? 0 : curIdx - 1;
  const fyChart = FY_MONTHS.map((m, i) => ({ month: m, cum: i <= fyUpto ? monthlyCum[curFY][i] : null }));
  // daily grid: rows 1..31 x 12 FY months, value = dispatch that day ("" after today / invalid date)
  const dailyGrid = { fy: curFY, days: [] };
  for (let dd = 1; dd <= 31; dd++) {
    const row = { day: dd, vals: [], cum: [] };
    FY_MONTHS.forEach((m, i) => {
      const y = i <= 8 ? fyStartYear : fyStartYear + 1; const mm = MON3.indexOf(m) + 1;
      const iso = `${y}-${String(mm).padStart(2, "0")}-${String(dd).padStart(2, "0")}`;
      const valid = isoDate(iso) && new Date(iso + "T00:00:00Z").getUTCDate() === dd && iso <= today;
      row.vals.push(valid ? r3(dayQty[iso] || 0) : null);
    });
    dailyGrid.days.push(row);
  }
  FY_MONTHS.forEach((m, i) => { let c = 0; for (const row of dailyGrid.days) { const v = row.vals[i]; row.cum[i] = v === null ? null : (c = r3(c + v)); } });
  // DAILY CUMULATIVE SALES chart: last 3 months (current + 2 before), day 1..31
  const cumMonths = [];
  for (let k = 2; k >= 0; k--) {
    let ms = monthStart(today); for (let j = 0; j < k; j++) ms = prevMonthStart(ms);
    const me = monthEnd(ms); const pts = []; let c = 0;
    for (let dd = 1; dd <= 31; dd++) {
      const iso = ms.slice(0, 8) + String(dd).padStart(2, "0");
      if (iso > me || iso > today) { pts.push(null); continue; }
      c = r3(c + (dayQty[iso] || 0)); pts.push(c);
    }
    cumMonths.push({ label: MON3[+ms.slice(5, 7) - 1], key: ms.slice(0, 7), pts });
  }

  // ---- KPIs: vendor-wise / grade-wise / complaints / overall ----
  const vendors = (R.vendors || []).slice().sort((a, b) => n(a.sno) - n(b.sno) || String(a.name).localeCompare(String(b.name)));
  const vNames = vendors.map(v => normName(v.name)).filter(Boolean);
  const byVendor = {}, byGrade = {};
  for (const d of disp) {
    const v = normName(d.vendor) || "(blank)", g = String(d.grade || "").trim().toUpperCase() || "(blank)";
    (byVendor[v] = byVendor[v] || {})[d.fy] = ((byVendor[v] || {})[d.fy] || 0) + d.qty;
    (byGrade[g] = byGrade[g] || {})[d.fy] = ((byGrade[g] || {})[d.fy] || 0) + d.qty;
  }
  const vendorRows = Array.from(new Set(vNames.concat(Object.keys(byVendor)))).map(v => ({ vendor: v, master: vNames.includes(v), fy: byVendor[v] || {} }));
  const gradeOrder = ["IS2062", "YS350", "BSK46", "YS550", "YST210", "YST240", "YST350", "YST310", "CRD"];
  const gradeRows = Array.from(new Set(gradeOrder.concat(Object.keys(byGrade)))).map(g => ({ grade: g, fy: byGrade[g] || {} }));
  const cmp = R.complaints || [];
  const st = s => String(s || "").trim().toUpperCase();
  const resolvedDays = cmp.map(c => { const a = isoDate(c.date), b = isoDate(c.closed_date); return a && b ? (new Date(b) - new Date(a)) / 864e5 : null; }).filter(x => x !== null && x >= 0);
  const tests = R.tests || [];
  const testDays = tests.map(t => { const a = isoDate(t.date), b = isoDate(t.recd_date); return a && b ? (new Date(b) - new Date(a)) / 864e5 : null; }).filter(x => x !== null && x >= 0);
  const kpi = {
    overall: { po_qty: poTot.po_qty, billed: poTot.billed, balance: poTot.open_balance,
      completion: poTot.po_qty ? poTot.billed / poTot.po_qty : null, active: po.length,
      completed: po.filter(p => p.status !== "Open").length, short_closed: po.filter(p => p.short_close).length, pending: openPOs },
    complaints: { total: cmp.length, open: cmp.filter(c => st(c.status) === "OPEN").length, in_progress: cmp.filter(c => st(c.status) === "IN PROGRESS").length,
      resolved: cmp.filter(c => ["RESOLVED", "CLOSED"].includes(st(c.status))).length,
      accepted: cmp.filter(c => st(c.status) === "VENDOR ACCEPTED").length, declined: cmp.filter(c => st(c.status) === "VENDOR DECLINED").length,
      avg_days: resolvedDays.length ? r2(resolvedDays.reduce((a, b) => a + b, 0) / resolvedDays.length) : null },
    tests: { total: tests.length, recd: tests.filter(t => st(t.status) === "RECD").length, pending: tests.filter(t => st(t.status) === "PENDING").length,
      failed: tests.filter(t => st(t.status) === "FAILED").length, avg_days: testDays.length ? r2(testDays.reduce((a, b) => a + b, 0) / testDays.length) : null }
  };
  kpi.tests.rate = kpi.tests.total ? kpi.tests.recd / kpi.tests.total : null;

  // AL Plan: delay = actual - planned
  const plan = (R.plan || []).map(p => { const a = isoDate(p.planned), b = isoDate(p.actual); return { ...p, date: isoDate(p.date), planned: a, actual: b, delay: a && b ? Math.round((new Date(b) - new Date(a)) / 864e5) : null }; });

  const todayRow = daily.find(r => r.date === today) || {};
  const mtd = (daily.filter(r => r.date.slice(0, 7) === today.slice(0, 7)).pop() || {}).cum_sales || 0;
  return {
    today, fy: curFY, fyList, po, poTot, openPOs, dispatch: dispAll, cancelledCount: dispAll.length - disp.length, daily, trend, trendRange: [tFrom, tTo],
    monthly, monthlyCum, fyChart, dailyGrid, cumMonths, vendorRows, gradeRows, kpi, plan,
    head: { mtd: r2(mtd), fytd: r2(monthlyCum[curFY][curIdx] || 0), open_balance: poTot.open_balance, open_pos: openPOs,
      stock: todayRow.stock ?? null, yesterday: r2(dayQty[addDays(today, -1)] || 0) }
  };
}

// ---------- the 3 Dashboard graphs as one SVG (same SVG on screen and in the PNG report) ----------
const ESC = s => String(s ?? "").replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
const fmtN = v => (v === null || v === undefined) ? "" : Math.round(v).toLocaleString("en-IN");   // charts: whole numbers only
function niceMax(v) { if (v <= 0) return 10; const p = Math.pow(10, Math.floor(Math.log10(v))); const f = v / p; const s = f <= 1 ? 1 : f <= 2 ? 2 : f <= 2.5 ? 2.5 : f <= 5 ? 5 : 10; return s * p; }
const MARK = {
  square: (x, y, c) => `<rect x="${x - 3.5}" y="${y - 3.5}" width="7" height="7" fill="${c}"/>`,
  circle: (x, y, c) => `<circle cx="${x}" cy="${y}" r="3.8" fill="${c}"/>`,
  diamond: (x, y, c) => `<path d="M${x} ${y - 5}L${x + 5} ${y}L${x} ${y + 5}L${x - 5} ${y}Z" fill="${c}"/>`,
  triangle: (x, y, c) => `<path d="M${x} ${y - 5}L${x + 5} ${y + 4}L${x - 5} ${y + 4}Z" fill="${c}"/>`,
  none: () => ""
};
// one line chart panel. series: [{name,color,marker,vals:[...]}], labels: x labels
function linePanel(ox, oy, W, H, title, labels, series, opt = {}) {
  const el = [];
  const L = ox + 58, R = ox + W - 18, T = oy + 46, B = oy + H - (opt.rotate ? 100 : 52);
  el.push(`<rect x="${ox}" y="${oy}" width="${W}" height="${H}" rx="10" fill="#fff" stroke="#d6dee6"/>`);
  el.push(`<text x="${ox + W / 2}" y="${oy + 28}" text-anchor="middle" font-size="17" font-weight="700" fill="#4a4a4a">${ESC(title)}</text>`);
  let mx = 0; for (const s of series) for (const v of s.vals) if (v !== null && v !== undefined && v > mx) mx = v;
  mx = niceMax(mx * 1.08);
  const ticks = 5;
  for (let i = 0; i <= ticks; i++) {
    const v = mx * i / ticks, y = B - (B - T) * i / ticks;
    el.push(`<line x1="${L}" y1="${y}" x2="${R}" y2="${y}" stroke="${i ? "#eceff2" : "#9aa5b1"}"/>`);
    el.push(`<text x="${L - 8}" y="${y + 4}" text-anchor="end" font-size="11" fill="#666">${fmtN(v)}</text>`);
  }
  const nx = labels.length, step = nx > 1 ? (R - L) / (nx - 1) : 0;
  const X = i => nx > 1 ? L + step * i : (L + R) / 2, Y = v => B - (B - T) * (v / mx);
  const every = Math.max(1, Math.ceil(nx / (opt.maxLabels || 31)));
  labels.forEach((lb, i) => {
    if (i % every) return;
    if (opt.rotate) el.push(`<text transform="translate(${X(i) + 4},${B + 12}) rotate(-45)" text-anchor="end" font-size="10.5" fill="#666">${ESC(lb)}</text>`);
    else el.push(`<text x="${X(i)}" y="${B + 17}" text-anchor="middle" font-size="11" fill="#666">${ESC(lb)}</text>`);
  });
  const placed = []; // crude label de-overlap (per x column)
  series.forEach((s, si) => {
    let d = "", pen = false;
    s.vals.forEach((v, i) => { if (v === null || v === undefined) { pen = false; return; } d += (pen ? "L" : "M") + X(i).toFixed(1) + " " + Y(v).toFixed(1); pen = true; });
    if (d) el.push(`<path d="${d}" fill="none" stroke="${s.color}" stroke-width="2.6" stroke-linejoin="round"/>`);
    s.vals.forEach((v, i) => {
      if (v === null || v === undefined) return;
      el.push((MARK[s.marker || "none"] || MARK.none)(X(i), Y(v), s.color));
      const isLast = i === s.vals.reduce((a, x, j) => (x === null || x === undefined) ? a : j, -1);
      if (opt.labels !== false && (s.labels !== false || (s.lastLabel && isLast))) {
        let ly = Y(v) - 8; const key = i;
        for (const p of placed) if (p.i === key && Math.abs(p.y - ly) < 11) ly = p.y - 11;
        placed.push({ i: key, y: ly });
        const show = s.labels === false ? isLast : (opt.labelAll || i % every === 0 || isLast);
        if (show) el.push(`<text x="${X(i)}" y="${ly}" text-anchor="middle" font-size="${opt.lblSize || 10}" font-weight="700" fill="${opt.lblColor || "#333"}">${fmtN(v)}</text>`);
      }
    });
  });
  // legend
  let lx = ox + W / 2 - series.length * 75, ly = oy + H - 16;
  series.forEach(s => {
    el.push(`<line x1="${lx}" y1="${ly - 4}" x2="${lx + 24}" y2="${ly - 4}" stroke="${s.color}" stroke-width="2.6"/>` + (MARK[s.marker || "none"] || MARK.none)(lx + 12, ly - 4, s.color));
    el.push(`<text x="${lx + 30}" y="${ly}" font-size="12" fill="#444">${ESC(s.name)}</text>`); lx += 150;
  });
  return el.join("");
}
// ---------- PO STATUS (MIS) table for the report image ----------
const cut = (s, k) => { s = String(s == null ? "" : s); return s.length > k ? s.slice(0, k - 1) + "…" : s; };
// same grade row colours as the PO Status page: IS2062/YS240 light blue, YS350 blue, BSK46 yellow, else white
const gradeFill = g => { g = String(g || "").toUpperCase().replace(/[\s-]/g, ""); return /^(IS2062|YS240)/.test(g) ? "#DBEEF4" : /^YS350/.test(g) ? "#558ED5" : /^BSK46/.test(g) ? "#FFFF00" : null; };
function poTable(ox, oy, W, M) {
  const rows = (M.po || []).filter(p => p.status === "Open");   // active POs only (open balance, not completed/short-closed)
  const cols = [
    { k: "material", t: "Material No.", w: 90, a: "l" }, { k: "item", t: "Item", w: 250, a: "l" },
    { k: "po_no", t: "PO No.", w: 96, a: "l" }, { k: "po_date", t: "PO Dt.", w: 66, a: "l" },
    { k: "grade", t: "Grade", w: 58, a: "l" }, { k: "po_qty", t: "PO Qty", w: 58, a: "r" },
    { k: "billed", t: "Billed", w: 62, a: "r" }, { k: "balance", t: "Balance", w: 66, a: "r" },
    { k: "sc", t: "SC", w: 32, a: "c" }, { k: "stock", t: "Stock", w: 58, a: "r" },
    { k: "ctl_plan", t: "CTL", w: 52, a: "r" }, { k: "in_transit", t: "In Tr.", w: 56, a: "r" },
    { k: "a0_30", t: "0-30", w: 56, a: "r" }, { k: "a31_60", t: "31-60", w: 56, a: "r" },
    { k: "a60", t: ">60", w: 50, a: "r" }, { k: "price", t: "Price", w: 66, a: "r" }
  ];
  const sumW = cols.reduce((s, c) => s + c.w, 0), scl = W / sumW;
  let x = ox; for (const c of cols) { c.x = x; c.ww = c.w * scl; x += c.ww; }
  const col = k => cols.find(c => c.k === k);
  const f = v => { if (v === null || v === undefined || v === "") return ""; const num = Number(String(v).replace(/,/g, "")); return isFinite(num) ? num.toLocaleString("en-IN", { maximumFractionDigits: 2 }) : ESC(String(v)); };
  const el = [];
  const titleH = 30, headH = 26, rowH = 22;
  el.push(`<text x="${ox + W / 2}" y="${oy + 20}" text-anchor="middle" font-size="16" font-weight="700" fill="#4a4a4a">PO STATUS (MIS) — ACTIVE</text>`);
  // grade colour legend (right of title)
  { let lx = ox + W - 310; const ly = oy + 20; for (const g of [["#DBEEF4", "IS2062/YS240"], ["#558ED5", "YS350"], ["#FFFF00", "BSK46"]]) { el.push(`<rect x="${lx}" y="${ly - 10}" width="12" height="12" fill="${g[0]}" stroke="#b9c3cd"/>`); el.push(`<text x="${lx + 16}" y="${ly}" font-size="10.5" fill="#555">${ESC(g[1])}</text>`); lx += 30 + g[1].length * 6; } }
  let y = oy + titleH; const top = y;
  const place = (c, ty, val, o = {}) => { const tx = c.a === "r" ? c.x + c.ww - 6 : c.a === "c" ? c.x + c.ww / 2 : c.x + 6; const anc = c.a === "r" ? "end" : c.a === "c" ? "middle" : "start"; el.push(`<text x="${tx}" y="${ty}" text-anchor="${anc}" font-size="${o.size || 9.3}" ${o.bold ? 'font-weight="700"' : ""} fill="${o.fill || "#1a2233"}">${val}</text>`); };
  el.push(`<rect x="${ox}" y="${y}" width="${W}" height="${headH}" fill="#0e2a47"/>`);
  for (const c of cols) place(c, y + 17, ESC(c.t), { bold: true, fill: "#fff", size: 10 });
  y += headH;
  const tot = { po_qty: 0, billed: 0, balance: 0, stock: 0, ctl_plan: 0, in_transit: 0, a0_30: 0, a31_60: 0, a60: 0 };
  rows.forEach((r, i) => {
    const bg = gradeFill(r.grade);
    if (bg) el.push(`<rect x="${ox}" y="${y}" width="${W}" height="${rowH}" fill="${bg}"/>`);
    else if (i % 2) el.push(`<rect x="${ox}" y="${y}" width="${W}" height="${rowH}" fill="#f4f7fa"/>`);
    const dark = bg === "#558ED5";   // YS350 row: dark blue, use black text for contrast
    place(col("material"), y + 15, ESC(r.material || ""));
    place(col("item"), y + 15, ESC(cut(r.item, 52)));
    place(col("po_no"), y + 15, ESC(r.po_no || ""));
    place(col("po_date"), y + 15, ESC(ddmmm(r.po_date)));
    place(col("grade"), y + 15, ESC(r.grade || ""));
    place(col("po_qty"), y + 15, f(r.po_qty));
    place(col("billed"), y + 15, f(r.billed));
    place(col("balance"), y + 15, f(r.balance), { bold: true, fill: dark ? "#0b1d33" : (n(r.balance) > 0.005 ? "#1e63c7" : "#8a94a0") });
    place(col("sc"), y + 15, r.short_close ? "✓" : "", { fill: "#2e7d32", bold: true });
    place(col("stock"), y + 15, f(r.stock));
    place(col("ctl_plan"), y + 15, f(r.ctl_plan));
    place(col("in_transit"), y + 15, f(r.in_transit));
    place(col("a0_30"), y + 15, f(r.a0_30));
    place(col("a31_60"), y + 15, f(r.a31_60));
    place(col("a60"), y + 15, f(r.a60));
    place(col("price"), y + 15, f(r.price));
    tot.po_qty += n(r.po_qty); tot.billed += n(r.billed); tot.balance += n(r.balance); tot.stock += n(r.stock); tot.ctl_plan += n(r.ctl_plan); tot.in_transit += n(r.in_transit); tot.a0_30 += n(r.a0_30); tot.a31_60 += n(r.a31_60); tot.a60 += n(r.a60);
    el.push(`<line x1="${ox}" y1="${y + rowH}" x2="${ox + W}" y2="${y + rowH}" stroke="#e3e9ef"/>`);
    y += rowH;
  });
  el.push(`<rect x="${ox}" y="${y}" width="${W}" height="${rowH}" fill="#eef3f8"/>`);
  place(col("item"), y + 15, "Total (" + rows.length + ")", { bold: true, fill: "#0e2a47" });
  for (const k of ["po_qty", "billed", "balance", "stock", "ctl_plan", "in_transit", "a0_30", "a31_60", "a60"])
    place(col(k), y + 15, f(r2(tot[k])), { bold: true, fill: k === "balance" ? "#1e63c7" : "#0e2a47" });
  y += rowH;
  for (const c of cols) if (c.x > ox + 0.5) el.push(`<line x1="${c.x}" y1="${top + headH}" x2="${c.x}" y2="${y}" stroke="#e3e9ef"/>`);
  el.push(`<rect x="${ox}" y="${top}" width="${W}" height="${y - top}" fill="none" stroke="#c7d0da"/>`);
  return { svg: el.join(""), height: y - oy };
}

export function chartsSvg(M, opt = {}) {
  const W = opt.report ? 1320 : 1100, P = W - 40, H1 = 430, H2 = 400, H3 = 360;
  const el = [];
  const report = !!opt.report;     // the emailed / WhatsApp image: Trend + Daily Cumulative only
  let y = 0;
  if (report) {
    // same look as the other daily report images (AL stock, Wheels India): blue title band + yellow "As on" chip
    el.push(`<rect x="0" y="0" width="${W}" height="40" fill="#2f9fe0"/>`);
    el.push(`<text x="${W / 2}" y="27" text-anchor="middle" font-size="19" font-weight="700" fill="#fff">ASHOK LEYLAND — SALES DASHBOARD</text>`);
    el.push(`<rect x="20" y="54" width="230" height="28" fill="#ffe08a"/><text x="135" y="73" text-anchor="middle" font-size="14.5" font-weight="700" fill="#5a4500">As on ${ESC(ddmmm(M.today))}</text>`);
    el.push(`<text x="${W - 20}" y="73" text-anchor="end" font-size="14.5" font-weight="700" fill="#0e2a47">Month to date ${fmtN(M.head.mtd)} MT  ·  FY ${ESC(M.fy)} ${fmtN(M.head.fytd)} MT  ·  Open PO ${fmtN(M.head.open_balance)} MT</text>`);
    y = 96;
  } else if (opt.header !== false) {
    el.push(`<rect x="0" y="0" width="${W}" height="64" fill="#0e2a47"/>`);
    el.push(`<text x="20" y="28" font-size="20" font-weight="700" fill="#fff">Ashok Leyland — Sales Dashboard</text>`);
    el.push(`<text x="20" y="50" font-size="12.5" fill="#c9d6e3">Bharat Steel (Chennai) Pvt. Ltd. · as on ${ESC(ddmmm(M.today))} · MTD ${fmtN(M.head.mtd)} MT · FY ${ESC(M.fy)} ${fmtN(M.head.fytd)} MT · Open PO balance ${fmtN(M.head.open_balance)} MT</text>`);
    y = 80;
  } else y = 10;
  // 1. TREND CHART
  const t = M.trend;
  el.push(linePanel(20, y, P, H1, "TREND CHART", t.map(r => ddmmm(r.date)), [
    { name: "PO Balance", color: "#6e4c9e", marker: "square", vals: t.map(r => r.po_balance) },
    { name: "Cumulative Sales", color: "#2e75b6", marker: "circle", vals: t.map(r => r.cum_sales) },
    { name: "Stock", color: "#c0392b", marker: "diamond", vals: t.map(r => r.stock) },
    { name: "Cutting Plan", color: "#8db33c", marker: "triangle", vals: t.map(r => r.cutting_plan) }
  ], { rotate: true, labelAll: true, lblSize: 9 }));
  y += H1 + 16;
  // 2. DAILY CUMULATIVE SALES (last 3 months)
  const cols = ["#c0504d", "#9bbb59", "#7b5ea7"];   // oldest red, previous green, current purple (as in the workbook)
  el.push(linePanel(20, y, P, H2, "DAILY CUMULATIVE SALES", Array.from({ length: 31 }, (_, i) => String(i + 1)),
    M.cumMonths.map((m, i) => ({ name: m.label, color: cols[i], marker: i === 2 ? "circle" : "none", labels: i === 2, lastLabel: true, vals: m.pts })),
    { labelAll: true, maxLabels: 31, lblSize: 9.5 }));
  y += H2 + 16;
  if (report) {
    // PO STATUS (MIS) — full line-item table, stacked under the two charts
    const pt = poTable(20, y, P, M);
    el.push(pt.svg);
    y += pt.height + 14;
  }
  if (!report) {
  // 3. FISCAL YEAR (cumulative)
  el.push(linePanel(20, y, P, H3, "FISCAL YEAR", FY_MONTHS, [
    { name: "FY " + M.fy + " Cumulative (MT)", color: "#2e75b6", marker: "circle", vals: M.fyChart.map(p => p.cum) }
  ], { labelAll: true, lblSize: 11 }));
  y += H3 + 12;
  }
  el.push(`<text x="20" y="${y + 8}" font-size="10.5" fill="#999">${report ? "Computer-generated report - may contain mistakes.  Bharat Steel (Chennai) Pvt. Ltd. · info@bharatsteels.in  ·  generated " + new Date().toLocaleString("en-IN", { timeZone: "Asia/Kolkata", day: "2-digit", month: "short", hour: "2-digit", minute: "2-digit" }) : "System generated from the AL Sales MIS (mis.bharatsteels.in) — may contain mistakes."}</text>`);
  const H = y + 20;
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" font-family="DejaVu Sans, Arial, sans-serif"><rect width="${W}" height="${H}" fill="${report ? "#ffffff" : "#f5f7f9"}"/>${el.join("")}</svg>`;
}
