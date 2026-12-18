// api/alsales.js — Ashok Leyland Sales MIS backend (replaces the manual AL (FY26-28).xlsx).
// Routes (/api/alsales):
//   GET  ?fmt=all            -> every sheet's rows + calc grids + the computed model (MIS, summary, KPIs, charts data)
//   GET  ?fmt=svg            -> the 3 Dashboard graphs as SVG (same picture as the emailed/WhatsApp report)
//   POST {action:'save', sheet, row}          add / update one row (row.id = update)
//   POST {action:'delete', sheet, id}         delete one row
//   POST {action:'save_grid', key, grid}      save one free-form calc sheet (Price Matrix, AL REQ, Patra Pipe, GP350, GI MIS, HRPO)
//   POST {action:'import', sheets, grids, replace:[...]}   one-shot import from the Excel (parsed in the browser)
// Auth: when AUTH_SECRET is set (portal login on), a valid portal session cookie is required.
// build 2026-12-11a — Scan Log: OCR a PO screenshot into PO Status, dedup on PO No + Material (marker: ALSALES-1211A)
import { neon } from "@neondatabase/serverless";
import { ensureAlMis, loadAll, buildModel, chartsSvg, SHEETS, GRIDS } from "./_almis.js";

let sql = null;
export function _setSql(fn) { sql = fn; }           // test hook
const getSql = () => (sql = sql || neon(process.env.DATABASE_URL));

// fields kept per sheet (anything else posted is dropped)
export const FIELDS = {
  vendors: ["sno", "code", "name", "area", "contact", "phone", "email", "status", "remarks", "sap_names"],
  plan: ["date", "vendor", "size", "grade", "tonnage", "nos", "remarks", "planned", "actual"],
  dispatch: ["vendor", "material", "item", "po_no", "po_date", "grade", "inv_date", "inv_no", "qty", "vehicle", "heat", "make", "remarks", "source", "sap_key", "sap_desc", "sap_shipto", "cancelled"],
  po: ["material", "item", "po_no", "po_date", "grade", "po_qty", "billed_adj", "short_close", "stock", "ctl_plan", "in_transit", "a0_30", "a31_60", "a60", "price", "remarks"],
  daily: ["date", "po_balance", "stock", "cutting_plan", "remarks"],

  complaints: ["sno", "date", "vendor", "inv_no", "inv_date", "description", "solution", "response", "status", "remarks", "closed_date"],
  tests: ["date", "vendor", "inv_no", "heat", "status", "recd_date", "remarks"]
};
const json = (res, code, obj) => { res.setHeader("Cache-Control", "no-store"); res.statusCode = code; res.setHeader("Content-Type", "application/json"); res.end(JSON.stringify(obj)); };
async function readBody(req) {
  if (req.body && typeof req.body === "object") return req.body;
  if (typeof req.body === "string") { try { return JSON.parse(req.body); } catch { return {}; } }
  let raw = ""; await new Promise(r => { req.on("data", c => raw += c); req.on("end", r); req.on("error", r); });
  try { return JSON.parse(raw || "{}"); } catch { return {}; }
}
function clean(sheet, row) {
  const o = {};
  if (sheet === "daily") for (const k of ["po_balance", "stock", "cutting_plan"]) if (row[k] !== undefined && row[k] !== null && row[k] !== "" && isFinite(+row[k])) row = { ...row, [k]: Math.round(+row[k]) };
  for (const k of FIELDS[sheet] || []) {
    let v = row[k];
    if (v === undefined) continue;
    if (typeof v === "string") v = v.trim().slice(0, 2000);
    o[k] = v;
  }
  return o;
}

// ---- Scan Log: read a PO screenshot with Claude vision, map to PO rows, dedup on PO No + Material ----
const SCAN_FIELDS = ["material", "item", "po_no", "po_date", "grade", "po_qty", "price"];
const normKey = s => String(s == null ? "" : s).toUpperCase().replace(/[\s\-]/g, "").trim();
function poIso(v) {
  if (v == null || v === "") return "";
  const s = String(v).trim();
  let m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s); if (m) return m[1] + "-" + m[2] + "-" + m[3];
  m = /^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{2,4})$/.exec(s);
  if (m) { let y = m[3]; if (y.length === 2) y = "20" + y; return y + "-" + m[2].padStart(2, "0") + "-" + m[1].padStart(2, "0"); }
  const MON = { jan: "01", feb: "02", mar: "03", apr: "04", may: "05", jun: "06", jul: "07", aug: "08", sep: "09", oct: "10", nov: "11", dec: "12" };
  m = /^(\d{1,2})[-\/ ]([A-Za-z]{3,})[-\/ ](\d{2,4})$/.exec(s);
  if (m) { const mo = MON[m[2].slice(0, 3).toLowerCase()]; if (mo) { let y = m[3]; if (y.length === 2) y = "20" + y; return y + "-" + mo + "-" + m[1].padStart(2, "0"); } }
  return s;
}
const toNum = v => { if (v == null || v === "") return ""; const n = Number(String(v).replace(/[, ]/g, "")); return isFinite(n) ? n : ""; };
function normScanRow(r) {
  r = r || {};
  return { material: String(r.material || "").trim(), item: String(r.item || "").trim(), po_no: String(r.po_no || "").trim(),
    po_date: poIso(r.po_date), grade: String(r.grade || "").trim(), po_qty: toNum(r.po_qty), price: toNum(r.price) };
}
function fieldEq(f, a, b) {
  if (f === "po_date") return poIso(a) === poIso(b);
  if (f === "po_qty" || f === "price") return toNum(a) === toNum(b);
  return String(a == null ? "" : a).trim() === String(b == null ? "" : b).trim();
}
async function scanExtract(dataUrl) {
  const key = process.env.ANTHROPIC_API_KEY || process.env.CLAUDE_API_KEY;
  if (!key) throw new Error("Scan is not set up yet — add ANTHROPIC_API_KEY in Vercel (Project → Settings → Environment Variables) and redeploy.");
  const m = /^data:([^;]+);base64,(.+)$/s.exec(String(dataUrl || ""));
  if (!m) throw new Error("bad image");
  const media = m[1], b64 = m[2];
  const model = process.env.SCAN_MODEL || "claude-sonnet-5-5";
  const prompt = 'This image is a Purchase Order (PO) status table. Read every data row and return ONLY a JSON array (no prose, no code fence). Each element: {"material":string,"item":string,"po_no":string,"po_date":"YYYY-MM-DD","grade":string,"po_qty":number,"price":number}. material=Material No., item=full Item description exactly as shown, po_no=PO No., po_date=PO Date as YYYY-MM-DD, grade=Grade text as shown, po_qty=PO Qty as a number, price=Price as a number. Skip header rows and any Total row. If a cell is blank use "" (or null for numbers). Copy values exactly as printed; never invent or guess a value.';
  const resp = await fetch("https://api.anthropic.com/v1/messages", {
    method: "POST",
    headers: { "x-api-key": key, "anthropic-version": "2023-06-01", "content-type": "application/json" },
    body: JSON.stringify({ model, max_tokens: 4000, messages: [{ role: "user", content: [{ type: "image", source: { type: "base64", media_type: media, data: b64 } }, { type: "text", text: prompt }] }] })
  });
  const j = await resp.json().catch(() => ({}));
  if (!resp.ok) throw new Error("vision API: " + ((j && j.error && j.error.message) || ("HTTP " + resp.status)));
  let txt = ((j.content && j.content.map(c => c.text || "").join("")) || "").trim();
  txt = txt.replace(/^```(?:json)?/i, "").replace(/```$/, "").trim();
  const a = txt.indexOf("["), z = txt.lastIndexOf("]");
  if (a < 0 || z < 0) throw new Error("could not read any rows from the image");
  let arr; try { arr = JSON.parse(txt.slice(a, z + 1)); } catch (e) { throw new Error("could not parse the scanned rows"); }
  return (Array.isArray(arr) ? arr : []).map(normScanRow).filter(r => r.material || r.po_no);
}
function classifyScan(scanRows, existing) {
  const byKey = {}; for (const r of existing) { const d = r.data || {}; byKey[normKey(d.po_no) + "|" + normKey(d.material)] = { id: r.id, data: d }; }
  const seen = {};
  return scanRows.map(r => {
    const k = normKey(r.po_no) + "|" + normKey(r.material);
    const ex = byKey[k];
    if (!ex) { if (seen[k]) return { ...r, _status: "dup" }; seen[k] = 1; return { ...r, _status: "new" }; }
    const same = SCAN_FIELDS.every(f => fieldEq(f, ex.data[f], r[f]));
    return { ...r, _status: same ? "dup" : "update", _id: ex.id };
  });
}

// ---- auth (same signed cookie as the rest of the portal; see api/index.js handlerAuth) ----
function authSecret() { return process.env.AUTH_SECRET || ""; }
const _b64u = buf => Buffer.from(buf).toString("base64").replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
async function hmac(body, secret) {
  const key = await globalThis.crypto.subtle.importKey("raw", new TextEncoder().encode(secret), { name: "HMAC", hash: "SHA-256" }, false, ["sign"]);
  return _b64u(new Uint8Array(await globalThis.crypto.subtle.sign("HMAC", key, new TextEncoder().encode(body))));
}
async function currentUser(req) {
  const s = process.env.AUTH_SECRET || process.env.CRON_SECRET || "";
  const m = /(?:^|; )bsc_session=([^;]+)/.exec(req.headers.cookie || ""); if (!s || !m) return null;
  const [body, sig] = decodeURIComponent(m[1]).split("."); if (!body || !sig) return null;
  try { if (sig !== await hmac(body, s)) return null; const o = JSON.parse(Buffer.from(body.replace(/-/g, "+").replace(/_/g, "/"), "base64").toString("utf8")); if (o.exp && Date.now() > o.exp) return null; return o; } catch { return null; }
}

export default async function handler(req, res) {
  const url = req.url || "";
  const fmt = (/[?&]fmt=([a-z]+)/.exec(url) || [])[1] || "";
  try {
    const db = getSql();
    if (req.method === "POST" && fmt === "sapsync") {
      if (!process.env.CRON_SECRET || (req.headers.authorization || "") !== "Bearer " + process.env.CRON_SECRET) return json(res, 401, { error: "unauthorized" });
      await ensureAlMis(db);
      const b = await readBody(req);
      return json(res, 200, await sapSync(db, b));
    }
    let who = "";
    if (authSecret()) {
      const u = await currentUser(req);
      const cron = process.env.CRON_SECRET && (req.headers.authorization || "") === "Bearer " + process.env.CRON_SECRET;
      if (!u && !cron) return json(res, 401, { error: "login required" });
      if (u && !u.admin && !(u.modules || []).includes("al")) return json(res, 403, { error: "no access to Ashok Leyland — ask an admin to tick it under Users" });
      who = (u && (u.email || u.e)) || "cron";
    }
    await ensureAlMis(db);

    if (req.method === "GET") {
      const D = await loadAll(db);
      const M = buildModel(D);
      if (fmt === "svg") { res.setHeader("Content-Type", "image/svg+xml"); res.setHeader("Cache-Control", "no-store"); res.statusCode = 200; return res.end(chartsSvg(M, { header: false })); }
      return json(res, 200, { ok: true, rows: D.rows, grids: D.grids, model: M });
    }

    if (req.method === "POST") {
      const b = await readBody(req);
      const act = b.action;
      if (act === "save") {
        if (!SHEETS.includes(b.sheet)) return json(res, 400, { error: "unknown sheet" });
        const data = clean(b.sheet, b.row || {});
        if (b.row && b.row.id) {
          const r = await db`update al_mis_rows set data=${JSON.stringify(data)}::jsonb, updated_at=now(), updated_by=${who} where id=${Number(b.row.id)} and sheet=${b.sheet} returning id`;
          if (!r.length) return json(res, 404, { error: "row not found" });
          return json(res, 200, { ok: true, id: r[0].id });
        }
        const mx = await db`select coalesce(max(pos),0)+1 as p from al_mis_rows where sheet=${b.sheet}`;
        const r = await db`insert into al_mis_rows (sheet,pos,data,updated_by) values (${b.sheet}, ${mx[0].p}, ${JSON.stringify(data)}::jsonb, ${who}) returning id`;
        return json(res, 200, { ok: true, id: r[0].id });
      }
      if (act === "delete") {
        if (!SHEETS.includes(b.sheet)) return json(res, 400, { error: "unknown sheet" });
        await db`delete from al_mis_rows where id=${Number(b.id)} and sheet=${b.sheet}`;
        return json(res, 200, { ok: true });
      }
      if (act === "save_grid") {
        if (!GRIDS.includes(b.key)) return json(res, 400, { error: "unknown grid" });
        await db`insert into al_mis_grid (key,grid,updated_by) values (${b.key}, ${JSON.stringify(b.grid || {})}::jsonb, ${who})
                 on conflict (key) do update set grid=excluded.grid, updated_at=now(), updated_by=excluded.updated_by`;
        return json(res, 200, { ok: true });
      }
      if (act === "import") {
        // replace the chosen sheets wholesale with the rows parsed from the workbook
        const out = {};
        const sheets = b.sheets || {};
        for (const s of Object.keys(sheets)) {
          if (!SHEETS.includes(s)) continue;
          const rows = (sheets[s] || []).map(r => clean(s, r));
          await db`delete from al_mis_rows where sheet=${s}`;
          // insert in chunks (one statement per chunk) to stay well inside the 10 s function limit
          for (let i = 0; i < rows.length; i += 200) {
            const chunk = rows.slice(i, i + 200).map((r, j) => ({ pos: i + j + 1, data: r }));
            await db`insert into al_mis_rows (sheet,pos,data,updated_by)
                     select ${s}, (x->>'pos')::int, x->'data', ${who} from jsonb_array_elements(${JSON.stringify(chunk)}::jsonb) x`;
          }
          out[s] = rows.length;
        }
        const grids = b.grids || {};
        for (const k of Object.keys(grids)) {
          if (!GRIDS.includes(k)) continue;
          await db`insert into al_mis_grid (key,grid,updated_by) values (${k}, ${JSON.stringify(grids[k] || {})}::jsonb, ${who})
                   on conflict (key) do update set grid=excluded.grid, updated_at=now(), updated_by=excluded.updated_by`;
          out["grid:" + k] = Object.keys((grids[k] || {}).cells || {}).length + " cells";
        }
        return json(res, 200, { ok: true, imported: out });
      }
      if (act === "scan") {
        // OCR a PO screenshot -> classified rows for a preview (nothing is written here)
        const rows = await scanExtract(b.image);
        const existing = await db`select id, data from al_mis_rows where sheet='po'`;
        const cls = classifyScan(rows, existing);
        const counts = { new: 0, update: 0, dup: 0 }; for (const r of cls) counts[r._status] = (counts[r._status] || 0) + 1;
        return json(res, 200, { ok: true, rows: cls, counts });
      }
      if (act === "scan_apply") {
        // write the confirmed scanned rows; re-match server-side so duplicates can never be inserted
        const rows = Array.isArray(b.rows) ? b.rows : [];
        const existing = await db`select id, data from al_mis_rows where sheet='po'`;
        const byKey = {}; for (const r of existing) { const d = r.data || {}; byKey[normKey(d.po_no) + "|" + normKey(d.material)] = { id: r.id, data: d }; }
        let mx = (await db`select coalesce(max(pos),0) as p from al_mis_rows where sheet='po'`)[0].p;
        let added = 0, updated = 0, skipped = 0;
        for (const raw of rows) {
          const r = normScanRow(raw);
          if (!(r.material || r.po_no)) { skipped++; continue; }
          const fields = clean("po", r);
          const k = normKey(r.po_no) + "|" + normKey(r.material);
          const ex = byKey[k];
          if (ex) {
            const d = { ...ex.data, ...fields };
            if (JSON.stringify(d) !== JSON.stringify(ex.data)) { await db`update al_mis_rows set data=${JSON.stringify(d)}::jsonb, updated_at=now(), updated_by=${who} where id=${ex.id}`; updated++; byKey[k] = { id: ex.id, data: d }; }
            else skipped++;
          } else {
            mx++;
            const ins = await db`insert into al_mis_rows (sheet,pos,data,updated_by) values ('po', ${mx}, ${JSON.stringify(fields)}::jsonb, ${who}) returning id`;
            byKey[k] = { id: ins[0].id, data: fields }; added++;
          }
        }
        return json(res, 200, { ok: true, added, updated, skipped });
      }
      return json(res, 400, { error: "unknown action" });
    }
    return json(res, 405, { error: "method not allowed" });
  } catch (e) {
    return json(res, 500, { error: String(e && e.message || e) });
  }
}

// ======================= SAP feed (refresh_al_sales.ps1 -> POST ?fmt=sapsync) =======================
// Every A/R invoice line billed to ASHOK LEYLAND LIMITED (7206270) since `from`. Rows that came from the
// Excel import are history and are never touched; new invoices are added as source:'sap'. On later runs
// SAP facts (qty, date, PO no, vehicle, heat, make) are refreshed, and the vendor is re-derived from SAP's
// current ship-to so a ship-to corrected in SAP flows through; material / item / grade / remarks typed or
// corrected in the app are kept. A 'sap' row whose invoice disappeared (cancelled) is removed.
const STOP = new Set(["PVT", "PRIVATE", "LTD", "LIMITED", "THE", "P", "CO", "AND", "INDIA"]);
export const normV = s => String(s || "").toUpperCase().replace(/\(\s*\d{5,}\s*\)/g, " ").replace(/^U\d+\s*-\s*/, "")
  .replace(/[^A-Z0-9 ]+/g, " ").split(/\s+/).filter(w => w && !STOP.has(w)).join(" ");
const GRADE_MAP = { E250: "IS2062", E250BR: "IS2062", HSFQ550: "YS550", E550: "YS550", HSFQ450: "BSK46", E450: "BSK46", E350: "YS350", CR2: "CRD", CRD: "CRD" };
function makeOf(v) { const s = String(v || "").toUpperCase(); if (!s) return "";
  if (s.includes("NMDC")) return "NMDC"; if (s.includes("STEEL AUTHORITY") || s.includes("SAIL")) return "SAIL";
  if (s.includes("JSW")) return "JSW"; if (s.includes("ARCELOR") || s.includes("AMNS") || s.includes("AM/NS")) return "AMNS"; if (s.includes("TATA")) return "TATA";
  return s.split(/\s+/)[0]; }
// heat no as typed on the invoice line ("BATCH NO : D101210203,D101210204"), else the SAP batch coil no(s)
function heatOf(l) { const m = /BATCH\s*NO\.?\s*[:\-]?\s*([A-Z0-9 ,\/]+)/i.exec(l.freetxt || ""); const t = m ? m[1].replace(/\s+/g, "").replace(/,+$/, "") : "";
  return t || String(l.heat || "").replace(/\s+/g, ""); }
const toks = v => new Set(String(v || "").toUpperCase().replace(/\s+/g, "").split(/[,\/;]+/).filter(Boolean));
const sameSet = (a, b) => { const A = toks(a), B = toks(b); if (A.size !== B.size) return false; for (const x of A) if (!B.has(x)) return false; return true; };
// Field-by-field check of the Excel history against SAP (stored as al_mis_grid key 'sapcheck', shown on AL Tracker -> Excel vs SAP)
async function sapCheck(db, lines, from, disp, cancelledInv, vendorFor) {
  const S = {}, X = {};
  for (const l of lines) { const k = String(l.inv_no); const o = S[k] = S[k] || { qty: 0, date: String(l.inv_date || "").slice(0, 10), po: new Set(), mat: new Set(), veh: String(l.vehicle || "").replace(/\s+/g, "").toUpperCase(), heat: new Set(), ship: l.shipto, desc: [] };
    o.qty += Number(l.qty) || 0; if (l.po_no) o.po.add(String(l.po_no).trim()); const m = (/R\d{7}/i.exec(l.freetxt || "") || [])[0]; if (m) o.mat.add(m.toUpperCase());
    for (const h of toks(heatOf(l))) o.heat.add(h); o.desc.push(l.desc); }
  for (const r of disp) { const d = r.data; if (d.source === "sap" || !d.inv_no) continue; const k = String(d.inv_no).trim();
    const o = X[k] = X[k] || { qty: 0, date: String(d.inv_date || "").slice(0, 10), po: new Set(), mat: new Set(), veh: String(d.vehicle || "").replace(/\s+/g, "").toUpperCase(), heat: new Set(), vendor: d.vendor };
    o.qty += Number(d.qty) || 0; if (d.po_no) o.po.add(String(d.po_no).trim()); if (d.material) o.mat.add(String(d.material).toUpperCase().trim()); for (const h of toks(d.heat)) o.heat.add(h); }
  const rows = []; const j = s => [...s].join(", ");
  let lastX = ""; for (const k in X) if (X[k].date > lastX) lastX = X[k].date;
  for (const k in X) { const x = X[k], s = S[k];
    if (!s) { if (x.date >= from) rows.push({ inv_no: k, date: x.date, vendor: x.vendor, field: cancelledInv.has(k) ? "Cancelled in SAP" : "Invoice", excel: x.qty.toFixed(3) + " MT in Excel", sap: cancelledInv.has(k) ? "cancelled — not counted in the app" : "not found in SAP (wrong number?)" }); continue; }
    const add = (field, a, b) => rows.push({ inv_no: k, date: x.date || s.date, vendor: x.vendor, field, excel: a, sap: b });
    if (Math.abs(x.qty - s.qty) > 0.005) add("Qty (MT)", +x.qty.toFixed(3), +s.qty.toFixed(3));
    if (x.date !== s.date) add("Invoice date", x.date, s.date);
    if (x.po.size && j(x.po) !== j(s.po)) add("PO No.", j(x.po), j(s.po));
    if (x.mat.size && s.mat.size && j(x.mat) !== j(s.mat)) add("Material No.", j(x.mat), j(s.mat));
    if (x.veh && s.veh && x.veh !== s.veh) add("Vehicle No.", x.veh, s.veh);
    if (x.heat.size && s.heat.size && !sameSet(j(x.heat), j(s.heat))) add("Heat No.", j(x.heat), j(s.heat));
  }
  for (const k in S) if (!X[k] && S[k].date <= lastX && S[k].date >= from) rows.push({ inv_no: k, date: S[k].date, vendor: S[k].ship, field: "Invoice", excel: "missing in Excel", sap: S[k].qty.toFixed(3) + " MT · " + S[k].desc.join(" / ") });
  // Vendor vs SAP ship-to: flag any dispatch row whose stored vendor matches neither the
  // ship-to party nor the master name it resolves to (a wrong hand-typed/stale vendor SAP can't fix).
  if (typeof vendorFor === "function") {
    const shipByInv = {}; for (const l of lines) if (l.inv_no != null) shipByInv[String(l.inv_no).trim()] = l.shipto;
    const flagged = new Set();
    for (const r of disp) {
      const d = r.data || {}; const inv = String(d.inv_no || "").trim();
      if (!inv || flagged.has(inv)) continue;
      const ship = shipByInv[inv]; if (!ship) continue;              // only invoices that exist in SAP
      if (String(d.inv_date || "") < from) continue;                 // same window as the rest of the check
      const stored = d.vendor; if (!stored) continue;
      const ks = normV(stored), kr = normV(vendorFor(ship)), kp = normV(ship);
      if (ks && ks !== kr && ks !== kp) {
        flagged.add(inv);
        rows.push({ inv_no: inv, date: d.inv_date || "", vendor: stored, field: "Vendor",
          excel: stored + " (in app)", sap: vendorFor(ship) + "  — ship-to: " + ship });
      }
    }
  }
  rows.sort((a, b) => (a.date || "").localeCompare(b.date || "") || a.inv_no.localeCompare(b.inv_no));
  const sum = {}; for (const r of rows) sum[r.field] = (sum[r.field] || 0) + 1;
  const res = { at: new Date().toISOString(), from, excel_invoices: Object.keys(X).length, sap_invoices: Object.keys(S).length, summary: sum, rows };
  await db`insert into al_mis_grid (key,grid,updated_by) values ('sapcheck', ${JSON.stringify(res)}::jsonb, 'sap')
           on conflict (key) do update set grid=excluded.grid, updated_at=now(), updated_by='sap'`;
  return { differences: rows.length, ...sum };
}
export async function sapSync(db, body) {
  const lines = Array.isArray(body.lines) ? body.lines : [];
  const from = String(body.from || "2026-04-01").slice(0, 10);
  if (Array.isArray(body.cancelled)) {
    const inv = [...new Set(body.cancelled.map(x => String(x).trim()).filter(Boolean))];
    await db`insert into al_mis_grid (key,grid,updated_by) values ('sapcancelled', ${JSON.stringify({ at: new Date().toISOString(), inv })}::jsonb, 'sap')
             on conflict (key) do update set grid=excluded.grid, updated_at=now(), updated_by='sap'`;
  }
  if (Array.isArray(body.monthly)) {
    // SAP month-wise AL sales (MT) back to FY 25-26 — feeds the Pricing tab's previous-year row
    const m = {}; for (const x of body.monthly) { const ym = String(x.ym || "").slice(0, 7); if (/^\d{4}-\d{2}$/.test(ym)) m[ym] = Math.round((Number(x.qty) || 0) * 1000) / 1000; }
    await db`insert into al_mis_grid (key,grid,updated_by) values ('sapmonthly', ${JSON.stringify({ at: new Date().toISOString(), m })}::jsonb, 'sap')
             on conflict (key) do update set grid=excluded.grid, updated_at=now(), updated_by='sap'`;
  }
  if (!lines.length) return { ok: true, note: "no lines" };
  const all = await db`select id, sheet, data from al_mis_rows where sheet in ('dispatch','po','vendors')`;
  const disp = all.filter(r => r.sheet === "dispatch"), po = all.filter(r => r.sheet === "po").map(r => r.data), ven = all.filter(r => r.sheet === "vendors").map(r => r.data);
  const byKey = {}, histInv = {};
  for (const r of disp) { if (r.data.sap_key) byKey[r.data.sap_key] = r; else if (r.data.inv_no) (histInv[String(r.data.inv_no).trim()] = histInv[String(r.data.inv_no).trim()] || []).push(r.data); }
  // ---- ship-to -> vendor name: learn from the Excel history (same invoice in both), then master aliases / code / name
  const learned = {};
  for (const l of lines) { const h = histInv[String(l.inv_no)]; if (h && h[0].vendor) { const k = normV(l.shipto); (learned[k] = learned[k] || {})[h[0].vendor] = ((learned[k] || {})[h[0].vendor] || 0) + 1; } }
  const vendorFor = ship => {
    const k = normV(ship);
    for (const v of ven) for (const a of String(v.sap_names || "").split(/[,;\n]+/)) if (a.trim() && normV(a) === k) return v.name;
    // exact SAP vendor code in the ship-to wins over the fuzzy "learned from Excel" guess
    const code = (/\((\d{5,})\)/.exec(ship || "") || [])[1];
    if (code) { const v = ven.find(v => String(v.code || "").includes(code)); if (v) return v.name; }
    if (learned[k]) return Object.entries(learned[k]).sort((a, b) => b[1] - a[1])[0][0];
    const exact = ven.filter(v => normV(v.name) === k); if (exact.length === 1) return exact[0].name;
    const pre = ven.filter(v => { const n = normV(v.name); return n && (n.startsWith(k) || k.startsWith(n)); }); if (pre.length === 1) return pre[0].name;
    return String(ship || "").replace(/\(\s*\d{5,}\s*\)/, "").trim();
  };
  // ---- material -> AL item text / grade / PO date
  const poBy = {}; for (const p of po) poBy[String(p.material || "").toUpperCase() + "|" + String(p.po_no || "").trim()] = p;
  const lastBy = {}; for (const r of disp) if (r.data.material) lastBy[String(r.data.material).toUpperCase()] = r.data;
  const out = { added: 0, updated: 0, removed: 0, skipped_history: 0 };
  const seen = new Set();
  for (const l of lines) {
    const key = String(l.entry) + "-" + String(l.line); seen.add(key);
    const material = ((/R\d{7}/i.exec(l.freetxt || "") || [])[0] || "").toUpperCase();
    const poNo = String(l.po_no || "").trim();
    const p = poBy[material + "|" + poNo], last = lastBy[material];
    const g = String(l.grade || "").toUpperCase().replace(/\s+/g, "");
    const fact = { inv_no: String(l.inv_no), inv_date: String(l.inv_date || "").slice(0, 10), po_no: poNo, qty: Number(l.qty) || 0,
      vehicle: String(l.vehicle || "").replace(/\s+/g, "").toUpperCase(), heat: heatOf(l), make: makeOf(l.make),
      sap_desc: String(l.desc || ""), sap_shipto: String(l.shipto || "") };
    const ex = byKey[key];
    if (ex) {
      const d = { ...ex.data, ...fact };
      // Vendor follows SAP's current ship-to: if the party no longer matches, re-derive and overwrite
      // (so a ship-to corrected in SAP after the row was captured flows through). normV compare, so a
      // formatting-only difference does not churn the value. To remap a messy ship-to, add a SAP-name
      // alias in the Vendors master — the resolver respects it.
      const wantVendor = vendorFor(l.shipto);
      if (wantVendor && normV(d.vendor) !== normV(wantVendor)) d.vendor = wantVendor;
      for (const [k, v] of Object.entries({ vendor: vendorFor(l.shipto), material, item: (p && p.item) || (last && last.item) || l.desc, grade: (p && p.grade) || (last && last.grade) || GRADE_MAP[g] || g, po_date: p ? p.po_date : "" }))
        if (d[k] === undefined || d[k] === null || d[k] === "") d[k] = v;
      if (JSON.stringify(d) !== JSON.stringify(ex.data)) { await db`update al_mis_rows set data=${JSON.stringify(d)}::jsonb, updated_at=now(), updated_by='sap' where id=${ex.id}`; out.updated++; }
      continue;
    }
    if (histInv[fact.inv_no]) { out.skipped_history++; continue; }
    const d = { vendor: vendorFor(l.shipto), material, item: (p && p.item) || (last && last.item) || l.desc, po_date: p ? p.po_date : "",
      grade: (p && p.grade) || (last && last.grade) || GRADE_MAP[g] || g, ...fact, remarks: "", source: "sap", sap_key: key };
    await db`insert into al_mis_rows (sheet,pos,data,updated_by) values ('dispatch', 900000, ${JSON.stringify(d)}::jsonb, 'sap')`;
    out.added++;
  }
  for (const r of disp) if (r.data.source === "sap" && r.data.sap_key && !seen.has(r.data.sap_key) && String(r.data.inv_date || "") >= from) {
    await db`delete from al_mis_rows where id=${r.id}`; out.removed++; }
  // Excel-history rows are skipped above (never re-added from SAP), but their vendor should still match
  // SAP's ship-to for the same invoice. Correct only the vendor when the party differs (normV, no churn).
  const shipByInv = {}; for (const l of lines) if (l.inv_no != null) shipByInv[String(l.inv_no).trim()] = l.shipto;
  for (const r of disp) {
    const d = r.data || {}; if (d.source === "sap" || !d.inv_no) continue;
    const ship = shipByInv[String(d.inv_no).trim()]; if (!ship) continue;
    if (String(d.inv_date || "") < from) continue;
    const want = vendorFor(ship);
    if (want && d.vendor && normV(d.vendor) !== normV(want)) {
      const nd = { ...d, vendor: want };
      await db`update al_mis_rows set data=${JSON.stringify(nd)}::jsonb, updated_at=now(), updated_by='sap' where id=${r.id}`;
      r.data = nd; out.updated++;
    }
  }
  let check = null; try { check = await sapCheck(db, lines, from, disp, new Set((body.cancelled || []).map(x => String(x).trim())), vendorFor); } catch (e) { check = { error: String(e.message || e) }; }
  return { ok: true, lines: lines.length, ...out, check };
}
