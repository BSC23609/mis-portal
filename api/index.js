// NMDC backend for MIS portal — sync (Excel->Neon) + dispatch (read). Transporter/WATI/arrive disabled (routes removed; WATI env vars unset).
// original single-file build (dispatch, sync, tform, arrive) — build 2026-09-21g (consignment lines, Ref key, SO master)
// build 2026-11-12a — wheels WhatsApp body {{1}}=today date (waToday) + detailed WATI error (marker: BUILD-1112A)
// build 2026-11-13a — daily-stock WhatsApp body {{1}}=today date too (marker: BUILD-1113A)
// build 2026-11-14a — Updated Production Plan: planupdate endpoint + sig store + updated email/WA senders (marker: BUILD-1114A)
// build 2026-11-14b — Updated plan WhatsApp {{1}} now carries date + revision time IST (marker: BUILD-1114B)
// build 2026-11-14c — manual "Send Updated Plan now" test (plan_update_test) + settings button (marker: BUILD-1114C)
// build 2026-11-14d — "Send now" per report (send_now) -> WhatsApp to all ticked recipients, + recipients-table buttons (marker: BUILD-1114D)
// build 2026-11-14e — Send now sends BOTH email + WhatsApp, stamped current date&time (marker: BUILD-1114E)

// build 2026-12-01a — AL Sales MIS 3-graph Dashboard report: /al-mis.png, email+WhatsApp, settings column, tests (marker: ALMIS-1201A)
// lib/db.js
import { neon } from "@neondatabase/serverless";
import { loadAll as almisLoad, buildModel as almisModel, chartsSvg as almisSvg, ensureAlMis } from "./_almis.js";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
var sql = neon(process.env.DATABASE_URL);
var STATUSES = ["Under Loading", "Loaded", "In-Transit", "Arrived"];
function json(res, status, body) {
  res.setHeader("Cache-Control", "no-store");
  res.status(status).json(body);
}
var d = (v) => v ? String(v).slice(0, 10) : null;
function cors(req, res) {
  const norm2 = (u) => String(u || "").trim().toLowerCase().replace(/\/+$/, "");
  const allowed = (process.env.ALLOWED_ORIGINS || "").split(",").map(norm2).filter(Boolean);
  const origin = req.headers.origin;
  const ok = origin && (allowed.includes("*") || allowed.some((a) => a === norm2(origin) || a === norm2(origin).replace(/^https?:\/\//, "")));
  if (ok) {
    res.setHeader("Access-Control-Allow-Origin", origin);
    res.setHeader("Vary", "Origin");
    res.setHeader("Access-Control-Allow-Headers", "Content-Type, x-dash-pin");
    res.setHeader("Access-Control-Allow-Methods", "GET, POST, OPTIONS");
    res.setHeader("Access-Control-Max-Age", "86400");
  }
  if (req.method === "OPTIONS") {
    res.status(204).end();
    return true;
  }
  return false;
}

// api/dispatch.js
var lastSyncAt = 0;
async function handler(req, res) {
  if (cors(req, res)) return;
  // Optional live pull: ?sync=1 runs the Excel->Neon import first (rate-limited to
  // once per 20s so a refresh-spam can't hammer Graph). Uses the server-side secret;
  // the browser never sees it.
  const wantSync = /[?&]sync=1/.test(req.url || "");
  if (wantSync && process.env.CRON_SECRET && (Date.now() - lastSyncAt > 20000)) {
    lastSyncAt = Date.now();
    try {
      const base = (process.env.PUBLIC_URL || `https://${req.headers.host}`).replace(/\/$/, "");
      await fetch(base + "/api/sync", { headers: { authorization: "Bearer " + process.env.CRON_SECRET } });
    } catch (e) { /* if sync fails, still return whatever Neon has */ }
  }
  try {
    const c = await sql`select * from coils where coalesce(remarks,'') not ilike '%cancelled%' order by excel_row nulls last, created_at`;
    const rows = c.map((r) => ({
      "Entry Date": r.entry_date,
      "NMDC SO No": r.so_no,
      "NMDC Invoice / DO No": r.do_no,
      "Ref": r.coil_no,
      "No of Coils": r.n_coils ?? "",
      "Form": r.form,
      "Grade": r.grade,
      "Thk (mm)": r.thk == null ? "" : Number(r.thk),
      "Width (mm)": r.width ?? "",
      "Length (mm)": r.length ?? "",
      "Weight (MT)": r.weight == null ? "" : Number(r.weight),
      "Status": r.status,
      "Vehicle No": r.vehicle_no || "",
      "Transporter Name": r.transporter_name || "",
      "Transporter Mobile": r.transporter_mobile || "",
      "LR No": r.lr_no || "",
      "Dispatch Date (ex NMDC)": r.dispatch_date,
      "Expected Arrival": r.expected_arrival,
      "Actual Arrival": r.actual_arrival,
      "Receiving Unit": r.destination || "",
      "Remarks": r.remarks || "",
      "Entered By": r.entered_by || "BSC"
    }));
    const sos = (await sql`select so_no, so_date, description, ordered_mt, ordered_coils, remarks from sos order by so_no`).map((x) => ({ so_no: x.so_no, so_date: x.so_date, description: x.description || "", ordered_mt: x.ordered_mt == null ? null : Number(x.ordered_mt), ordered_coils: x.ordered_coils, remarks: x.remarks || "" }));
    json(res, 200, { rows, sos, fetchedAt: (/* @__PURE__ */ new Date()).toISOString() });
  } catch (e) {
    json(res, 502, { error: e.message });
  }
}

// api/sync.js
import crypto from "node:crypto";

// lib/graph.js
var G = "https://graph.microsoft.com/v1.0";
var tok = { v: null, exp: 0 };
var itemRef = null;
var layout = null;
async function token() {
  if (tok.v && Date.now() < tok.exp - 6e4) return tok.v;
  const body = new URLSearchParams({
    client_id: process.env.CLIENT_ID,
    client_secret: process.env.CLIENT_SECRET,
    scope: "https://graph.microsoft.com/.default",
    grant_type: "client_credentials"
  });
  const r = await fetch(
    `https://login.microsoftonline.com/${process.env.TENANT_ID}/oauth2/v2.0/token`,
    { method: "POST", headers: { "Content-Type": "application/x-www-form-urlencoded" }, body }
  );
  const j = await r.json();
  if (!r.ok) throw new Error("Token error: " + (j.error_description || r.status));
  tok = { v: j.access_token, exp: Date.now() + j.expires_in * 1e3 };
  return j.access_token;
}
async function graph(path, t, opts = {}) {
  const r = await fetch(G + path, {
    method: opts.method || "GET",
    body: opts.body,
    headers: { Authorization: "Bearer " + t, "Cache-Control": "no-cache", "Content-Type": "application/json", ...opts.headers || {} }
  });
  if (!r.ok) throw new Error(`Graph ${r.status} ${path.slice(0, 80)}: ${(await r.text()).slice(0, 300)}`);
  return r.status === 204 ? null : r.json();
}
var shareId = (u) => "u!" + Buffer.from(u).toString("base64").replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
var TABLE = () => encodeURIComponent(process.env.TABLE_NAME || "tbl_Dispatch");
async function workbook(t) {
  if (!itemRef) {
    let it;
    if (process.env.DRIVE_USER && process.env.FILE_PATH) {
      const p = process.env.FILE_PATH.replace(/^\/+/, "").split("/").map(encodeURIComponent).join("/");
      it = await graph(`/users/${encodeURIComponent(process.env.DRIVE_USER)}/drive/root:/${p}:?$select=id,parentReference`, t);
    } else {
      it = await graph(`/shares/${shareId(process.env.SHARE_LINK)}/driveItem?$select=id,parentReference`, t);
    }
    itemRef = { driveId: it.parentReference.driveId, itemId: it.id };
  }
  return `/drives/${itemRef.driveId}/items/${itemRef.itemId}/workbook`;
}
async function withSession(persist, fn) {
  const t = await token();
  const wb = await workbook(t);
  const s2 = await graph(wb + "/createSession", t, { method: "POST", body: JSON.stringify({ persistChanges: persist }) });
  const h = { "workbook-session-id": s2.id };
  try {
    return await fn({ t, wb, h, get: (p) => graph(wb + p, t, { headers: h }), patch: (p, body) => graph(wb + p, t, { method: "PATCH", headers: h, body: JSON.stringify(body) }) });
  } finally {
    graph(wb + "/closeSession", t, { method: "POST", headers: h }).catch(() => {
    });
  }
}
async function tableLayout(s2) {
  if (layout) return layout;
  const r = await s2.get(`/tables/${TABLE()}/range?$select=address`);
  const m = /^(.*)!\$?([A-Z]+)\$?(\d+):/.exec(r.address);
  layout = { sheet: m[1].replace(/^'|'$/g, ""), col: m[2], headerRow: parseInt(m[3], 10) };
  return layout;
}
async function readTable(s2) {
  const [hdr, body] = await Promise.all([s2.get(`/tables/${TABLE()}/headerRowRange?$select=values`), s2.get(`/tables/${TABLE()}/rows?$select=values`)]);
  const headers = hdr.values[0].map((h) => String(h).trim());
  return { headers, rows: body.value.map((x, i) => ({ i, raw: x.values[0], obj: Object.fromEntries(headers.map((h, k) => [h, x.values[0][k]])) })) };
}
var colLetter = (n2) => {
  let s2 = "";
  n2 += 1;
  while (n2 > 0) {
    const m = (n2 - 1) % 26;
    s2 = String.fromCharCode(65 + m) + s2;
    n2 = Math.floor((n2 - 1) / 26);
  }
  return s2;
};
var serial = (iso) => iso ? Math.round(Date.parse(String(iso).slice(0, 10) + "T00:00:00Z") / 864e5 + 25569) : "";
var fromSerial = (v) => typeof v === "number" && v > 2e4 ? new Date(Math.round((v - 25569) * 864e5)).toISOString().slice(0, 10) : typeof v === "string" && /^\d{4}-\d{2}-\d{2}/.test(v) ? v.slice(0, 10) : null;

// lib/wati.js
function watiBase(){ return process.env.WATI_API_URL || process.env.WATI_ENDPOINT || process.env.WATI_BASE_URL || ""; }
function watiKey(){ return (process.env.WATI_API_KEY || process.env.WATI_ACCESS_TOKEN || process.env.WATI_TOKEN || "").replace(/^Bearer\s+/i, ""); }
// ---- Job Work Stock Statement DAILY AUTO-SEND pause (per user request, 25 Dec 2026) ----
// The Wheels India Job Work Stock Statement figures differ from physical stock, so the daily
// automatic sends are held until the user says to resume. This stops ONLY the Job Work Stock
// report (morning 10:00 amJw* + evening 6:30 jwSend* + legacy cron trigger), on both email and
// WhatsApp. Daily Stock, Daily Production, Production Plan, Management and Ashok Leyland are
// unaffected, and the manual "Send now"/test buttons still work so it can be sent by hand.
// TO RESUME: set this to false and redeploy.
const JW_STOCK_AUTOSEND_OFF = true;

// ---- Daily Stock (company-wide) DAILY AUTO-SEND pause (per user request, 26 Dec 2026) ----
// Holds the morning 10:00 Daily Stock email + WhatsApp (amDsEmail/amDsWa) until the user says to
// resume. Other reports and the manual "Send now" are unaffected. TO PAUSE AGAIN: set this to true and redeploy.
const DAILY_STOCK_AUTOSEND_OFF = false;

// Global send kill switch (checkbox on the Send Log page). Cached ~8s so a blast of
// sends doesn't hammer the DB; the toggle handler busts the cache for instant effect.
let _pauseCache = { v:false, t:0 };
async function isSendPaused(){
  if (Date.now() - _pauseCache.t < 8000) return _pauseCache.v;
  try { const r = await sql`select send_paused from wheels_settings where id=1`; _pauseCache.v = !!(r[0] && r[0].send_paused); }
  catch(e){ /* keep last known value on a read error */ }
  _pauseCache.t = Date.now();
  return _pauseCache.v;
}
async function send(mobile, template, parameters) {
  if (await isSendPaused()) { const e = new Error("blocked: sending is paused (global stop is ON)"); e.noRetry = true; e.paused = true; throw e; }
  const base = watiBase(), key = watiKey();
  if (!base || !key) return { skipped: "WATI not configured" };
  const num = String(mobile).replace(/\D/g, "").replace(/^0+/, "");
  const wa = num.length === 10 ? "91" + num : num;
  const r = await fetch(`${base.replace(/\/$/, "")}/api/v1/sendTemplateMessage?whatsappNumber=${wa}`, {
    method: "POST",
    headers: { Authorization: "Bearer " + key, "Content-Type": "application/json" },
    body: JSON.stringify({ template_name: template, broadcast_name: "MIS_" + template, parameters })
  });
  const j = await r.json().catch(() => ({}));
  if (!r.ok || j.result === false) {
    const detail = j.info || j.message || (j.errors && (j.errors.error || JSON.stringify(j.errors)))
      || (Object.keys(j).length ? JSON.stringify(j).slice(0, 300) : ("HTTP " + r.status));
    throw new Error("WATI: " + detail);
  }
  // WATI accepts the request (result:true) even for numbers not on WhatsApp; it flags those with
  // validWhatsAppNumber:false. Treat that as a real failure so the Send Log doesn't show a false "ok".
  if (j.validWhatsAppNumber === false) { const e = new Error("not a valid WhatsApp number"); e.noRetry = true; throw e; }
  return { ok: true };
}
var sendDispatchLink = ({ mobile, name, coils, doNo, link }) => send(mobile, process.env.WATI_TEMPLATE || "nmdc_dispatch_link", [{ name: "name", value: name || "Partner" }, { name: "coils", value: String(coils) }, { name: "do_no", value: doNo || "-" }, { name: "link", value: link }]);
var sendTransporterLink = ({ mobile, name, link }) => send(mobile, process.env.WATI_TEMPLATE_TRANSPORTER || "nmdc_transporter_link", [{ name: "name", value: name || "Partner" }, { name: "link", value: link }]);

// api/sync.js
var OWN = ["Entry Date", "NMDC SO No", "NMDC Invoice / DO No", "No of Coils", "Form", "Grade", "Thk (mm)", "Width (mm)", "Length (mm)", "Weight (MT)", "Receiving Unit", "Transporter Name", "Transporter Mobile", "Remarks"];
var MIRROR = ["Status", "Vehicle No", "LR No", "Dispatch Date (ex NMDC)", "Expected Arrival", "Actual Arrival"];
var PRESENT = ["Entry Date", "NMDC SO No", "NMDC Invoice / DO No", "No of Coils", "Thk (mm)", "Weight (MT)", "Status", "Vehicle No"];
var s = (v) => v == null ? "" : String(v).trim();
var n = (v) => typeof v === "number" ? v : v === "" || v == null ? null : isNaN(Number(v)) ? null : Number(v);
var norm = (o) => {
  if (!("Receiving Unit" in o) && "Destination" in o) o["Receiving Unit"] = o["Destination"];
  return o;
};
var sha = (o, keys) => crypto.createHash("sha1").update(keys.map((k) => s(o[k])).join("|")).digest("hex");
var formOf = (v) => /^ctl/i.test(s(v)) ? "CTL" : s(v) ? "Coil" : "";
var statusOf = (v, o) => STATUSES.includes(s(v)) ? s(v) : s(o["Actual Arrival"]) ? "Arrived" : s(o["Vehicle No"]) && s(o["Dispatch Date (ex NMDC)"]) ? "In-Transit" : "Under Loading";
async function handler2(req, res) {
  const auth = req.headers.authorization || "";
  if (!process.env.CRON_SECRET) return json(res, 503, { error: "CRON_SECRET not set" });
  const key = decodeURIComponent((/[?&]key=([^&]*)/.exec(req.url || "") || [])[1] || req.query && req.query.key || "");
  if (auth !== "Bearer " + process.env.CRON_SECRET && key !== process.env.CRON_SECRET) return json(res, 401, { error: "unauthorized" });
  const out = { sos: 0, transporters: 0, imported: 0, updated: 0, adopted: 0, dispatches: 0, notified: 0, mirrored: 0, appended: 0, errors: [] };
  const base = (process.env.PUBLIC_URL || `https://${req.headers.host}`).replace(/\/$/, "");
  try {
    await withSession(true, async (sess) => {
      try {
        const tr = await sess.get(`/tables/tbl_Transporters/rows?$select=values`);
        for (const [i, row] of tr.value.entries()) {
          const [name, mobile, link, sent, active] = row.values[0].map((v) => s(v));
          const mob = mobile.replace(/\D/g, "");
          if (!name) continue;
          let t = (await sql`select * from transporters where lower(name)=lower(${name}) or (mobile<>'' and mobile=${mob}) order by id limit 1`)[0];
          const isActive = active.toLowerCase() !== "no";
          if (!t) {
            const token2 = crypto.randomBytes(9).toString("base64url");
            t = (await sql`insert into transporters (name, mobile, token, active, excel_row) values (${name}, ${mob || "x-" + token2}, ${token2}, ${isActive}, ${i}) returning *`)[0];
            out.transporters++;
          } else if (t.name !== name || t.active !== isActive || t.excel_row !== i || mob && t.mobile !== mob) {
            await sql`update transporters set name=${name}, active=${isActive}, excel_row=${i}, mobile=${mob || t.mobile} where id=${t.id}`;
            t = { ...t, name, active: isActive, mobile: mob || t.mobile };
          }
          const wantLink = `${base}/t/${t.token}`;
          let sentVal = sent;
          if (!t.link_sent_at && isActive && mob.length >= 10) {
            try {
              const r = await sendTransporterLink({ mobile: mob, name, link: wantLink });
              if (!r.skipped) {
                await sql`update transporters set link_sent_at=now(), notify_error=null where id=${t.id}`;
                sentVal = (/* @__PURE__ */ new Date()).toISOString().slice(0, 10);
                out.notified++;
              } else await sql`update transporters set notify_error=${r.skipped} where id=${t.id}`;
            } catch (e) {
              out.errors.push(e.message);
              await sql`update transporters set notify_error=${e.message} where id=${t.id}`;
            }
          }
          if (link !== wantLink || sentVal !== sent) await sess.patch(`/tables/tbl_Transporters/rows/itemAt(index=${i})`, { values: [[name, mobile, wantLink, sentVal, active || "Yes"]] });
        }
      } catch (e) {
        if (!/404|ItemNotFound/i.test(e.message)) throw e;
      }
      try {
        const so = await sess.get(`/tables/tbl_SO/rows?$select=values`);
        for (const [i, row] of so.value.entries()) {
          const [soNo, soDate, desc, mt, coils, rem] = row.values[0];
          if (!s(soNo)) continue;
          const r = await sql`insert into sos (so_no, so_date, description, ordered_mt, ordered_coils, remarks, excel_row) values (${s(soNo)}, ${fromSerial(soDate)}, ${s(desc)}, ${n(mt)}, ${n(coils)}, ${s(rem)}, ${i})
            on conflict (so_no) do update set so_date=excluded.so_date, description=excluded.description, ordered_mt=excluded.ordered_mt, ordered_coils=excluded.ordered_coils, remarks=excluded.remarks, excel_row=excluded.excel_row, updated_at=now()
            where (sos.so_date, sos.description, sos.ordered_mt, sos.ordered_coils, sos.remarks) is distinct from (excluded.so_date, excluded.description, excluded.ordered_mt, excluded.ordered_coils, excluded.remarks) returning so_no`;
          if (r.length) out.sos++;
        }
      } catch (e) {
        if (!/404|ItemNotFound/i.test(e.message)) throw e;
      }
      const tlist = await sql`select id, name, mobile from transporters`;
      const tByMobile = Object.fromEntries(tlist.filter((t) => /^\d{10,}$/.test(t.mobile)).map((t) => [t.mobile, t]));
      const tByName = Object.fromEntries(tlist.map((t) => [t.name.toLowerCase(), t]));
      const { headers, rows } = await readTable(sess);
      rows.forEach((r) => norm(r.obj));
      const hidx = Object.fromEntries(headers.map((h, i) => [h, i]));
      if (!("Receiving Unit" in hidx) && "Destination" in hidx) hidx["Receiving Unit"] = hidx["Destination"];
      for (const k of [...OWN, ...MIRROR, "Ref", "Entered By"]) if (!(k in hidx)) throw new Error(`Column "${k}" not found in ${TABLE()}`);
      const lay = await tableLayout(sess);
      const refCol = colLetter(hidx["Ref"]);
      const live = rows.filter((r) => PRESENT.some((k) => s(r.obj[k]) !== ""));
      const existing = Object.fromEntries((await sql`select coil_no, excel_hash, mirror_hash, excel_row, dispatch_id, status, source, updated_at, mirrored_at from coils`).map((c) => [c.coil_no, c]));
      let nextNo = Math.max(0, ...Object.keys(existing).map((k) => parseInt((/^D-(\d+)$/.exec(k) || [])[1] || "0", 10)), ...live.map((r) => parseInt((/^D-(\d+)$/.exec(s(r.obj["Ref"])) || [])[1] || "0", 10))) + 1;
      const fresh = [];
      for (const r of live) {
        const o = r.obj, sheetRow = lay.headerRow + 1 + r.i;
        let ref = s(o["Ref"]);
        if (!ref || !/^D-\d+$/.test(ref)) {
          ref = "D-" + String(nextNo++).padStart(4, "0");
          await sess.patch(`/worksheets('${encodeURIComponent(lay.sheet)}')/range(address='${refCol}${sheetRow}')`, { values: [[ref]], numberFormat: [["@"]] });
          o["Ref"] = ref;
        }
        const ex = existing[ref];
        if (ex && ex.source === "transporter") {
          if (ex.excel_row !== r.i) await sql`update coils set excel_row=${r.i} where coil_no=${ref}`;
          continue;
        }
        const h = sha(o, OWN), mh = sha(o, MIRROR);
        const own = {
          entry_date: fromSerial(o["Entry Date"]),
          so_no: s(o["NMDC SO No"]),
          do_no: s(o["NMDC Invoice / DO No"]),
          n_coils: n(o["No of Coils"]),
          form: formOf(o["Form"]),
          grade: s(o["Grade"]),
          thk: n(o["Thk (mm)"]),
          width: n(o["Width (mm)"]),
          length: n(o["Length (mm)"]),
          weight: n(o["Weight (MT)"]),
          destination: s(o["Receiving Unit"]),
          transporter_name: s(o["Transporter Name"]),
          transporter_mobile: s(o["Transporter Mobile"]).replace(/\D/g, ""),
          remarks: s(o["Remarks"])
        };
        if (!own.transporter_mobile && own.transporter_name && tByName[own.transporter_name.toLowerCase()]) {
          const m = tByName[own.transporter_name.toLowerCase()].mobile;
          if (/^\d{10,}$/.test(m)) own.transporter_mobile = m;
        }
        const tid = tByMobile[own.transporter_mobile]?.id ?? tByName[own.transporter_name.toLowerCase()]?.id ?? null;
        const mir = { status: statusOf(o["Status"], o), vehicle_no: s(o["Vehicle No"]).toUpperCase(), lr_no: s(o["LR No"]), dispatch_date: fromSerial(o["Dispatch Date (ex NMDC)"]), expected_arrival: fromSerial(o["Expected Arrival"]), actual_arrival: fromSerial(o["Actual Arrival"]) };
        if (!ex) {
          await sql`insert into coils (coil_no, entry_date, so_no, do_no, n_coils, form, grade, thk, width, length, weight, destination, transporter_name, transporter_mobile, remarks,
              status, vehicle_no, lr_no, dispatch_date, expected_arrival, actual_arrival, excel_row, excel_hash, mirror_hash, mirrored_at, source, transporter_id, entered_by)
            values (${ref}, ${own.entry_date}, ${own.so_no}, ${own.do_no}, ${own.n_coils}, ${own.form}, ${own.grade}, ${own.thk}, ${own.width}, ${own.length}, ${own.weight}, ${own.destination},
              ${own.transporter_name}, ${own.transporter_mobile}, ${own.remarks}, ${mir.status}, ${mir.vehicle_no}, ${mir.lr_no}, ${mir.dispatch_date}, ${mir.expected_arrival}, ${mir.actual_arrival},
              ${r.i}, ${h}, ${mh}, now(), 'bsc', ${tid}, ${s(o["Entered By"]) || "BSC"})`;
          await sql`insert into events (coil_no, action, actor, detail) values (${ref}, 'imported', 'sync', ${JSON.stringify({ row: r.i })})`;
          out.imported++;
          if (own.transporter_mobile) fresh.push({ ref, ...own });
          continue;
        }
        if (ex.excel_hash !== h || ex.excel_row !== r.i) {
          await sql`update coils set entry_date=${own.entry_date}, so_no=${own.so_no}, do_no=${own.do_no}, n_coils=${own.n_coils}, form=${own.form}, grade=${own.grade}, thk=${own.thk}, width=${own.width}, length=${own.length},
              weight=${own.weight}, destination=${own.destination}, transporter_name=${own.transporter_name}, transporter_mobile=${own.transporter_mobile}, remarks=${own.remarks},
              excel_row=${r.i}, excel_hash=${h}, transporter_id=${tid} where coil_no=${ref}`;
          if (ex.excel_hash !== h) out.updated++;
          if (!ex.dispatch_id && own.transporter_mobile) fresh.push({ ref, ...own });
        }
        const neonNewer = ex.mirrored_at && ex.updated_at && new Date(ex.updated_at) > new Date(ex.mirrored_at);
        if (ex.mirror_hash !== mh && !neonNewer) {
          await sql`update coils set status=${mir.status}, vehicle_no=${mir.vehicle_no}, lr_no=${mir.lr_no}, dispatch_date=${mir.dispatch_date}, expected_arrival=${mir.expected_arrival}, actual_arrival=${mir.actual_arrival}, mirror_hash=${mh}, mirrored_at=now(), updated_at=now() where coil_no=${ref}`;
          await sql`insert into events (coil_no, action, actor, detail) values (${ref}, 'excel-edit', 'bsc', ${JSON.stringify(mir)})`;
          out.adopted++;
        }
      }
      const groups = {};
      for (const f of fresh) {
        const k = (f.do_no || f.so_no) + "|" + f.transporter_mobile;
        (groups[k] ||= []).push(f);
      }
      for (const k of Object.keys(groups)) {
        const g = groups[k], f = g[0], dn = f.do_no || f.so_no;
        let disp = (await sql`select * from dispatches where do_no=${dn} and transporter_mobile=${f.transporter_mobile} order by id desc limit 1`)[0];
        if (!disp) {
          disp = (await sql`insert into dispatches (token, do_no, transporter_name, transporter_mobile, transporter_id) values (${crypto.randomBytes(9).toString("base64url")}, ${dn}, ${f.transporter_name}, ${f.transporter_mobile}, ${tByMobile[f.transporter_mobile]?.id ?? null}) returning *`)[0];
          out.dispatches++;
        }
        await sql`update coils set dispatch_id=${disp.id} where coil_no = any(${g.map((x) => x.ref)})`;
        try {
          const count = (await sql`select coalesce(sum(coalesce(n_coils,1)),0)::int as c from coils where dispatch_id=${disp.id}`)[0].c;
          const standing = tByMobile[disp.transporter_mobile];
          const r = await sendDispatchLink({ mobile: disp.transporter_mobile, name: disp.transporter_name, coils: count, doNo: disp.do_no, link: `${base}/t/${standing ? standing.token : disp.token}` });
          await sql`update dispatches set notified_at=now(), notify_error=${r.skipped || null} where id=${disp.id}`;
          if (!r.skipped) out.notified++;
        } catch (e) {
          out.errors.push(e.message);
          await sql`update dispatches set notify_error=${e.message} where id=${disp.id}`;
        }
      }
      const fullRow = (c) => headers.map((h) => ({
        "Sl No": "",
        "Entry Date": serial(c.entry_date),
        "NMDC SO No": c.so_no || "",
        "NMDC Invoice / DO No": c.do_no || "",
        "No of Coils": c.n_coils ?? "",
        "Form": c.form || "",
        "Grade": c.grade || "",
        "Thk (mm)": c.thk ?? "",
        "Width (mm)": c.width ?? "",
        "Length (mm)": c.length ?? "",
        "Weight (MT)": c.weight ?? "",
        "Status": c.status,
        "Vehicle No": c.vehicle_no || "",
        "Transporter Name": c.transporter_name || "",
        "Transporter Mobile": c.transporter_mobile || "",
        "LR No": c.lr_no || "",
        "Dispatch Date (ex NMDC)": serial(c.dispatch_date),
        "Expected Arrival": serial(c.expected_arrival),
        "Actual Arrival": serial(c.actual_arrival),
        "Receiving Unit": c.destination || "",
        "Destination": c.destination || "",
        "Remarks": c.remarks || "",
        "Entered By": c.entered_by || c.transporter_name || "",
        "Ref": c.coil_no,
        "Last Updated": ""
      })[h] ?? "");
      const slFormula = (sheetRow) => `=IF(COUNTA(${colLetter(hidx["Entry Date"])}${sheetRow}:${colLetter(hidx["Entered By"])}${sheetRow})=0,"",ROW()-${lay.headerRow})`;
      const luFormula = (sheetRow) => `=IF(COUNTA(${colLetter(hidx["Entry Date"])}${sheetRow}:${colLetter(hidx["Entered By"])}${sheetRow})=0,"",NOW())`;
      const rowFmt = headers.map((h) => /Date|Arrival|Updated/.test(h) ? "dd-mmm-yy" : /Weight/.test(h) ? "#,##0.000" : /Mobile|SO No|Ref|Vehicle|LR|Invoice/.test(h) ? "@" : "General");
      const news = await sql`select * from coils where source='transporter' and excel_row is null order by created_at`;
      let nextRow = live.length;
      for (const c of news) {
        const rowIdx = nextRow++, sheetRow = lay.headerRow + 1 + rowIdx;
        if (rowIdx >= rows.length) {
          out.errors.push("tbl_Dispatch is full \u2014 extend the table");
          break;
        }
        const vals = fullRow(c);
        vals[hidx["Sl No"]] = slFormula(sheetRow);
        if ("Last Updated" in hidx) vals[hidx["Last Updated"]] = luFormula(sheetRow);
        await sess.patch(`/worksheets('${encodeURIComponent(lay.sheet)}')/range(address='${colLetter(0)}${sheetRow}:${colLetter(headers.length - 1)}${sheetRow}')`, { values: [vals], numberFormat: [rowFmt] });
        await sql`update coils set excel_row=${rowIdx}, mirrored_at=now() where coil_no=${c.coil_no}`;
        live.push({ i: rowIdx, obj: { Ref: c.coil_no } });
        out.appended++;
      }
      const dirty = await sql`select * from coils where excel_row is not null and (mirrored_at is null or updated_at > mirrored_at)`;
      const byRow = Object.fromEntries(live.map((r) => [r.i, r]));
      const firstCol = hidx["Status"], lastCol = hidx["Actual Arrival"];
      for (const c of dirty) {
        const r = byRow[c.excel_row];
        if (!r || s(r.obj["Ref"]) !== c.coil_no) {
          out.errors.push(`row moved for ${c.coil_no}`);
          continue;
        }
        const sheetRow = lay.headerRow + 1 + c.excel_row;
        if (c.source === "transporter") {
          const vals = fullRow(c);
          vals[hidx["Sl No"]] = slFormula(sheetRow);
          if ("Last Updated" in hidx) vals[hidx["Last Updated"]] = luFormula(sheetRow);
          await sess.patch(`/worksheets('${encodeURIComponent(lay.sheet)}')/range(address='${colLetter(0)}${sheetRow}:${colLetter(headers.length - 1)}${sheetRow}')`, { values: [vals] });
        } else {
          const map = {
            "Status": c.status,
            "Vehicle No": c.vehicle_no || "",
            "Transporter Name": c.transporter_name || "",
            "Transporter Mobile": c.transporter_mobile || "",
            "LR No": c.lr_no || "",
            "Dispatch Date (ex NMDC)": serial(c.dispatch_date),
            "Expected Arrival": serial(c.expected_arrival),
            "Actual Arrival": serial(c.actual_arrival)
          };
          const vals = headers.slice(firstCol, lastCol + 1).map((h) => h in map ? map[h] : r.obj[h] ?? "");
          const fmt = headers.slice(firstCol, lastCol + 1).map((h) => /Date|Arrival/.test(h) ? "dd-mmm-yy" : /Mobile|Vehicle|LR/.test(h) ? "@" : "General");
          await sess.patch(`/worksheets('${encodeURIComponent(lay.sheet)}')/range(address='${colLetter(firstCol)}${sheetRow}:${colLetter(lastCol)}${sheetRow}')`, { values: [vals], numberFormat: [fmt] });
        }
        const o2 = { ...r.obj, "Status": c.status, "Vehicle No": c.vehicle_no || "", "LR No": c.lr_no || "", "Dispatch Date (ex NMDC)": serial(c.dispatch_date), "Expected Arrival": serial(c.expected_arrival), "Actual Arrival": serial(c.actual_arrival) };
        await sql`update coils set mirrored_at=now(), mirror_hash=${sha(o2, MIRROR)} where coil_no=${c.coil_no}`;
        out.mirrored++;
      }
    });
    json(res, 200, { ok: true, ...out });
  } catch (e) {
    json(res, 500, { ok: false, ...out, error: e.message });
  }
}

// api/tform.js
import crypto2 from "node:crypto";
var VEH = /^[A-Z]{2}[ -]?\d{1,2}[ -]?[A-Z]{0,3}[ -]?\d{4}$/i;
var destCache = { at: 0, list: [] };
async function destinations() {
  if (Date.now() - destCache.at < 10 * 6e4 && destCache.list.length) return destCache.list;
  try {
    const list = await withSession(false, async (s2) => (await s2.get(`/worksheets('Lists')/range(address='C2:C31')?$select=values`)).values.flat().map((v) => String(v).trim()).filter(Boolean));
    destCache = { at: Date.now(), list };
  } catch {
  }
  return destCache.list;
}
var group = (lines) => {
  const g = {};
  for (const c of lines) (g[c.do_no || (c.so_no ? "SO " + c.so_no : "(no invoice yet)")] ||= []).push(c);
  return Object.entries(g).map(([do_no, coils]) => ({ do_no, coils }));
};
async function handler3(req, res) {
  const qtoken = decodeURIComponent((/[?&]token=([^&]*)/.exec(req.url || "") || [])[1] || req.query && req.query.token || "");
  const token2 = String((req.method === "GET" ? qtoken : req.body?.token) || "");
  if (!token2) return json(res, 400, { error: "token missing" });
  let tp = (await sql`select * from transporters where token=${token2} and active`)[0];
  let disp = null;
  if (!tp) {
    disp = (await sql`select * from dispatches where token=${token2}`)[0];
    if (!disp) return json(res, 404, { error: "This link is not valid. Please contact Bharat Steel." });
    if (disp.transporter_id) tp = (await sql`select * from transporters where id=${disp.transporter_id} and active`)[0] || null;
  }
  const name = tp?.name || disp?.transporter_name || "";
  const mobile = tp?.mobile || disp?.transporter_mobile || "";
  const actor = "transporter:" + mobile;
  const mine = () => tp ? sql`select coil_no as ref, do_no, so_no, n_coils, form, grade, thk, width, length, weight, destination, status, vehicle_no, lr_no, dispatch_date, expected_arrival, actual_arrival, source, entered_by
          from coils where (transporter_id=${tp.id} or (transporter_mobile<>'' and transporter_mobile=${tp.mobile})) and coalesce(remarks,'') not ilike '%cancelled%' order by created_at desc, coil_no` : sql`select coil_no as ref, do_no, so_no, n_coils, form, grade, thk, width, length, weight, destination, status, vehicle_no, lr_no, dispatch_date, expected_arrival, actual_arrival, source, entered_by
          from coils where dispatch_id=${disp.id} order by coil_no`;
  if (req.method === "GET") return json(res, 200, { mode: tp ? "transporter" : "dispatch", name, do_no: disp?.do_no || null, groups: group(await mine()), destinations: await destinations() });
  if (req.method !== "POST") return json(res, 405, { error: "method" });
  const b = req.body || {}, action = String(b.action || ""), today = (/* @__PURE__ */ new Date()).toISOString().slice(0, 10);
  if (action === "create") {
    if (!tp) return json(res, 403, { error: "This link cannot create new dispatches" });
    const doNo = String(b.do_no || "").trim(), soNo = String(b.so_no || "").trim(), dest = String(b.destination || "").trim();
    const veh = String(b.vehicle_no || "").toUpperCase().replace(/\s+/g, " ").trim(), lr = String(b.lr_no || "").trim();
    const dd = d(b.dispatch_date) || today, ea = d(b.expected_arrival);
    const lines = (Array.isArray(b.lines) ? b.lines : []).map((c) => ({
      n_coils: c.n_coils === "" || c.n_coils == null ? null : Number(c.n_coils),
      form: /^ctl/i.test(String(c.form || "")) ? "CTL" : "Coil",
      grade: String(c.grade || "").trim(),
      thk: Number(c.thk) || null,
      width: Number(c.width) || null,
      length: Number(c.length) || null,
      weight: Number(c.weight) || null
    }));
    if (!doNo && !soNo) return json(res, 400, { error: "Enter the NMDC invoice / DO number (or the SO number if the invoice is not issued yet)" });
    if (!dest) return json(res, 400, { error: "Select where the material is going" });
    if (!lines.length) return json(res, 400, { error: "Add at least one line" });
    if (lines.some((c) => !(c.thk > 0) || !(c.width > 0))) return json(res, 400, { error: "Enter thickness and width for every line" });
    if (lines.some((c) => c.form === "Coil" && !(c.n_coils > 0))) return json(res, 400, { error: "Enter the number of coils for each coil line" });
    if (veh && !VEH.test(veh)) return json(res, 400, { error: "Enter a valid vehicle number, e.g. TN 20 BX 7719" });
    if (veh && !ea) return json(res, 400, { error: "Enter the expected arrival date" });
    const status = veh ? "Loaded" : "Under Loading";
    const dn = doNo || soNo;
    let dsp = (await sql`select * from dispatches where do_no=${dn} and transporter_mobile=${tp.mobile} order by id desc limit 1`)[0];
    if (!dsp) dsp = (await sql`insert into dispatches (token, do_no, transporter_name, transporter_mobile, transporter_id, notified_at) values (${crypto2.randomBytes(9).toString("base64url")}, ${dn}, ${tp.name}, ${tp.mobile}, ${tp.id}, now()) returning *`)[0];
    const last = (await sql`select max(cast(substring(coil_no from 3) as integer)) as m from coils where coil_no ~ '^D-[0-9]+$'`)[0].m || 0;
    let no = last + 1;
    for (const c of lines) {
      const ref = "D-" + String(no++).padStart(4, "0");
      await sql`insert into coils (coil_no, entry_date, so_no, do_no, n_coils, form, grade, thk, width, length, weight, destination, transporter_name, transporter_mobile, transporter_id, status, vehicle_no, lr_no, dispatch_date, expected_arrival, dispatch_id, source, entered_by)
                values (${ref}, ${today}, ${soNo}, ${doNo}, ${c.n_coils}, ${c.form}, ${c.grade}, ${c.thk}, ${c.width}, ${c.length}, ${c.weight}, ${dest}, ${tp.name}, ${/^\d{10,}$/.test(tp.mobile) ? tp.mobile : ""}, ${tp.id}, ${status}, ${veh}, ${lr}, ${veh ? dd : null}, ${ea}, ${dsp.id}, 'transporter', ${tp.name})`;
      await sql`insert into events (coil_no, action, actor, detail) values (${ref}, 'created', ${actor}, ${JSON.stringify({ doNo, soNo, dest, veh, lr })})`;
    }
    return json(res, 200, { ok: true, groups: group(await mine()) });
  }
  const sel = Array.isArray(b.coils) ? b.coils.map(String) : [];
  if (!sel.length) return json(res, 400, { error: "Tick at least one line" });
  const own = tp ? await sql`select coil_no, status, source from coils where coil_no = any(${sel}) and (transporter_id=${tp.id} or (transporter_mobile<>'' and transporter_mobile=${tp.mobile}))` : await sql`select coil_no, status, source from coils where coil_no = any(${sel}) and dispatch_id=${disp.id}`;
  if (own.length !== sel.length) return json(res, 403, { error: "One of the lines is not on this link" });
  if (action === "load") {
    const veh = String(b.vehicle_no || "").toUpperCase().replace(/\s+/g, " ").trim(), lr = String(b.lr_no || "").trim();
    const dd = d(b.dispatch_date) || today, ea = d(b.expected_arrival);
    if (!VEH.test(veh)) return json(res, 400, { error: "Enter a valid vehicle number, e.g. TN 20 BX 7719" });
    if (!ea) return json(res, 400, { error: "Enter the expected arrival date" });
    await sql`update coils set vehicle_no=${veh}, lr_no=${lr}, dispatch_date=${dd}, expected_arrival=${ea}, status = case when status='Under Loading' then 'Loaded' else status end, updated_at=now() where coil_no = any(${sel}) and status <> 'Arrived'`;
    await sql`insert into events (coil_no, action, actor, detail) select unnest(${sel}::text[]), 'load', ${actor}, ${JSON.stringify({ veh, lr, dd, ea })}`;
  } else if (action === "gateout") {
    const blocked = own.filter((c) => c.status === "Under Loading");
    if (blocked.length) return json(res, 400, { error: "Enter truck details first for " + blocked.map((c) => c.coil_no).join(", ") });
    await sql`update coils set status='In-Transit', dispatch_date=coalesce(dispatch_date, ${today}), updated_at=now() where coil_no = any(${sel}) and status='Loaded'`;
    await sql`insert into events (coil_no, action, actor) select unnest(${sel}::text[]), 'gateout', ${actor}`;
  } else if (action === "delivered") {
    await sql`update coils set status='Arrived', actual_arrival=coalesce(actual_arrival, ${d(b.actual_arrival) || today}), updated_at=now() where coil_no = any(${sel}) and status in ('Loaded','In-Transit')`;
    await sql`insert into events (coil_no, action, actor) select unnest(${sel}::text[]), 'delivered', ${actor}`;
  } else if (action === "edit") {
    const editable = own.filter((c) => c.source === "transporter" && c.status !== "Arrived");
    if (editable.length !== own.length) return json(res, 403, { error: "Only your own undelivered entries can be edited" });
    const w = b.weight == null ? null : Number(b.weight), dest = b.destination == null ? null : String(b.destination).trim(), inv = b.do_no == null ? null : String(b.do_no).trim();
    await sql`update coils set weight=coalesce(${w}, weight), destination=coalesce(${dest}, destination), do_no=coalesce(${inv}, do_no), updated_at=now() where coil_no = any(${sel})`;
    await sql`insert into events (coil_no, action, actor, detail) select unnest(${sel}::text[]), 'edit', ${actor}, ${JSON.stringify({ w, dest })}`;
  } else return json(res, 400, { error: "unknown action" });
  json(res, 200, { ok: true, groups: group(await mine()) });
}

// api/arrive.js
async function handler4(req, res) {
  if (cors(req, res)) return;
  if (req.method !== "POST") return json(res, 405, { error: "method" });
  const b = req.body || {};
  if (!process.env.YARD_PIN) return json(res, 503, { error: "YARD_PIN not set" });
  if (String(b.pin || "") !== process.env.YARD_PIN) return json(res, 401, { error: "Wrong PIN" });
  const today = (/* @__PURE__ */ new Date()).toISOString().slice(0, 10);
  let rows;
  if (b.vehicle_no) rows = await sql`update coils set status='Arrived', actual_arrival=coalesce(actual_arrival, ${today}), updated_at=now()
                                       where upper(regexp_replace(vehicle_no,'\s','','g')) = upper(regexp_replace(${String(b.vehicle_no)},'\s','','g')) and status in ('Loaded','In-Transit') returning coil_no`;
  else if (Array.isArray(b.coils)) rows = await sql`update coils set status='Arrived', actual_arrival=coalesce(actual_arrival, ${today}), updated_at=now() where coil_no = any(${b.coils.map(String)}) and status in ('Loaded','In-Transit') returning coil_no`;
  else return json(res, 400, { error: "vehicle_no or coils required" });
  for (const r of rows) await sql`insert into events (coil_no, action, actor) values (${r.coil_no}, 'delivered', 'yard')`;
  json(res, 200, { ok: true, updated: rows.map((r) => r.coil_no) });
}


// wheels.js — settings + WIP exclusions for the Wheels India module (Neon-backed).
async function ensureWheelsTable(){
  await sql`create table if not exists wheels_settings (
    id int primary key default 1,
    mail_to text[] default '{}', mail_cc text[] default '{}',
    send_time text default '09:30', enabled boolean default true,
    wip text[] default '{}', mail_subject text default '', mail_body text default '', updated_at timestamptz default now()
  )`;
  await sql`insert into wheels_settings (id) values (1) on conflict (id) do nothing`;
  await sql`alter table wheels_settings add column if not exists mail_subject text default ''`;
  await sql`alter table wheels_settings add column if not exists mail_body text default ''`;
  await sql`alter table wheels_settings add column if not exists wa_to text[] default '{}'`;
  await sql`alter table wheels_settings add column if not exists wa_enabled boolean default true`;
  await sql`alter table wheels_settings add column if not exists prod_mail_to text[] default '{}'`;
  await sql`alter table wheels_settings add column if not exists prod_wa_to text[] default '{}'`;
  await sql`alter table wheels_settings add column if not exists prod_enabled boolean default true`;
  await sql`alter table wheels_settings add column if not exists prod_format text default 'image'`;
  await sql`alter table wheels_settings add column if not exists holidays text[] default '{}'`;
  // Management group (gets Wheels stock + production report + company-wide Daily Stock report)
  await sql`alter table wheels_settings add column if not exists mgmt_mail_to text[] default '{}'`;
  await sql`alter table wheels_settings add column if not exists mgmt_wa_to text[] default '{}'`;
  await sql`alter table wheels_settings add column if not exists mgmt_enabled boolean default true`;
  // Global kill switch: when true, the portal sends NOTHING (all WhatsApp + all portal email).
  await sql`alter table wheels_settings add column if not exists send_paused boolean default false`;
  await sql`create table if not exists wheels_send_log (
    id bigserial primary key,
    ts timestamptz default now(),
    run_date date default (now() at time zone 'Asia/Kolkata')::date,
    report text,
    channel text,
    status text,
    total int default 0,
    ok_count int default 0,
    fail_count int default 0,
    detail text default ''
  )`;
  // Unified recipient list (replaces the old client/management/production groups).
  // Each person independently subscribes to any of the 3 reports, per channel.
  await sql`create table if not exists wheels_recipients (
    id bigserial primary key,
    name text default '',
    grp text default '',
    email text default '',
    mobile text default '',
    jw_email boolean default false, jw_wa boolean default false,
    ds_email boolean default false, ds_wa boolean default false,
    dp_email boolean default false, dp_wa boolean default false,
    pp_email boolean default false, pp_wa boolean default false,
    jw_eve_email boolean default false, jw_eve_wa boolean default false,
    created_at timestamptz default now()
  )`;
  // Production Plan columns were added after the table shipped; migrate existing tables.
  await sql`alter table wheels_recipients add column if not exists pp_email boolean default false`;
  await sql`alter table wheels_recipients add column if not exists pp_wa boolean default false`;
  // Job Work Evening (6:30pm) columns — separate recipient list from the 10am Job Work send.
  await sql`alter table wheels_recipients add column if not exists jw_eve_email boolean default false`;
  await sql`alter table wheels_recipients add column if not exists jw_eve_wa boolean default false`;
  // Ashok Leyland daily stock report (10:20am) columns.
  await sql`alter table wheels_recipients add column if not exists al_email boolean default false`;
  await sql`alter table wheels_recipients add column if not exists al_wa boolean default false`;
  // AL Sales MIS (3-graph Dashboard report) columns.
  await sql`alter table wheels_recipients add column if not exists almis_email boolean default false`;
  await sql`alter table wheels_recipients add column if not exists almis_wa boolean default false`;
  // Short-lived cache of the rendered report PNGs, so WhatsApp/Meta fetches an already-built image
  // instead of waiting on a slow live render (which caused silently-dropped sends that still logged "ok").
  await sql`create table if not exists wheels_img_cache ( name text primary key, png_b64 text, ts timestamptz default now() )`;
  // signature of the production plan last sent today — drives the "Updated Production Plan" re-send
  await sql`create table if not exists wheels_plan_sig ( run_date date primary key, sig text, ts timestamptz default now() )`;
}
// All recipients as plain objects (for the settings UI, the scripts, and the WhatsApp routes).
async function wheelsRecipients(){
  try { return (await sql`select id,name,grp,email,mobile,jw_email,jw_wa,ds_email,ds_wa,dp_email,dp_wa,pp_email,pp_wa,jw_eve_email,jw_eve_wa,al_email,al_wa,almis_email,almis_wa from wheels_recipients order by id`).map(r=>({...r})); }
  catch(e){ return []; }
}
// Distinct WhatsApp numbers of everyone subscribed to a report's WhatsApp channel. flag: 'jw_wa'|'ds_wa'|'dp_wa'
function recipientMobiles(recips, flag){
  const seen = new Set(), out = [];
  for (const r of recips) { if (r[flag] && String(r.mobile||"").trim()) { const m=String(r.mobile).trim(); if(!seen.has(m)){ seen.add(m); out.push(m); } } }
  return out;
}
// Distinct email addresses of everyone subscribed to a report's email channel. flag: 'jw_email'|'ds_email'|'dp_email'|'pp_email'
function recipientEmails(recips, flag){
  const seen = new Set(), out = [];
  for (const r of recips) { if (r[flag] && String(r.email||"").trim()) { const e=String(r.email).trim(); const k=e.toLowerCase(); if(!seen.has(k)){ seen.add(k); out.push(e); } } }
  return out;
}
// Report-image cache. renderAndCachePng() builds the PNG and stores it; cachedPng() serves the stored
// copy when it is fresh (default 5 min) and otherwise rebuilds. Priming the cache right before a
// WhatsApp send makes Meta's image fetch instant, so the message is never dropped for a slow render.
const PNG_BUILDERS = { stock: () => buildWheelsStockPng(), production: () => buildWheelsProdPng(), daily: () => buildDailyStockPng(), plan: () => buildWheelsPlanPng(), al: () => buildAlStockPng(), alstmt: () => buildAlStmtPng(), almis: () => buildAlMisPng() };
async function renderAndCachePng(name){
  const png = await PNG_BUILDERS[name]();
  const b64 = png.toString("base64");
  try { await sql`insert into wheels_img_cache (name, png_b64, ts) values (${name}, ${b64}, now())
                  on conflict (name) do update set png_b64=excluded.png_b64, ts=now()`; } catch(e){}
  return png;
}
async function cachedPng(name, maxAgeSec){
  try {
    const r = await sql`select png_b64, extract(epoch from (now()-ts)) as age from wheels_img_cache where name=${name}`;
    if (r[0] && r[0].png_b64 && Number(r[0].age) < (maxAgeSec||300)) return Buffer.from(r[0].png_b64, "base64");
  } catch(e){}
  return await renderAndCachePng(name);
}
// Send a WhatsApp template with one automatic retry, so a transient WATI/network blip doesn't drop a recipient.
async function sendRetry(num, tmpl, params, tries){
  let last;
  for (let i = 0; i < (tries || 2); i++){
    try { return await send(num, tmpl, params); }
    catch(e){ last = e; if (e && e.noRetry) break; await new Promise(r => setTimeout(r, 1500)); }
  }
  throw last;
}
// Append one delivery-log row. Best-effort: never throws, so a logging failure can't break a send.
async function logSend(o){
  try{
    await sql`insert into wheels_send_log (report, channel, status, total, ok_count, fail_count, detail)
      values (${String(o.report||'').slice(0,40)}, ${String(o.channel||'').slice(0,20)}, ${String(o.status||'').slice(0,20)},
              ${Number(o.total||0)}, ${Number(o.ok||0)}, ${Number(o.fail||0)}, ${String(o.detail||'').slice(0,500)})`;
  }catch(e){ /* best-effort; logging must never break a send */ }
}
// Summarise a WATI per-number result array into a log row ({status, ok, fail, detail}).
// nameOf(number)->name is optional; when given, the Send Log shows names instead of raw numbers.
function waSummary(sent, nameOf){
  nameOf = nameOf || (x => x);
  const label = x => { const nm = nameOf(x.num); return (nm && nm !== x.num) ? nm : x.num; };
  const okc = sent.filter(x=>!x.error).length, failc = sent.length - okc;
  const status = failc===0 ? 'ok' : (okc ? 'partial' : 'fail');
  const detail = failc ? sent.filter(x=>x.error).map(x=>label(x)+' ('+x.num+'): '+x.error).join('; ')
                       : sent.length+' recipient(s): '+sent.map(label).join(', ');
  return { status, ok:okc, fail:failc, total:sent.length, detail };
}
// Build a number->name lookup from the recipients list (for Send Log details).
function nameByMobile(recips){
  const m = {};
  for (const r of recips) { const k = String(r.mobile||"").trim(); if (k && r.name) m[k] = r.name; }
  return n => m[String(n).trim()] || n;
}
// ===== Production Plan senders — shared by the POST triggers and the auto cron =====
// Idempotent per channel: true if a non-failed plan send for this channel is already logged today (IST).
async function planAlreadyDone(channel){
  try{
    const r = await sql`select 1 from wheels_send_log
      where report='plan' and channel=${channel}
        and run_date=(now() at time zone 'Asia/Kolkata')::date
        and status in ('ok','partial','skipped') limit 1`;
    return r.length>0;
  }catch(e){ return false; }
}
async function planSendEmail(req, once){
  if(await isSendPaused()){ await logSend({report:'plan',channel:'email',status:'skipped',detail:'global send pause is ON'}); return { skipped:'paused' }; }
  if(once && await planAlreadyDone('email')) return { skipped:'already sent today' };
  const recips = await wheelsRecipients();
  const to = recipientEmails(recips, "pp_email");
  if(!to.length){ await logSend({report:'plan',channel:'email',status:'skipped',detail:'no recipients ticked for Production Plan email'}); return { skipped:'no email recipients' }; }
  const html = await buildWheelsPlanHtml();
  try{
    await sendWheelsMail(to, [], html, "Wheels India — Production Plan — "+new Date().toLocaleDateString("en-IN"), null);
    await logSend({report:'plan',channel:'email',status:'ok',total:to.length,ok:to.length,fail:0,detail:to.length+' recipient(s): '+to.join(', ')});
    return { ok:true, sent_to:to };
  }catch(e){
    await logSend({report:'plan',channel:'email',status:'fail',total:to.length,ok:0,fail:to.length,detail:String(e.message||e)});
    return { error:String(e.message||e) };
  }
}
async function planSendWhatsapp(req, once){
  if(await isSendPaused()){ await logSend({report:'plan',channel:'whatsapp',status:'skipped',detail:'global send pause is ON'}); return { skipped:'paused' }; }
  if(once && await planAlreadyDone('whatsapp')) return { skipped:'already sent today' };
  const tmpl = process.env.WHEELS_WA_PLAN_TEMPLATE;
  if(!tmpl){ await logSend({report:'plan',channel:'whatsapp',status:'skipped',detail:'WHEELS_WA_PLAN_TEMPLATE not set'}); return { skipped:'WHEELS_WA_PLAN_TEMPLATE not set' }; }
  const recips = await wheelsRecipients();
  const nums = recipientMobiles(recips, "pp_wa");
  if(!nums.length){ await logSend({report:'plan',channel:'whatsapp',status:'skipped',detail:'no recipients ticked for Production Plan WhatsApp'}); return { skipped:'no whatsapp recipients' }; }
  const base = (process.env.PUBLIC_URL || `https://${req.headers.host}`).replace(/\/$/, "");
  const url = base + "/wheels-plan.png?d=" + imgStamp();
  await renderAndCachePng("plan").catch(()=>{});
  const M = await planModel();
  const params = [{ name:"report", value:url }, { name:"1", value:M.planDate }]; // header image + body {{1}} = processing (next) date
  const sent = [];
  for(const num of nums){ try{ const r = await sendRetry(num, tmpl, params); sent.push({ num, ...(r||{ok:true}) }); }catch(e){ sent.push({ num, error:String(e.message||e) }); } }
  await logSend({ report:'plan', channel:'whatsapp', ...waSummary(sent, nameByMobile(recips)) });
  return { ok:true, url, template:tmpl, sent };
}
// ===== "Updated Production Plan" — fires when today's cutting program changes after the morning send =====
// Stable signature of today's plan rows (the cutting programs for today). Any add/edit/remove changes it.
function planSignature(M){
  return (M.plan||[])
    .map(r=>[r.coilNo||"", r.coilItem||"", r.out||"", String(r.oqty||""), String(r.thk||""), String(r.w||""), String(r.len||""), String(r.pcs||"")].join("|"))
    .sort()
    .join("\n");
}
async function getPlanSig(){
  try{ const r=await sql`select sig from wheels_plan_sig where run_date=(now() at time zone 'Asia/Kolkata')::date`; return r[0]?r[0].sig:null; }catch(e){ return null; }
}
async function setPlanSig(sig){
  try{ await sql`insert into wheels_plan_sig (run_date, sig, ts) values ((now() at time zone 'Asia/Kolkata')::date, ${sig}, now())
                 on conflict (run_date) do update set sig=excluded.sig, ts=now()`; }catch(e){}
}
async function planSendUpdatedEmail(req, M){
  const recips = await wheelsRecipients();
  const to = recipientEmails(recips, "pp_email");
  if(!to.length){ await logSend({report:'plan_update',channel:'email',status:'skipped',detail:'no recipients ticked for Production Plan email'}); return { skipped:'no email recipients' }; }
  const html = await buildWheelsPlanHtml(M, true);
  try{
    await sendWheelsMail(to, [], html, "Updated Wheels India Production Plan — "+new Date().toLocaleDateString("en-IN"), null);
    await logSend({report:'plan_update',channel:'email',status:'ok',total:to.length,ok:to.length,fail:0,detail:to.length+' recipient(s): '+to.join(', ')});
    return { ok:true, sent_to:to };
  }catch(e){
    await logSend({report:'plan_update',channel:'email',status:'fail',total:to.length,ok:0,fail:to.length,detail:String(e.message||e)});
    return { error:String(e.message||e) };
  }
}
async function planSendUpdatedWhatsapp(req, M){
  const tmpl = process.env.WHEELS_WA_UPDATED_PLAN_TEMPLATE;
  if(!tmpl){ await logSend({report:'plan_update',channel:'whatsapp',status:'skipped',detail:'WHEELS_WA_UPDATED_PLAN_TEMPLATE not set'}); return { skipped:'WHEELS_WA_UPDATED_PLAN_TEMPLATE not set' }; }
  const recips = await wheelsRecipients();
  const nums = recipientMobiles(recips, "pp_wa");
  if(!nums.length){ await logSend({report:'plan_update',channel:'whatsapp',status:'skipped',detail:'no recipients ticked for Production Plan WhatsApp'}); return { skipped:'no whatsapp recipients' }; }
  const base = (process.env.PUBLIC_URL || `https://${req.headers.host}`).replace(/\/$/, "");
  const url = base + "/wheels-plan.png?d=" + imgStamp();
  await renderAndCachePng("plan").catch(()=>{});
  // {{1}} = today's date + the revision time (IST), so multiple same-day updates are distinguishable
  const whenIST = new Date().toLocaleString("en-IN",{ timeZone:"Asia/Kolkata", day:"2-digit", month:"short", year:"numeric", hour:"2-digit", minute:"2-digit", hour12:true });
  const params = [{ name:"report", value:url }, { name:"1", value:whenIST }];
  const sent = [];
  for(const num of nums){ try{ const r = await sendRetry(num, tmpl, params); sent.push({ num, ...(r||{ok:true}) }); }catch(e){ sent.push({ num, error:String(e.message||e) }); } }
  await logSend({ report:'plan_update', channel:'whatsapp', ...waSummary(sent, nameByMobile(recips)) });
  return { ok:true, url, template:tmpl, sent };
}
// ===== Job Work Stock senders — the evening 6:30pm auto-send (combined Plan+Stock) =====
// Idempotent per channel: true if a non-failed Job Work Stock send for this channel is logged today (IST).
// The evening send tracks itself under 'wheels_stock_eve' so the 10am Job Work mail
// (logged as 'wheels_stock') never makes it think it already ran. Still idempotent:
// a second call after 18:30 finds today's 'wheels_stock_eve' row and skips.
async function jwAlreadyDone(channel){
  try{
    const r = await sql`select 1 from wheels_send_log
      where report='wheels_stock_eve' and channel=${channel}
        and run_date=(now() at time zone 'Asia/Kolkata')::date
        and status in ('ok','partial','skipped') limit 1`;
    return r.length>0;
  }catch(e){ return false; }
}
async function jwSendEmail(req, once){
  if(await isSendPaused()){ await logSend({report:'wheels_stock_eve',channel:'email',status:'skipped',detail:'global send pause is ON'}); return { skipped:'paused' }; }
  if(once && await jwAlreadyDone('email')) return { skipped:'already sent today' };
  if(JW_STOCK_AUTOSEND_OFF){ await logSend({report:'wheels_stock_eve',channel:'email',status:'skipped',detail:'Job Work Stock daily auto-send paused by request (report differs from physical stock) — manual Send now still works'}); return { skipped:'jw autosend off' }; }
  const base = (process.env.PUBLIC_URL || `https://${req.headers.host}`).replace(/\/$/, "");
  const stamp = new Date().toISOString().slice(0,10).replace(/-/g,"");
  let s2={}; try{ const r=await sql`select mail_cc, mail_body from wheels_settings where id=1`; s2=r[0]||{}; }catch(e){}
  const recips = await wheelsRecipients();
  const to = recipientEmails(recips, "jw_eve_email");   // evening email recipients, marked on the app (Job Work Evening)
  if(!to.length){ await logSend({report:'wheels_stock_eve',channel:'email',status:'skipped',detail:'no email recipients saved'}); return { skipped:'no email recipients' }; }
  try{
    const { html, rows:wrows } = await renderWheelsHtml(base, new Set(), s2.mail_body||"");
    let attach=null; try{ attach={ name:"WheelsIndia_Stock_"+stamp+".xlsx", b64: await buildWheelsXlsx(wrows) }; }catch(e){}
    await sendWheelsMail(to, (s2.mail_cc||[]), html, "Wheels India Job Work Stock Statement — "+new Date().toLocaleDateString("en-IN"), attach);
    await logSend({report:'wheels_stock_eve',channel:'email',status:'ok',total:to.length,ok:to.length,fail:0,detail:'Evening 6:30pm: '+to.length+' recipient(s): '+to.join(', ')});
    return { ok:true, sent_to:to };
  }catch(e){
    await logSend({report:'wheels_stock_eve',channel:'email',status:'fail',total:to.length,ok:0,fail:to.length,detail:String(e.message||e)});
    return { error:String(e.message||e) };
  }
}
async function jwSendWhatsapp(req, once){
  if(await isSendPaused()){ await logSend({report:'wheels_stock_eve',channel:'whatsapp',status:'skipped',detail:'global send pause is ON'}); return { skipped:'paused' }; }
  if(once && await jwAlreadyDone('whatsapp')) return { skipped:'already sent today' };
  if(JW_STOCK_AUTOSEND_OFF){ await logSend({report:'wheels_stock_eve',channel:'whatsapp',status:'skipped',detail:'Job Work Stock daily auto-send paused by request (report differs from physical stock) — manual Send now still works'}); return { skipped:'jw autosend off' }; }
  const tmpl = process.env.WHEELS_WA_TEMPLATE;
  if(!tmpl){ await logSend({report:'wheels_stock_eve',channel:'whatsapp',status:'skipped',detail:'WHEELS_WA_TEMPLATE not set'}); return { skipped:'WHEELS_WA_TEMPLATE not set' }; }
  const recips = await wheelsRecipients();
  const nums = recipientMobiles(recips, "jw_eve_wa");
  if(!nums.length){ await logSend({report:'wheels_stock_eve',channel:'whatsapp',status:'skipped',detail:'no recipients ticked for Job Work Evening WhatsApp'}); return { skipped:'no whatsapp recipients' }; }
  const base = (process.env.PUBLIC_URL || `https://${req.headers.host}`).replace(/\/$/, "");
  const img = base + "/wheels.png?d=" + imgStamp();             // combined Production Plan + Stock image
  await renderAndCachePng("stock").catch(()=>{});               // pre-build so Meta's image fetch is instant
  const sent=[];
  for(const num of nums){ try{ const r=await sendRetry(num,tmpl,[{name:"report",value:img},{name:"1",value:waToday()}]); sent.push({ num, ...(r||{ok:true}) }); }catch(e){ sent.push({ num, error:String(e.message||e) }); } }
  await logSend({ report:'wheels_stock_eve', channel:'whatsapp', ...waSummary(sent, nameByMobile(recips)) });
  return { ok:true, image:img, template:tmpl, sent };
}
// ===== Morning Job Work auto-send (10:00 IST) — Job Work Stock + Daily Stock + Production, each on
// email + WhatsApp, to the recipients configured for them. Mirrors the evening jw-cron pattern:
// idempotent per report+channel per IST day, so pinging repeatedly (or a retry window) is safe. Each
// sender reuses the exact same recipients/templates/renderers as the manual "Send now" and test sends. =====
async function amDone(report, channel){
  try{
    const r = await sql`select 1 from wheels_send_log
      where report=${report} and channel=${channel}
        and run_date=(now() at time zone 'Asia/Kolkata')::date
        and status in ('ok','partial','skipped') limit 1`;
    return r.length>0;
  }catch(e){ return false; }
}
async function amJwEmail(req){
  if(await isSendPaused()){ await logSend({report:'wheels_stock',channel:'email',status:'skipped',detail:'global send pause is ON'}); return {skipped:'paused'}; }
  if(await amDone('wheels_stock','email')) return {skipped:'already sent today'};
  if(JW_STOCK_AUTOSEND_OFF){ await logSend({report:'wheels_stock',channel:'email',status:'skipped',detail:'Job Work Stock daily auto-send paused by request (report differs from physical stock) — manual Send now still works'}); return {skipped:'jw autosend off'}; }
  const base=(process.env.PUBLIC_URL||`https://${req.headers.host}`).replace(/\/$/,"");
  const stamp=new Date().toISOString().slice(0,10).replace(/-/g,"");
  let s2={}; try{ const r=await sql`select mail_to, mail_cc, mail_body, mail_subject from wheels_settings where id=1`; s2=r[0]||{}; }catch(e){}
  const to=(s2.mail_to||[]);
  if(!to.length){ await logSend({report:'wheels_stock',channel:'email',status:'skipped',detail:'no email recipients saved'}); return {skipped:'no email recipients'}; }
  try{
    const { html, rows:wrows } = await renderWheelsHtml(base, new Set(), s2.mail_body||"");
    let attach=null; try{ attach={ name:"WheelsIndia_Stock_"+stamp+".xlsx", b64: await buildWheelsXlsx(wrows) }; }catch(e){}
    const subj = s2.mail_subject || ("BSC — Wheels India Job Work Stock Statement — "+new Date().toLocaleDateString("en-IN"));
    await sendWheelsMail(to, (s2.mail_cc||[]), html, subj, attach);
    await logSend({report:'wheels_stock',channel:'email',status:'ok',total:to.length,ok:to.length,fail:0,detail:'Morning 10am: '+to.length+' recipient(s): '+to.join(', ')});
    return { ok:true, sent_to:to };
  }catch(e){ await logSend({report:'wheels_stock',channel:'email',status:'fail',total:to.length,ok:0,fail:to.length,detail:String(e.message||e)}); return {error:String(e.message||e)}; }
}
async function amJwWa(req){
  if(await isSendPaused()){ await logSend({report:'wheels_stock',channel:'whatsapp',status:'skipped',detail:'global send pause is ON'}); return {skipped:'paused'}; }
  if(await amDone('wheels_stock','whatsapp')) return {skipped:'already sent today'};
  if(JW_STOCK_AUTOSEND_OFF){ await logSend({report:'wheels_stock',channel:'whatsapp',status:'skipped',detail:'Job Work Stock daily auto-send paused by request (report differs from physical stock) — manual Send now still works'}); return {skipped:'jw autosend off'}; }
  const tmpl=process.env.WHEELS_WA_TEMPLATE;
  if(!tmpl){ await logSend({report:'wheels_stock',channel:'whatsapp',status:'skipped',detail:'WHEELS_WA_TEMPLATE not set'}); return {skipped:'WHEELS_WA_TEMPLATE not set'}; }
  const recips=await wheelsRecipients();
  const nums=recipientMobiles(recips,"jw_wa");
  if(!nums.length){ await logSend({report:'wheels_stock',channel:'whatsapp',status:'skipped',detail:'no recipients ticked for Job Work Stock WhatsApp'}); return {skipped:'no whatsapp recipients'}; }
  const base=(process.env.PUBLIC_URL||`https://${req.headers.host}`).replace(/\/$/,"");
  const img=base+"/wheels.png?d="+imgStamp();
  await renderAndCachePng("stock").catch(()=>{});
  const sent=[];
  for(const num of nums){ try{ const r=await sendRetry(num,tmpl,[{name:"report",value:img},{name:"1",value:waToday()}]); sent.push({num,...(r||{ok:true})}); }catch(e){ sent.push({num,error:String(e.message||e)}); } }
  await logSend({ report:'wheels_stock', channel:'whatsapp', ...waSummary(sent, nameByMobile(recips)) });
  return { ok:true, sent };
}
async function amDsEmail(req){
  if(await isSendPaused()){ await logSend({report:'daily_stock',channel:'email',status:'skipped',detail:'global send pause is ON'}); return {skipped:'paused'}; }
  if(await amDone('daily_stock','email')) return {skipped:'already sent today'};
  if(DAILY_STOCK_AUTOSEND_OFF){ await logSend({report:'daily_stock',channel:'email',status:'skipped',detail:'Daily Stock daily auto-send paused by request — manual Send now still works'}); return {skipped:'daily stock autosend off'}; }
  let to=[]; try{ const r=await sql`select mgmt_mail_to from wheels_settings where id=1`; to=(r[0]?.mgmt_mail_to)||[]; }catch(e){}
  if(!to.length){ await logSend({report:'daily_stock',channel:'email',status:'skipped',detail:'no email recipients saved'}); return {skipped:'no email recipients'}; }
  try{
    const stamp=new Date().toISOString().slice(0,10).replace(/-/g,"");
    const png=(await buildDailyStockPng()).toString("base64");
    const html=`<p>Dear Team,</p><p>Company-wide Daily Stock report:</p><img src="cid:dailyimg" style="max-width:100%;border:1px solid #d0d7dd"/><p>Bharat Steel (Chennai) Pvt. Ltd.</p>`;
    await sendWheelsMail(to, [], html, "BSC — Daily Stock Report — "+new Date().toLocaleDateString("en-IN"), { name:"BSC_DailyStock_"+stamp+".png", b64:png, contentType:"image/png", cid:"dailyimg" });
    await logSend({report:'daily_stock',channel:'email',status:'ok',total:to.length,ok:to.length,fail:0,detail:'Morning 10am: '+to.length+' recipient(s): '+to.join(', ')});
    return { ok:true, sent_to:to };
  }catch(e){ await logSend({report:'daily_stock',channel:'email',status:'fail',total:to.length,ok:0,fail:to.length,detail:String(e.message||e)}); return {error:String(e.message||e)}; }
}
async function amDsWa(req){
  if(await isSendPaused()){ await logSend({report:'daily_stock',channel:'whatsapp',status:'skipped',detail:'global send pause is ON'}); return {skipped:'paused'}; }
  if(await amDone('daily_stock','whatsapp')) return {skipped:'already sent today'};
  if(DAILY_STOCK_AUTOSEND_OFF){ await logSend({report:'daily_stock',channel:'whatsapp',status:'skipped',detail:'Daily Stock daily auto-send paused by request — manual Send now still works'}); return {skipped:'daily stock autosend off'}; }
  const tmpl=process.env.WHEELS_WA_DAILY_TEMPLATE || process.env.WHEELS_WA_PROD_TEMPLATE;
  if(!tmpl){ await logSend({report:'daily_stock',channel:'whatsapp',status:'skipped',detail:'WHEELS_WA_DAILY_TEMPLATE not set'}); return {skipped:'WHEELS_WA_DAILY_TEMPLATE not set'}; }
  const recips=await wheelsRecipients();
  const nums=recipientMobiles(recips,"ds_wa");
  if(!nums.length){ await logSend({report:'daily_stock',channel:'whatsapp',status:'skipped',detail:'no recipients ticked for Daily Stock WhatsApp'}); return {skipped:'no whatsapp recipients'}; }
  const base=(process.env.PUBLIC_URL||`https://${req.headers.host}`).replace(/\/$/,"");
  const url=base+"/daily-stock.png?d="+imgStamp();
  await renderAndCachePng("daily").catch(()=>{});
  const sent=[];
  for(const num of nums){ try{ const r=await sendRetry(num,tmpl,[{name:"report",value:url},{name:"1",value:waToday()}]); sent.push({num,...(r||{ok:true})}); }catch(e){ sent.push({num,error:String(e.message||e)}); } }
  await logSend({ report:'daily_stock', channel:'whatsapp', ...waSummary(sent, nameByMobile(recips)) });
  return { ok:true, sent };
}
async function amDpEmail(req){
  if(await isSendPaused()){ await logSend({report:'production',channel:'email',status:'skipped',detail:'global send pause is ON'}); return {skipped:'paused'}; }
  if(await amDone('production','email')) return {skipped:'already sent today'};
  let s7={}; try{ const r=await sql`select prod_mail_to, prod_format from wheels_settings where id=1`; s7=r[0]||{}; }catch(e){}
  // Recipients: everyone ticked for Daily Production email in Recipients (dp_email) PLUS the legacy
  // prod_mail_to box, de-duplicated — so it is managed in the same place as the WhatsApp ticks.
  const recips=await wheelsRecipients();
  const to=[...new Set([...(s7.prod_mail_to||[]), ...recipientEmails(recips,'dp_email')])];
  if(!to.length){ await logSend({report:'production',channel:'email',status:'skipped',detail:'no recipients ticked for Daily Production email'}); return {skipped:'no email recipients'}; }
  try{
    const fmtv=(s7.prod_format)||"image";
    const stamp=new Date().toISOString().slice(0,10).replace(/-/g,"");
    let attach, html;
    if(fmtv==="pdf"){ attach={ name:"WheelsIndia_Production_"+stamp+".pdf", b64:(await buildWheelsProdPdf()).toString("base64"), contentType:"application/pdf" }; html="<p>Dear Team,</p><p>Please find attached the Wheels India Production Report (PDF).</p><p>Bharat Steel (Chennai) Pvt. Ltd.</p>"; }
    else { attach={ name:"WheelsIndia_Production_"+stamp+".png", b64:(await buildWheelsProdPng()).toString("base64"), contentType:"image/png", cid:"prodimg" }; html=`<p>Dear Team,</p><p>Wheels India Production Report:</p><img src="cid:prodimg" style="max-width:100%;border:1px solid #d0d7dd"/><p>Bharat Steel (Chennai) Pvt. Ltd.</p>`; }
    await sendWheelsMail(to, [], html, "Wheels India — Production Report — "+new Date().toLocaleDateString("en-IN"), attach);
    await logSend({report:'production',channel:'email',status:'ok',total:to.length,ok:to.length,fail:0,detail:'Morning 10am: '+to.length+' recipient(s): '+to.join(', ')});
    return { ok:true, sent_to:to };
  }catch(e){ await logSend({report:'production',channel:'email',status:'fail',total:to.length,ok:0,fail:to.length,detail:String(e.message||e)}); return {error:String(e.message||e)}; }
}
async function amDpWa(req){
  if(await isSendPaused()){ await logSend({report:'production',channel:'whatsapp',status:'skipped',detail:'global send pause is ON'}); return {skipped:'paused'}; }
  if(await amDone('production','whatsapp')) return {skipped:'already sent today'};
  const tmpl=process.env.WHEELS_WA_PROD_TEMPLATE;
  if(!tmpl){ await logSend({report:'production',channel:'whatsapp',status:'skipped',detail:'WHEELS_WA_PROD_TEMPLATE not set'}); return {skipped:'WHEELS_WA_PROD_TEMPLATE not set'}; }
  const recips=await wheelsRecipients();
  const nums=recipientMobiles(recips,"dp_wa");
  if(!nums.length){ await logSend({report:'production',channel:'whatsapp',status:'skipped',detail:'no recipients ticked for Daily Production WhatsApp'}); return {skipped:'no whatsapp recipients'}; }
  const base=(process.env.PUBLIC_URL||`https://${req.headers.host}`).replace(/\/$/,"");
  const url=base+"/wheels-production.png?d="+imgStamp();
  await renderAndCachePng("production").catch(()=>{});
  const sent=[];
  for(const num of nums){ try{ const r=await sendRetry(num,tmpl,[{name:"report",value:url}]); sent.push({num,...(r||{ok:true})}); }catch(e){ sent.push({num,error:String(e.message||e)}); } }
  await logSend({ report:'production', channel:'whatsapp', ...waSummary(sent, nameByMobile(recips)) });
  return { ok:true, sent };
}
// ===== Ashok Leyland daily stock senders — email (inline image) + WhatsApp (image template) =====
async function alSendEmail(req){
  if(await isSendPaused()){ await logSend({report:'al_stock',channel:'email',status:'skipped',detail:'global send pause is ON'}); return {skipped:'paused'}; }
  if(await amDone('al_stock','email')) return {skipped:'already sent today'};
  const recips=await wheelsRecipients();
  const to=recipientEmails(recips,'al_email');
  if(!to.length){ await logSend({report:'al_stock',channel:'email',status:'skipped',detail:'no recipients ticked for Ashok Leyland email'}); return {skipped:'no email recipients'}; }
  try{
    const stamp=new Date().toISOString().slice(0,10).replace(/-/g,"");
    const png=(await buildAlStockPng()).toString("base64");
    const html=`<p>Dear Team,</p><p>Ashok Leyland daily stock at Bharat Steel (Chennai):</p><img src="cid:alimg" style="max-width:100%;border:1px solid #d0d7dd"/><p>Bharat Steel (Chennai) Pvt. Ltd.</p>`;
    await sendWheelsMail(to, [], html, "BSC — Ashok Leyland Stock Report — "+new Date().toLocaleDateString("en-IN"), { name:"BSC_AshokLeyland_Stock_"+stamp+".png", b64:png, contentType:"image/png", cid:"alimg" });
    await logSend({report:'al_stock',channel:'email',status:'ok',total:to.length,ok:to.length,fail:0,detail:'Morning 10:20am: '+to.length+' recipient(s): '+to.join(', ')});
    return { ok:true, sent_to:to };
  }catch(e){ await logSend({report:'al_stock',channel:'email',status:'fail',total:to.length,ok:0,fail:to.length,detail:String(e.message||e)}); return {error:String(e.message||e)}; }
}
async function alSendWa(req){
  if(await isSendPaused()){ await logSend({report:'al_stock',channel:'whatsapp',status:'skipped',detail:'global send pause is ON'}); return {skipped:'paused'}; }
  if(await amDone('al_stock','whatsapp')) return {skipped:'already sent today'};
  const tmpl=process.env.AL_WA_TEMPLATE;
  if(!tmpl){ await logSend({report:'al_stock',channel:'whatsapp',status:'skipped',detail:'AL_WA_TEMPLATE not set'}); return {skipped:'AL_WA_TEMPLATE not set'}; }
  const recips=await wheelsRecipients();
  const nums=recipientMobiles(recips,'al_wa');
  if(!nums.length){ await logSend({report:'al_stock',channel:'whatsapp',status:'skipped',detail:'no recipients ticked for Ashok Leyland WhatsApp'}); return {skipped:'no whatsapp recipients'}; }
  const base=(process.env.PUBLIC_URL||`https://${req.headers.host}`).replace(/\/$/,"");
  const url=base+"/al-stock-"+Date.now()+".png";   // stamp in the PATH so Meta/WATI can't serve a path-cached old image
  await renderAndCachePng("al").catch(()=>{});
  const sent=[];
  for(const num of nums){ try{ const r=await sendRetry(num,tmpl,[{name:"report",value:url},{name:"1",value:waToday()}]); sent.push({num,...(r||{ok:true})}); }catch(e){ sent.push({num,error:String(e.message||e)}); } }
  await logSend({ report:'al_stock', channel:'whatsapp', ...waSummary(sent, nameByMobile(recips)) });
  return { ok:true, sent };
}
// ===== AL Sales MIS — 3-graph Dashboard report (email inline image + WhatsApp image template) =====
// WhatsApp template: ALMIS_WA_TEMPLATE (image header "report" + body {{1}} = date); falls back to the
// approved AL_WA_TEMPLATE until a dedicated one is approved.
// the morning report covers up to YESTERDAY (nothing is dispatched before the 10 AM send)
function almisReportDay(){ const d=new Date(Date.now()+5.5*3600e3); d.setUTCDate(d.getUTCDate()-1); return d.toISOString().slice(0,10); }
function almisLabel(){ return new Date(almisReportDay()+"T00:00:00Z").toLocaleDateString("en-IN",{timeZone:"UTC",day:"2-digit",month:"short",year:"numeric"}); }
async function buildAlMisPng(){
  let Resvg; try{ Resvg=(await import("@resvg/resvg-js")).Resvg; }catch(e){ throw new Error("resvg-js not available on server: "+e.message); }
  const ff=prodFontFiles();
  const M=almisModel(await almisLoad(sql), almisReportDay());
  const r=new Resvg(almisSvg(M,{report:true}), { fitTo:{ mode:"zoom", value:2 }, font:{ fontFiles:ff, loadSystemFonts: ff.length===0, defaultFontFamily:"DejaVu Sans" }, background:"#ffffff" });
  return Buffer.from(r.render().asPng());
}
function almisTemplates(){ return [process.env.ALMIS_WA_TEMPLATE, "al_sales_dashboard4", process.env.AL_WA_TEMPLATE].filter((x,i,arr)=>x && arr.indexOf(x)===i); }
async function almisMail(to, label){
  const stamp=new Date().toISOString().slice(0,10).replace(/-/g,"");
  const png=(await buildAlMisPng()).toString("base64");
  const html=`<p>Dear Team,</p><p>Ashok Leyland sales dashboard${label?(" as on <b>"+label+"</b>"):""} — Trend and Daily Cumulative Sales graphs:</p><img src="cid:almisimg" style="max-width:100%;border:1px solid #d0d7dd"/><p>Bharat Steel (Chennai) Pvt. Ltd.</p>`;
  await sendWheelsMail(to, [], html, "BSC — Ashok Leyland Sales Dashboard — "+(label||new Date().toLocaleDateString("en-IN")), { name:"BSC_AshokLeyland_Dashboard_"+stamp+".png", b64:png, contentType:"image/png", cid:"almisimg" });
}
// send the image template to one number, trying ALMIS_WA_TEMPLATE first then AL_WA_TEMPLATE
async function almisWaOne(num, url, label, retry){
  const tmpls=almisTemplates(); if(!tmpls.length) throw Object.assign(new Error("ALMIS_WA_TEMPLATE / AL_WA_TEMPLATE not set"),{noRetry:true});
  let lastErr=null;
  for(const t of tmpls){
    try{ const r = retry ? await sendRetry(num,t,[{name:"report",value:url},{name:"1",value:label}]) : await send(num,t,[{name:"report",value:url},{name:"1",value:label}]); return { ...(r||{ok:true}), template:t }; }
    catch(e){ lastErr=e; if(e && e.paused) throw e; }
  }
  throw lastErr;
}
// keep today's PO balance in the Dashboard history (the workbook typed it daily) — only fills a blank
async function almisSnapshot(){
  try{
    await ensureAlMis(sql);
    const M=almisModel(await almisLoad(sql));
    const ex=await sql`select id, data from al_mis_rows where sheet='daily' and data->>'date'=${M.today} limit 1`;
    if(!ex.length) await sql`insert into al_mis_rows (sheet,pos,data,updated_by) values ('daily', 100000, ${JSON.stringify({date:M.today, po_balance:M.poTot.open_balance})}::jsonb, 'auto')`;
    else if(ex[0].data.po_balance===undefined || ex[0].data.po_balance===null || ex[0].data.po_balance==="")
      await sql`update al_mis_rows set data=data || ${JSON.stringify({po_balance:M.poTot.open_balance})}::jsonb where id=${ex[0].id}`;
    return { ok:true, po_balance:M.poTot.open_balance };
  }catch(e){ return { error:String(e.message||e) }; }
}
async function almisSendEmail(req){
  if(await isSendPaused()){ await logSend({report:'al_mis',channel:'email',status:'skipped',detail:'global send pause is ON'}); return {skipped:'paused'}; }
  if(await amDone('al_mis','email')) return {skipped:'already sent today'};
  const recips=await wheelsRecipients(); const to=recipientEmails(recips,'almis_email');
  if(!to.length){ await logSend({report:'al_mis',channel:'email',status:'skipped',detail:'no recipients ticked for AL Sales Dashboard email'}); return {skipped:'no email recipients'}; }
  try{ await almisMail(to, almisLabel());
    await logSend({report:'al_mis',channel:'email',status:'ok',total:to.length,ok:to.length,fail:0,detail:'Morning 10:00am: '+to.length+' recipient(s): '+to.join(', ')}); return { ok:true, sent_to:to }; }
  catch(e){ await logSend({report:'al_mis',channel:'email',status:'fail',total:to.length,ok:0,fail:to.length,detail:String(e.message||e)}); return {error:String(e.message||e)}; }
}
async function almisSendWa(req){
  if(await isSendPaused()){ await logSend({report:'al_mis',channel:'whatsapp',status:'skipped',detail:'global send pause is ON'}); return {skipped:'paused'}; }
  if(await amDone('al_mis','whatsapp')) return {skipped:'already sent today'};
  if(!almisTemplates().length){ await logSend({report:'al_mis',channel:'whatsapp',status:'skipped',detail:'ALMIS_WA_TEMPLATE / AL_WA_TEMPLATE not set'}); return {skipped:'no WhatsApp template set'}; }
  const recips=await wheelsRecipients(); const nums=recipientMobiles(recips,'almis_wa');
  if(!nums.length){ await logSend({report:'al_mis',channel:'whatsapp',status:'skipped',detail:'no recipients ticked for AL Sales Dashboard WhatsApp'}); return {skipped:'no whatsapp recipients'}; }
  const base=(process.env.PUBLIC_URL||`https://${req.headers.host}`).replace(/\/$/,"");
  const url=base+"/al-mis-"+Date.now()+".png";
  await renderAndCachePng("almis").catch(()=>{});
  const sent=[]; const label=almisLabel();
  for(const num of nums){ try{ const r=await almisWaOne(num,url,label,true); sent.push({num,...r}); }catch(e){ sent.push({num,error:String(e.message||e)}); } }
  await logSend({ report:'al_mis', channel:'whatsapp', ...waSummary(sent, nameByMobile(recips)) });
  return { ok:true, sent };
}
async function handlerWheels(req, res){
  if (cors(req, res)) return;
  try{
    await ensureWheelsTable();
    // GET /api/wheels?fmt=pdf  ->  the statement as a PDF (same data/structure as the email).
    // Public, no-auth: this is the URL WATI fetches for the WhatsApp document template.
    const fmt = (req.query && req.query.fmt) || ((/[?&]fmt=(pdf|xlsx|stockpng|prodpdf|prodpng|dailypng|planpng|planpdf|plancron|jwcron|planupdate|wadiag|sendlog|amcron|alpng|stmtpng|stmtpdf|alcron|almispng)\b/.exec(req.url || "")) || [])[1] || "";
    if (req.method === "GET" && fmt === "pdf"){
      const pdf = await buildWheelsPdf();
      res.setHeader("Content-Type", "application/pdf");
      res.setHeader("Content-Disposition", 'inline; filename="WheelsIndia_Stock_' + new Date().toISOString().slice(0,10).replace(/-/g,"") + '.pdf"');
      res.setHeader("Cache-Control", "no-store");
      return res.status(200).end(pdf);
    }
    if (req.method === "GET" && fmt === "xlsx"){
      const b64 = await buildWheelsXlsx(await wheelsRows());
      res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      res.setHeader("Content-Disposition", 'attachment; filename="WheelsIndia_Stock_' + new Date().toISOString().slice(0,10).replace(/-/g,"") + '.xlsx"');
      res.setHeader("Cache-Control", "no-store");
      return res.status(200).end(Buffer.from(b64, "base64"));
    }
    // AL Sales MIS — the 3 Dashboard graphs (Trend / Daily cumulative sales / Fiscal year) as one PNG
    if (req.method === "GET" && fmt === "almispng"){
      const png = await cachedPng("almis", 5);   // near-live: an edit in Daily Entry shows in the very next send
      res.setHeader("Content-Type", "image/png");
      res.setHeader("Content-Disposition", 'inline; filename="BSC_AshokLeyland_Dashboard_' + new Date().toISOString().slice(0,10).replace(/-/g,"") + '.png"');
      res.setHeader("Cache-Control", "no-store, no-cache, must-revalidate, max-age=0");
      res.setHeader("CDN-Cache-Control", "no-store");
      res.setHeader("Vercel-CDN-Cache-Control", "no-store");
      return res.status(200).end(png);
    }
    if (req.method === "GET" && fmt === "alpng"){
      const png = await cachedPng("al", 60);
      res.setHeader("Content-Type", "image/png");
      res.setHeader("Content-Disposition", 'inline; filename="BSC_AshokLeyland_Stock_' + new Date().toISOString().slice(0,10).replace(/-/g,"") + '.png"');
      // no-store so the plain /al-stock.png URL (used by WATI's template sample) is never held
      // by Vercel's edge, the browser, or Meta — every fetch gets the current render.
      res.setHeader("Cache-Control", "no-store, no-cache, must-revalidate, max-age=0");
      res.setHeader("CDN-Cache-Control", "no-store");
      res.setHeader("Vercel-CDN-Cache-Control", "no-store");
      return res.status(200).end(png);
    }
    if (req.method === "GET" && fmt === "stmtpng"){
      const png = await buildAlStmtPng();   // always render fresh so WATI/email never get a stale cached layout
      res.setHeader("Content-Type", "image/png");
      res.setHeader("Content-Disposition", 'inline; filename="BSC_AshokLeyland_Statement_' + new Date().toISOString().slice(0,10).replace(/-/g,"") + '.png"');
      res.setHeader("Cache-Control", "no-store, no-cache, must-revalidate, max-age=0");
      res.setHeader("CDN-Cache-Control", "no-store");
      res.setHeader("Vercel-CDN-Cache-Control", "no-store");
      return res.status(200).end(png);
    }
    if (req.method === "GET" && fmt === "stmtpdf"){
      const pdf = await buildAlStmtPdf();
      res.setHeader("Content-Type", "application/pdf");
      res.setHeader("Content-Disposition", 'inline; filename="Ashok_Leyland_Stock_Statement_' + new Date().toISOString().slice(0,10).replace(/-/g,"") + '.pdf"');
      res.setHeader("Cache-Control", "no-store, no-cache, must-revalidate, max-age=0");
      res.setHeader("CDN-Cache-Control", "no-store");
      res.setHeader("Vercel-CDN-Cache-Control", "no-store");
      return res.status(200).end(pdf);
    }
    if (req.method === "GET" && fmt === "stockpng"){
      const png = await cachedPng("stock", 300);
      res.setHeader("Content-Type", "image/png");
      res.setHeader("Content-Disposition", 'inline; filename="WheelsIndia_Stock_' + new Date().toISOString().slice(0,10).replace(/-/g,"") + '.png"');
      res.setHeader("Cache-Control", "public, max-age=300");
      return res.status(200).end(png);
    }
    if (req.method === "GET" && fmt === "prodpdf"){
      const pdf = await buildWheelsProdPdf();
      res.setHeader("Content-Type", "application/pdf");
      res.setHeader("Content-Disposition", 'inline; filename="WheelsIndia_Production_' + new Date().toISOString().slice(0,10).replace(/-/g,"") + '.pdf"');
      res.setHeader("Cache-Control", "no-store");
      return res.status(200).end(pdf);
    }
    if (req.method === "GET" && fmt === "prodpng"){
      const png = await cachedPng("production", 300);
      res.setHeader("Content-Type", "image/png");
      res.setHeader("Content-Disposition", 'inline; filename="WheelsIndia_Production_' + new Date().toISOString().slice(0,10).replace(/-/g,"") + '.png"');
      res.setHeader("Cache-Control", "public, max-age=300");
      return res.status(200).end(png);
    }
    if (req.method === "GET" && fmt === "dailypng"){
      const png = await cachedPng("daily", 300);
      res.setHeader("Content-Type", "image/png");
      res.setHeader("Content-Disposition", 'inline; filename="BSC_DailyStock_' + new Date().toISOString().slice(0,10).replace(/-/g,"") + '.png"');
      res.setHeader("Cache-Control", "public, max-age=300");
      return res.status(200).end(png);
    }
    if (req.method === "GET" && fmt === "planpng"){
      const png = await cachedPng("plan", 300);
      res.setHeader("Content-Type", "image/png");
      res.setHeader("Content-Disposition", 'inline; filename="WheelsIndia_Plan_' + new Date().toISOString().slice(0,10).replace(/-/g,"") + '.png"');
      res.setHeader("Cache-Control", "public, max-age=300");
      return res.status(200).end(png);
    }
    if (req.method === "GET" && fmt === "planpdf"){
      const pdf = await buildWheelsPlanPdf();
      res.setHeader("Content-Type", "application/pdf");
      res.setHeader("Content-Disposition", 'inline; filename="WheelsIndia_Plan_' + new Date().toISOString().slice(0,10).replace(/-/g,"") + '.pdf"');
      res.setHeader("Cache-Control", "no-store");
      return res.status(200).end(pdf);
    }
    // Production Plan AUTO-SEND. No SAP box / Task Scheduler needed: a Vercel cron (in vercel.json)
    // and/or an external pinger (cron-job.org) hits this at 9:30 AM IST. Guarded by CRON_SECRET.
    // Idempotent + time-guarded: sends once per working day only after 9:30 IST, so it is safe to
    // call as often as you like (extra calls are no-ops; a failed channel retries next call).
    if (req.method === "GET" && fmt === "plancron"){
      const auth = req.headers.authorization || "";
      if (!process.env.CRON_SECRET) return json(res, 503, { error: "CRON_SECRET not set" });
      if (auth !== "Bearer " + process.env.CRON_SECRET) return json(res, 401, { error: "unauthorized" });
      const ist = new Date(new Date().toLocaleString("en-US", { timeZone: "Asia/Kolkata" }));
      const todayIso = ist.getFullYear() + "-" + String(ist.getMonth()+1).padStart(2,"0") + "-" + String(ist.getDate()).padStart(2,"0");
      if (ist.getDay() === 0) return json(res, 200, { ok: true, skipped: "Sunday" });
      let hol = []; try { const s = await sql`select holidays from wheels_settings where id=1`; hol = (s[0]?.holidays) || []; } catch(e){}
      if (hol.includes(todayIso)) return json(res, 200, { ok: true, skipped: "holiday " + todayIso });
      if (ist.getHours()*60 + ist.getMinutes() < 9*60+30) return json(res, 200, { ok: true, waiting: "before 9:30 IST", ist_time: ist.getHours()+":"+String(ist.getMinutes()).padStart(2,"0") });
      const email = await planSendEmail(req, true);
      const whatsapp = await planSendWhatsapp(req, true);
      try { await setPlanSig(planSignature(await planModel())); } catch(e){} // baseline so later changes trigger an Updated send
      return json(res, 200, { ok: true, date: todayIso, email, whatsapp });
    }
    // Job Work Stock AUTO-SEND at 6:30 PM IST — combined Production Plan + Stock image on WhatsApp +
    // the stock-statement email (with the Excel) to the Job Work recipients. Idempotent + time-guarded:
    // sends once per working day only after 18:30 IST, so it is safe to ping as often as you like (extra
    // calls are no-ops; a failed channel retries next call). Guarded by CRON_SECRET. Driven by an external
    // pinger (cron-job.org) every 15-30 min — Vercel Hobby allows only one cron/day (the morning plan).
    if (req.method === "GET" && fmt === "jwcron"){
      const auth = req.headers.authorization || "";
      if (!process.env.CRON_SECRET) return json(res, 503, { error: "CRON_SECRET not set" });
      if (auth !== "Bearer " + process.env.CRON_SECRET) return json(res, 401, { error: "unauthorized" });
      const ist = new Date(new Date().toLocaleString("en-US", { timeZone: "Asia/Kolkata" }));
      const todayIso = ist.getFullYear() + "-" + String(ist.getMonth()+1).padStart(2,"0") + "-" + String(ist.getDate()).padStart(2,"0");
      if (ist.getDay() === 0) return json(res, 200, { ok: true, skipped: "Sunday" });
      let hol = []; try { const s = await sql`select holidays from wheels_settings where id=1`; hol = (s[0]?.holidays) || []; } catch(e){}
      if (hol.includes(todayIso)) return json(res, 200, { ok: true, skipped: "holiday " + todayIso });
      // ?force=1 is a manual test switch: bypasses only the 18:30 gate (still CRON_SECRET-guarded,
      // still idempotent). Lets you confirm the send works before 6:30 PM.
      const force = /[?&]force=1\b/.test(req.url||"") || (req.query && req.query.force==="1");
      if (!force && ist.getHours()*60 + ist.getMinutes() < 18*60+30) return json(res, 200, { ok: true, waiting: "before 18:30 IST", ist_time: ist.getHours()+":"+String(ist.getMinutes()).padStart(2,"0") });
      const email = await jwSendEmail(req, true);
      const whatsapp = await jwSendWhatsapp(req, true);
      return json(res, 200, { ok: true, date: todayIso, forced: force, email, whatsapp });
    }
    // Morning Job Work AUTO-SEND at 10:00 IST — Job Work Stock + Daily Stock, each on email +
    // WhatsApp, to the recipients configured for them. (Daily Production is no longer sent separately —
    // it is now part of the Job Work statement; its manual "Send now" button still works on demand.)
    // Idempotent (per report+channel per IST day) + time-
    // guarded (only after 10:00) + CRON_SECRET-guarded, so the VM task can ping it once or repeatedly and
    // extra calls are no-ops (a failed channel retries next call). Replaces the old send_wheels_report.ps1
    // orchestration with server-side logic so it cannot go missing in a migration. ?force=1 bypasses the gate.
    if (req.method === "GET" && fmt === "amcron"){
      const auth = req.headers.authorization || "";
      if (!process.env.CRON_SECRET) return json(res, 503, { error: "CRON_SECRET not set" });
      if (auth !== "Bearer " + process.env.CRON_SECRET) return json(res, 401, { error: "unauthorized" });
      const ist = new Date(new Date().toLocaleString("en-US", { timeZone: "Asia/Kolkata" }));
      const todayIso = ist.getFullYear() + "-" + String(ist.getMonth()+1).padStart(2,"0") + "-" + String(ist.getDate()).padStart(2,"0");
      if (ist.getDay() === 0) return json(res, 200, { ok: true, skipped: "Sunday" });
      let hol = []; try { const s = await sql`select holidays from wheels_settings where id=1`; hol = (s[0]?.holidays) || []; } catch(e){}
      if (hol.includes(todayIso)) return json(res, 200, { ok: true, skipped: "holiday " + todayIso });
      const force = /[?&]force=1\b/.test(req.url||"") || (req.query && req.query.force==="1");
      if (!force && ist.getHours()*60 + ist.getMinutes() < 10*60) return json(res, 200, { ok: true, waiting: "before 10:00 IST", ist_time: ist.getHours()+":"+String(ist.getMinutes()).padStart(2,"0") });
      const out = { date: todayIso, forced: force };
      out.jw_email    = await amJwEmail(req).catch(e=>({error:String(e.message||e)}));
      out.jw_whatsapp = await amJwWa(req).catch(e=>({error:String(e.message||e)}));
      out.ds_email    = await amDsEmail(req).catch(e=>({error:String(e.message||e)}));
      out.ds_whatsapp = await amDsWa(req).catch(e=>({error:String(e.message||e)}));
      // Daily Production — now on the 10:00 AM auto-send (email + WhatsApp), alongside Daily Stock.
      out.dp_email    = await amDpEmail(req).catch(e=>({error:String(e.message||e)}));
      out.dp_whatsapp = await amDpWa(req).catch(e=>({error:String(e.message||e)}));
      // AL Sales Dashboard (Trend + Daily Cumulative Sales graphs) — 10:00 AM with the other morning reports
      out.almis_snapshot = await almisSnapshot();
      out.almis_email    = await almisSendEmail(req).catch(e=>({error:String(e.message||e)}));
      out.almis_whatsapp = await almisSendWa(req).catch(e=>({error:String(e.message||e)}));
      return json(res, 200, { ok: true, ...out });
    }
    // Ashok Leyland daily stock AUTO-SEND at 10:20 IST — email (inline image) + WhatsApp (image template),
    // to the recipients ticked for Ashok Leyland. Idempotent (report=al_stock per channel per IST day) +
    // time-guarded (after 10:20) + CRON_SECRET-guarded. ?force=1 bypasses the time gate.
    if (req.method === "GET" && fmt === "alcron"){
      const auth = req.headers.authorization || "";
      if (!process.env.CRON_SECRET) return json(res, 503, { error: "CRON_SECRET not set" });
      if (auth !== "Bearer " + process.env.CRON_SECRET) return json(res, 401, { error: "unauthorized" });
      const ist = new Date(new Date().toLocaleString("en-US", { timeZone: "Asia/Kolkata" }));
      const todayIso = ist.getFullYear() + "-" + String(ist.getMonth()+1).padStart(2,"0") + "-" + String(ist.getDate()).padStart(2,"0");
      if (ist.getDay() === 0) return json(res, 200, { ok: true, skipped: "Sunday" });
      let hol = []; try { const s = await sql`select holidays from wheels_settings where id=1`; hol = (s[0]?.holidays) || []; } catch(e){}
      if (hol.includes(todayIso)) return json(res, 200, { ok: true, skipped: "holiday " + todayIso });
      const force = /[?&]force=1\b/.test(req.url||"") || (req.query && req.query.force==="1");
      if (!force && ist.getHours()*60 + ist.getMinutes() < 10*60+20) return json(res, 200, { ok: true, waiting: "before 10:20 IST", ist_time: ist.getHours()+":"+String(ist.getMinutes()).padStart(2,"0") });
      const out = { date: todayIso, forced: force };
      out.al_email    = await alSendEmail(req).catch(e=>({error:String(e.message||e)}));
      out.al_whatsapp = await alSendWa(req).catch(e=>({error:String(e.message||e)}));
      return json(res, 200, { ok: true, ...out });
    }
    // Updated Production Plan — re-send when today's cutting program changes after the morning send.
    // Called by the SAP-side plan_watch trigger the moment a new program is raised. Guarded by CRON_SECRET.
    // Compares today's plan to the last-sent signature; sends only on a real change (no spam on repeat calls).
    if (req.method === "GET" && fmt === "planupdate"){
      const auth = req.headers.authorization || "";
      if (!process.env.CRON_SECRET) return json(res, 503, { error: "CRON_SECRET not set" });
      if (auth !== "Bearer " + process.env.CRON_SECRET) return json(res, 401, { error: "unauthorized" });
      const ist = new Date(new Date().toLocaleString("en-US", { timeZone: "Asia/Kolkata" }));
      const todayIso = ist.getFullYear() + "-" + String(ist.getMonth()+1).padStart(2,"0") + "-" + String(ist.getDate()).padStart(2,"0");
      if (ist.getDay() === 0) return json(res, 200, { ok: true, skipped: "Sunday" });
      let hol = []; try { const s = await sql`select holidays from wheels_settings where id=1`; hol = (s[0]?.holidays) || []; } catch(e){}
      if (hol.includes(todayIso)) return json(res, 200, { ok: true, skipped: "holiday " + todayIso });
      const M = await planModel();
      if (!(M.plan && M.plan.length)) return json(res, 200, { ok: true, skipped: "no plan rows for today" });
      const sig = planSignature(M);
      const prev = await getPlanSig();
      // Wheels India keeps editing the plan file until ~10:30 IST, so an "Updated" plan sent in
      // that window just re-sends the morning items that already went out. Hold until 10:30 WITHOUT
      // touching the baseline (freeze this morning's sent state); after 10:30 the first check compares
      // the now-settled plan against the morning baseline and sends the final Updated plan once —
      // even if no baseline was ever set today (prev === null), so a first-time plan still fires.
      if (ist.getHours()*60 + ist.getMinutes() < 10*60+30) return json(res, 200, { ok: true, seeded: "holding until 10:30 (baseline frozen)" });
      if (prev === sig) return json(res, 200, { ok: true, unchanged: true });
      const email = await planSendUpdatedEmail(req, M);
      const whatsapp = await planSendUpdatedWhatsapp(req, M);
      await setPlanSig(sig);
      return json(res, 200, { ok: true, updated: true, date: todayIso, email, whatsapp });
    }
    // Delivery log: recent WhatsApp/email send results for the daily reminders (read by wheels/log.html).
    if (req.method === "GET" && fmt === "sendlog"){
      let rows = [];
      try { rows = await sql`select ts, run_date, report, channel, status, total, ok_count, fail_count, detail
                             from wheels_send_log order by id desc limit 300`; }
      catch(e){ return json(res, 200, { rows: [], error: String(e.message||e) }); }
      let paused = false;
      try { const p = await sql`select send_paused from wheels_settings where id=1`; paused = !!(p[0] && p[0].send_paused); } catch(e){}
      return json(res, 200, { rows, send_paused: paused });
    }
    // Diagnostic: which WhatsApp env vars does this deployment actually see? (names/booleans only, no secrets)
    if (req.method === "GET" && fmt === "wadiag"){
      let st = {};
      try { const dr = await sql`select wa_to, wa_enabled, prod_wa_to, prod_enabled, prod_format, holidays from wheels_settings where id=1`; st = dr[0] || {}; } catch(e){ st = { _err:String(e.message||e) }; }
      return json(res, 200, {
        // --- env (names/booleans only, no secrets) ---
        WHEELS_WA_TEMPLATE: process.env.WHEELS_WA_TEMPLATE || null,
        WHEELS_WA_PROD_TEMPLATE: process.env.WHEELS_WA_PROD_TEMPLATE || null,
        WHEELS_WA_DAILY_TEMPLATE: process.env.WHEELS_WA_DAILY_TEMPLATE || null,
        WHEELS_WA_PLAN_TEMPLATE: process.env.WHEELS_WA_PLAN_TEMPLATE || null,
        WHEELS_WA_UPDATED_PLAN_TEMPLATE: process.env.WHEELS_WA_UPDATED_PLAN_TEMPLATE || null,
        WATI_API_URL: !!watiBase(),
        WATI_key_present: !!watiKey(),
        CRON_SECRET_present: !!process.env.CRON_SECRET,
        wati_url_names: { WATI_API_URL: !!process.env.WATI_API_URL, WATI_ENDPOINT: !!process.env.WATI_ENDPOINT, WATI_BASE_URL: !!process.env.WATI_BASE_URL },
        wati_key_names: { WATI_API_KEY: !!process.env.WATI_API_KEY, WATI_ACCESS_TOKEN: !!process.env.WATI_ACCESS_TOKEN, WATI_TOKEN: !!process.env.WATI_TOKEN },
        // --- live settings the daily trigger reads (this is what decides whether it actually sends) ---
        stock_wa_enabled: st.wa_enabled !== false,
        stock_wa_numbers: (st.wa_to || []).length,
        prod_enabled: st.prod_enabled !== false,
        prod_wa_numbers: (st.prod_wa_to || []).length,
        prod_format: st.prod_format || "image",
        holidays_count: (st.holidays || []).length,
        settings_error: st._err || null
      });
    }
    if (req.method === "POST"){
      let body = req.body;
      if (typeof body === "string") { try { body = JSON.parse(body); } catch { body = {}; } }
      body = body || {};
      // Delivery-log ingest — the daily PowerShell scripts POST here after each EMAIL send so the
      // Send Log page shows email status too (WhatsApp is logged by the portal itself below). CRON_SECRET-guarded.
      if (body.log_add) {
        const auth = req.headers.authorization || "";
        if (!process.env.CRON_SECRET) return json(res, 503, { error: "CRON_SECRET not set" });
        if (auth !== "Bearer " + process.env.CRON_SECRET) return json(res, 401, { error: "unauthorized" });
        const okc = Number(body.ok||0), failc = Number(body.fail||0), tot = Number(body.total || (okc+failc));
        const status = String(body.status || (failc ? (okc ? 'partial' : 'fail') : 'ok'));
        await logSend({ report: body.report, channel: body.channel || 'email', status, total: tot, ok: okc, fail: failc, detail: body.detail });
        return json(res, 200, { ok: true });
      }
      // Recipients CRUD (settings UI). Add/update one person, or delete by id.
      if (body.recip_save) {
        const r = body.recip_save || {};
        const nm = String(r.name||"").slice(0,120), gp = String(r.grp||"").slice(0,60);
        const em = String(r.email||"").trim().slice(0,160), mo = String(r.mobile||"").trim().slice(0,30);
        const b = k => r[k] === true || r[k] === "true" || r[k] === 1;
        const flags = [b("jw_email"), b("jw_wa"), b("ds_email"), b("ds_wa"), b("dp_email"), b("dp_wa"), b("pp_email"), b("pp_wa"), b("jw_eve_email"), b("jw_eve_wa"), b("al_email"), b("al_wa"), b("almis_email"), b("almis_wa")];
        if (r.id) {
          await sql`update wheels_recipients set name=${nm},grp=${gp},email=${em},mobile=${mo},
            jw_email=${flags[0]},jw_wa=${flags[1]},ds_email=${flags[2]},ds_wa=${flags[3]},dp_email=${flags[4]},dp_wa=${flags[5]},pp_email=${flags[6]},pp_wa=${flags[7]},jw_eve_email=${flags[8]},jw_eve_wa=${flags[9]},al_email=${flags[10]},al_wa=${flags[11]},almis_email=${flags[12]},almis_wa=${flags[13]}
            where id=${Number(r.id)}`;
          return json(res, 200, { ok: true, id: Number(r.id) });
        }
        const ins = await sql`insert into wheels_recipients (name,grp,email,mobile,jw_email,jw_wa,ds_email,ds_wa,dp_email,dp_wa,pp_email,pp_wa,jw_eve_email,jw_eve_wa,al_email,al_wa,almis_email,almis_wa)
          values (${nm},${gp},${em},${mo},${flags[0]},${flags[1]},${flags[2]},${flags[3]},${flags[4]},${flags[5]},${flags[6]},${flags[7]},${flags[8]},${flags[9]},${flags[10]},${flags[11]},${flags[12]},${flags[13]}) returning id`;
        return json(res, 200, { ok: true, id: ins[0].id });
      }
      if (body.recip_delete) {
        await sql`delete from wheels_recipients where id=${Number(body.recip_delete)}`;
        return json(res, 200, { ok: true });
      }
      // Global send kill switch (Send Log page checkbox). When ON, the portal sends nothing.
      if (typeof body.set_send_paused === "boolean") {
        await sql`update wheels_settings set send_paused=${body.set_send_paused} where id=1`;
        _pauseCache = { v: body.set_send_paused, t: Date.now() };   // instant effect, no 8s wait
        await logSend({ report:'all', channel:'system', status: body.set_send_paused?'skipped':'ok', detail: body.set_send_paused ? 'Global send pause turned ON — all WhatsApp & portal email blocked' : 'Global send pause turned OFF — sending resumed' });
        return json(res, 200, { ok:true, send_paused: body.set_send_paused });
      }
      // WhatsApp send trigger (fired by the daily script after the email). Guarded by CRON_SECRET.
      // Creds + template come from Vercel env (WATI_API_URL, WATI_API_KEY, WHEELS_WA_TEMPLATE);
      // recipient numbers come from the in-app settings (wa_to). PDF is served at /api/wheels?fmt=pdf.
      if (body.whatsapp) {
        const auth = req.headers.authorization || "";
        if (!process.env.CRON_SECRET) return json(res, 503, { error: "CRON_SECRET not set" });
        if (auth !== "Bearer " + process.env.CRON_SECRET) return json(res, 401, { error: "unauthorized" });
        if (await isSendPaused()) { await logSend({report:'wheels_stock',channel:'whatsapp',status:'skipped',detail:'global send pause is ON'}); return json(res, 200, { ok:true, skipped:"global send pause is ON" }); }
        if (JW_STOCK_AUTOSEND_OFF) return json(res, 200, { ok:true, skipped:"Job Work Stock daily auto-send paused by request" });
        const tmpl = process.env.WHEELS_WA_TEMPLATE;
        if (!tmpl) return json(res, 400, { error: "WHEELS_WA_TEMPLATE not set" });
        // Job Work Stock on WhatsApp → everyone who ticked its WhatsApp box in Recipients.
        const recips = await wheelsRecipients();
        const nums = recipientMobiles(recips, "jw_wa");
        if (!nums.length) { await logSend({report:'wheels_stock', channel:'whatsapp', status:'skipped', detail:'no recipients ticked for Job Work Stock WhatsApp'}); return json(res, 200, { ok: true, skipped: "no whatsapp recipients ticked for Job Work Stock" }); }
        const base = (process.env.PUBLIC_URL || `https://${req.headers.host}`).replace(/\/$/, "");
        const sent = [];
        const img = base + "/wheels.png?d=" + imgStamp();
        await renderAndCachePng("stock").catch(()=>{}); // pre-build so Meta's image fetch is instant (prevents silent drops)
        for (const num of nums) {
          try { const r = await sendRetry(num, tmpl, [{ name: "report", value: img }, { name: "1", value: waToday() }]); sent.push({ num, ...(r || { ok: true }) }); }   // image header "report" + body {{1}} = today's date
          catch (e) { sent.push({ num, error: String(e.message || e) }); }
        }
        await logSend({ report:'wheels_stock', channel:'whatsapp', ...waSummary(sent, nameByMobile(recips)) });
        return json(res, 200, { ok: true, image: img, pdf: base + "/wheels.pdf", xlsx: base + "/wheels.xlsx", template: tmpl, sent });
      }
      // WhatsApp test send (triggered from the settings page, like the email test — no CRON_SECRET).
      // Sends to wa_test_to if given, else the first saved number. Uses the same env creds/template.
      if (body.whatsapp_test) {
        const tmpl = process.env.WHEELS_WA_TEMPLATE;
        if (!tmpl) return json(res, 200, { ok: true, skipped: "WHEELS_WA_TEMPLATE not set on server" });
        if (!watiBase() || !watiKey()) return json(res, 200, { ok: true, skipped: "WATI not configured on server (need WATI_API_URL + token)" });
        let num = String(body.wa_test_to || "").trim();
        if (!num) {
          const r4 = await sql`select wa_to from wheels_settings where id=1`;
          num = ((r4[0]?.wa_to) || []).map(String)[0] || "";
        }
        if (!num) return json(res, 200, { ok: true, skipped: "no test number (enter one or save a number first)" });
        const base = (process.env.PUBLIC_URL || `https://${req.headers.host}`).replace(/\/$/, "");
        const img = base + "/wheels.png?d=" + imgStamp();
        const sent = [];
        try { const r = await send(num, tmpl, [{ name: "report", value: img }, { name: "1", value: waToday() }]); sent.push({ num, ...(r || { ok: true }) }); }   // image header "report" + body {{1}} = today's date
        catch (e) { sent.push({ num, error: String(e.message || e) }); }
        return json(res, 200, { ok: true, image: img, pdf: base + "/wheels.pdf", xlsx: base + "/wheels.xlsx", template: tmpl, sent });
      }
      // "Send now" from the Recipients table — push a report NOW on BOTH email + WhatsApp, to everyone
      // configured for it, stamped with the current date & time ("Updated"). Settings-page authenticated.
      if (body.send_now) {
        const rep = String(body.report || "");
        if (!["jw","ds","dp","pp","al","almis"].includes(rep)) return json(res, 400, { error: "unknown report" });
        if (await isSendPaused()) { await logSend({report:rep,channel:'system',status:'skipped',detail:'global send pause is ON — nothing sent'}); return json(res, 200, { ok:true, paused:true, skipped:"global send pause is ON" }); }
        const base = (process.env.PUBLIC_URL || `https://${req.headers.host}`).replace(/\/$/, "");
        const nowIST = new Date().toLocaleString("en-IN",{ timeZone:"Asia/Kolkata", day:"2-digit", month:"short", year:"numeric", hour:"2-digit", minute:"2-digit", hour12:true });
        const stamp = new Date().toISOString().slice(0,10).replace(/-/g,"");
        // WhatsApp to all ticked recipients for this report; {{1}} (when present) = current date+time.
        async function waBlast(env, flag, img, cache, logrep, dateMode){
          const tmpl = process.env[env]; if(!tmpl) return { skipped: env+" not set on server" };
          if(!watiBase() || !watiKey()) return { skipped:"WATI not configured on server" };
          const recips = await wheelsRecipients(); const nums = recipientMobiles(recips, flag);
          if(!nums.length) return { skipped:"no recipients ticked for WhatsApp" };
          const url = base + img + "?d=" + imgStamp(); await renderAndCachePng(cache).catch(()=>{});
          const params = [{ name:"report", value:url }];
          if(dateMode==='now') params.push({ name:"1", value:nowIST });
          else if(dateMode==='plan') params.push({ name:"1", value:(await planModel()).planDate });
          const sent=[]; for(const num of nums){ try{ const r=await sendRetry(num,tmpl,params); sent.push({ num, ...(r||{ok:true}) }); }catch(e){ sent.push({ num, error:String(e.message||e) }); } }
          await logSend({ report:logrep, channel:'whatsapp', ...waSummary(sent, nameByMobile(recips)) });
          return { count:nums.length, sent };
        }
        const out = { report: rep };
        try {
          if (rep==='jw'){
            // email
            try {
              const r=await sql`select mail_to, mail_cc, mail_body from wheels_settings where id=1`; const s2=r[0]||{}; const to=(s2.mail_to||[]);
              if(!to.length) out.email={ skipped:"no email recipients saved" };
              else { const { html, rows:wrows } = await renderWheelsHtml(base, new Set(), s2.mail_body||"");
                let attach=null; try{ attach={ name:"WheelsIndia_Stock_"+stamp+".xlsx", b64: await buildWheelsXlsx(wrows) }; }catch(e){}
                await sendWheelsMail(to, (s2.mail_cc||[]), html, "Updated — Wheels India Job Work Stock Statement — "+nowIST, attach);
                await logSend({report:'wheels_stock',channel:'email',status:'ok',total:to.length,ok:to.length,fail:0,detail:'Send now: '+to.length+' recipient(s): '+to.join(', ')});
                out.email={ sent_to:to }; }
            } catch(e){ out.email={ error:String(e.message||e) }; }
            out.whatsapp=await waBlast("WHEELS_WA_TEMPLATE","jw_wa","/wheels.png","stock","wheels_stock","now").catch(e=>({error:String(e.message||e)}));
          } else if (rep==='ds'){
            try {
              const r=await sql`select mgmt_mail_to from wheels_settings where id=1`; const to=(r[0]?.mgmt_mail_to)||[];
              if(!to.length) out.email={ skipped:"no email recipients saved" };
              else { const png=(await buildDailyStockPng()).toString("base64");
                const html=`<p>Dear Team,</p><p>Updated Company-wide Daily Stock report as on <b>${nowIST}</b>:</p><img src="cid:dailyimg" style="max-width:100%;border:1px solid #d0d7dd"/><p>Bharat Steel (Chennai) Pvt. Ltd.</p>`;
                await sendWheelsMail(to, [], html, "Updated — BSC Daily Stock Report — "+nowIST, { name:"BSC_DailyStock_"+stamp+".png", b64:png, contentType:"image/png", cid:"dailyimg" });
                await logSend({report:'daily_stock',channel:'email',status:'ok',total:to.length,ok:to.length,fail:0,detail:'Send now: '+to.length+' recipient(s): '+to.join(', ')});
                out.email={ sent_to:to }; }
            } catch(e){ out.email={ error:String(e.message||e) }; }
            out.whatsapp=await waBlast("WHEELS_WA_DAILY_TEMPLATE","ds_wa","/daily-stock.png","daily","daily_stock","now").catch(e=>({error:String(e.message||e)}));
          } else if (rep==='dp'){
            try {
              const r=await sql`select prod_mail_to, prod_format from wheels_settings where id=1`; const s7=r[0]||{}; const to=(s7.prod_mail_to||[]);
              if(!to.length) out.email={ skipped:"no email recipients saved" };
              else { let attach, html;
                if(s7.prod_format==="pdf"){ attach={ name:"WheelsIndia_Production_"+stamp+".pdf", b64:(await buildWheelsProdPdf()).toString("base64"), contentType:"application/pdf" }; html=`<p>Dear Team,</p><p>Updated Wheels India Production Report as on <b>${nowIST}</b> (PDF attached).</p><p>Bharat Steel (Chennai) Pvt. Ltd.</p>`; }
                else { attach={ name:"WheelsIndia_Production_"+stamp+".png", b64:(await buildWheelsProdPng()).toString("base64"), contentType:"image/png", cid:"prodimg" }; html=`<p>Dear Team,</p><p>Updated Wheels India Production Report as on <b>${nowIST}</b>:</p><img src="cid:prodimg" style="max-width:100%;border:1px solid #d0d7dd"/><p>Bharat Steel (Chennai) Pvt. Ltd.</p>`; }
                await sendWheelsMail(to, [], html, "Updated — Wheels India Production Report — "+nowIST, attach);
                await logSend({report:'production',channel:'email',status:'ok',total:to.length,ok:to.length,fail:0,detail:'Send now: '+to.length+' recipient(s): '+to.join(', ')});
                out.email={ sent_to:to }; }
            } catch(e){ out.email={ error:String(e.message||e) }; }
            out.whatsapp=await waBlast("WHEELS_WA_PROD_TEMPLATE","dp_wa","/wheels-production.png","production","production","none").catch(e=>({error:String(e.message||e)}));
          } else if (rep==='almis'){
            try {
              const recips=await wheelsRecipients(); const to=recipientEmails(recips,'almis_email');
              if(!to.length) out.email={ skipped:"no email recipients saved" };
              else { await almisMail(to, nowIST); await logSend({report:'al_mis',channel:'email',status:'ok',total:to.length,ok:to.length,fail:0,detail:'Send now: '+to.length+' recipient(s): '+to.join(', ')}); out.email={ sent_to:to }; }
            } catch(e){ out.email={ error:String(e.message||e) }; }
            try {
              const recips=await wheelsRecipients(); const nums=recipientMobiles(recips,'almis_wa');
              if(!almisTemplates().length) out.whatsapp={ skipped:"ALMIS_WA_TEMPLATE / AL_WA_TEMPLATE not set on server" };
              else if(!nums.length) out.whatsapp={ skipped:"no recipients ticked for WhatsApp" };
              else { const url=base+"/al-mis-"+Date.now()+".png"; await renderAndCachePng("almis").catch(()=>{});
                const sent=[]; for(const num of nums){ try{ sent.push({num,...await almisWaOne(num,url,almisLabel(),true)}); }catch(e){ sent.push({num,error:String(e.message||e)}); } }
                await logSend({ report:'al_mis', channel:'whatsapp', ...waSummary(sent, nameByMobile(recips)) }); out.whatsapp={ count:nums.length, sent }; }
            } catch(e){ out.whatsapp={ error:String(e.message||e) }; }
          } else if (rep==='al'){
            try {
              const recips=await wheelsRecipients(); const to=recipientEmails(recips,'al_email');
              if(!to.length) out.email={ skipped:"no email recipients saved" };
              else { const png=(await buildAlStockPng()).toString("base64");
                const html=`<p>Dear Team,</p><p>Updated Ashok Leyland stock as on <b>${nowIST}</b>:</p><img src="cid:alimg" style="max-width:100%;border:1px solid #d0d7dd"/><p>Bharat Steel (Chennai) Pvt. Ltd.</p>`;
                await sendWheelsMail(to, [], html, "Updated — BSC Ashok Leyland Stock Report — "+nowIST, { name:"BSC_AshokLeyland_Stock_"+stamp+".png", b64:png, contentType:"image/png", cid:"alimg" });
                await logSend({report:'al_stock',channel:'email',status:'ok',total:to.length,ok:to.length,fail:0,detail:'Send now: '+to.length+' recipient(s): '+to.join(', ')});
                out.email={ sent_to:to }; }
            } catch(e){ out.email={ error:String(e.message||e) }; }
            out.whatsapp=await waBlast("AL_WA_TEMPLATE","al_wa","/al-stock-"+Date.now()+".png","al","al_stock","now").catch(e=>({error:String(e.message||e)}));
          } else if (rep==='pp'){
            const M=await planModel();
            out.email=await planSendUpdatedEmail(req, M).catch(e=>({error:String(e.message||e)}));
            out.whatsapp=await planSendUpdatedWhatsapp(req, M).catch(e=>({error:String(e.message||e)}));
          }
        } catch(e){ return json(res, 500, { error:String(e.message||e) }); }
        return json(res, 200, { ok:true, ...out });
      }
      // Production WhatsApp — daily trigger (CRON_SECRET). Template WHEELS_WA_PROD_TEMPLATE, numbers from prod_wa_to,
      // media = /wheels-production.(png|pdf) per prod_format. Header variable must be named "report".
      if (body.prod_whatsapp) {
        const auth = req.headers.authorization || "";
        if (!process.env.CRON_SECRET) return json(res, 503, { error: "CRON_SECRET not set" });
        if (auth !== "Bearer " + process.env.CRON_SECRET) return json(res, 401, { error: "unauthorized" });
        const tmpl = process.env.WHEELS_WA_PROD_TEMPLATE;
        if (!tmpl) return json(res, 400, { error: "WHEELS_WA_PROD_TEMPLATE not set" });
        // Daily Production on WhatsApp → everyone who ticked its WhatsApp box in Recipients.
        const recips = await wheelsRecipients();
        const nums = recipientMobiles(recips, "dp_wa");
        if (!nums.length) { await logSend({report:'production', channel:'whatsapp', status:'skipped', detail:'no recipients ticked for Daily Production WhatsApp'}); return json(res, 200, { ok: true, skipped: "no whatsapp recipients ticked for Daily Production" }); }
        const base = (process.env.PUBLIC_URL || `https://${req.headers.host}`).replace(/\/$/, "");
        const url = base + "/wheels-production.png?d=" + imgStamp(); // WhatsApp always image (dated to force fresh fetch); email respects the pdf/image toggle
        await renderAndCachePng("production").catch(()=>{}); // pre-build so Meta's image fetch is instant (prevents silent drops)
        const sent = [];
        for (const num of nums) { try { const r = await sendRetry(num, tmpl, [{ name: "report", value: url }]); sent.push({ num, ...(r || { ok: true }) }); } catch (e) { sent.push({ num, error: String(e.message || e) }); } }
        await logSend({ report:'production', channel:'whatsapp', ...waSummary(sent, nameByMobile(recips)) });
        return json(res, 200, { ok: true, url, template: tmpl, sent });
      }
      // Production email — test send (and reused by nothing else). Renders the chosen format and emails it.
      if (body.prod_mail_test) {
        const r7 = await sql`select prod_mail_to, prod_format from wheels_settings where id=1`;
        const s7 = r7[0] || {};
        const to = body.test_to ? [String(body.test_to)] : (s7.prod_mail_to || []);
        if (!to.length) return json(res, 400, { error: "no recipient" });
        const fmtv = (s7.prod_format) || "image";
        const stamp = new Date().toISOString().slice(0,10).replace(/-/g,"");
        let attach, html;
        if (fmtv === "pdf") {
          attach = { name:"WheelsIndia_Production_"+stamp+".pdf", b64:(await buildWheelsProdPdf()).toString("base64"), contentType:"application/pdf" };
          html = "<p>Dear Team,</p><p>Please find attached the Wheels India Production Report (PDF).</p><p>Bharat Steel (Chennai) Pvt. Ltd.</p>";
        } else {
          attach = { name:"WheelsIndia_Production_"+stamp+".png", b64:(await buildWheelsProdPng()).toString("base64"), contentType:"image/png" };
          html = `<p>Dear Team,</p><p>Wheels India Production Report:</p><img src="cid:prodimg" style="max-width:100%;border:1px solid #d0d7dd"/><p>Bharat Steel (Chennai) Pvt. Ltd.</p>`;
          attach.cid = "prodimg";
        }
        await sendWheelsMail(to, [], html, (body.test_to?"[TEST] ":"")+"Wheels India — Production Report — "+new Date().toLocaleDateString("en-IN"), attach);
        return json(res, 200, { ok:true, sent_to:to, format:fmtv });
      }
      // Production WhatsApp — test send from the settings page (no CRON_SECRET)
      if (body.prod_whatsapp_test) {
        const tmpl = process.env.WHEELS_WA_PROD_TEMPLATE;
        if (!tmpl) return json(res, 200, { ok: true, skipped: "WHEELS_WA_PROD_TEMPLATE not set on server" });
        if (!watiBase() || !watiKey()) return json(res, 200, { ok: true, skipped: "WATI not configured on server (need WATI_API_URL + token)" });
        const r6 = await sql`select prod_wa_to, prod_format from wheels_settings where id=1`;
        const s6 = r6[0] || {};
        let num = String(body.prod_wa_test_to || "").trim();
        if (!num) num = (s6.prod_wa_to || []).map(String)[0] || "";
        if (!num) return json(res, 200, { ok: true, skipped: "no test number (enter one or save a number first)" });
        const base = (process.env.PUBLIC_URL || `https://${req.headers.host}`).replace(/\/$/, "");
        const url = base + "/wheels-production.png?d=" + imgStamp(); // WhatsApp always image
        const sent = [];
        try { const r = await send(num, tmpl, [{ name: "report", value: url }]); sent.push({ num, ...(r || { ok: true }) }); } catch (e) { sent.push({ num, error: String(e.message || e) }); }
        return json(res, 200, { ok: true, url, template: tmpl, sent });
      }
      // Production Plan WhatsApp — daily 6:30pm trigger (CRON_SECRET). Template WHEELS_WA_PLAN_TEMPLATE,
      // image header variable "report" = /wheels-plan.png. Numbers = everyone who ticked Production Plan WhatsApp.
      if (body.plan_whatsapp) {
        const auth = req.headers.authorization || "";
        if (!process.env.CRON_SECRET) return json(res, 503, { error: "CRON_SECRET not set" });
        if (auth !== "Bearer " + process.env.CRON_SECRET) return json(res, 401, { error: "unauthorized" });
        const r = await planSendWhatsapp(req, true);   // idempotent: once per working day
        return json(res, r.error ? 500 : 200, { ok: !r.error, ...r });
      }
      // Production Plan email — daily 6:30pm trigger (CRON_SECRET). Emails the plan tables to everyone
      // who ticked Production Plan email in Recipients.
      if (body.plan_mail) {
        const auth = req.headers.authorization || "";
        if (!process.env.CRON_SECRET) return json(res, 503, { error: "CRON_SECRET not set" });
        if (auth !== "Bearer " + process.env.CRON_SECRET) return json(res, 401, { error: "unauthorized" });
        const r = await planSendEmail(req, true);       // idempotent: once per working day
        return json(res, r.error ? 500 : 200, { ok: !r.error, ...r });
      }
      // Production Plan WhatsApp — test send from the settings page (no CRON_SECRET)
      if (body.plan_whatsapp_test) {
        const tmpl = process.env.WHEELS_WA_PLAN_TEMPLATE;
        if (!tmpl) return json(res, 200, { ok: true, skipped: "WHEELS_WA_PLAN_TEMPLATE not set on server" });
        if (!watiBase() || !watiKey()) return json(res, 200, { ok: true, skipped: "WATI not configured on server (need WATI_API_URL + token)" });
        const recips = await wheelsRecipients();
        let num = String(body.plan_wa_test_to || "").trim();
        if (!num) num = recipientMobiles(recips, "pp_wa")[0] || "";
        if (!num) return json(res, 200, { ok: true, skipped: "no test number (enter one or tick someone for Production Plan WhatsApp first)" });
        const base = (process.env.PUBLIC_URL || `https://${req.headers.host}`).replace(/\/$/, "");
        const url = base + "/wheels-plan.png?d=" + imgStamp();
        await renderAndCachePng("plan").catch(()=>{});
        const M = await planModel();
        const params = [{ name: "report", value: url }, { name: "1", value: M.planDate }]; // header image + body {{1}} = processing (next) date
        const sent = [];
        try { const r = await send(num, tmpl, params); sent.push({ num, ...(r || { ok: true }) }); } catch (e) { sent.push({ num, error: String(e.message || e) }); }
        return json(res, 200, { ok: true, url, template: tmpl, sent });
      }
      // Production Plan email — test send from the settings page
      if (body.plan_mail_test) {
        const recips = await wheelsRecipients();
        const to = body.test_to ? [String(body.test_to)] : recipientEmails(recips, "pp_email");
        if (!to.length) return json(res, 400, { error: "no recipient (enter one or tick someone for Production Plan email first)" });
        const html = await buildWheelsPlanHtml();
        await sendWheelsMail(to, [], html, (body.test_to?"[TEST] ":"")+"Wheels India — Production Plan — "+new Date().toLocaleDateString("en-IN"), null);
        return json(res, 200, { ok:true, sent_to:to });
      }
      // Updated Production Plan — manual "Send now" test from the settings page (no CRON_SECRET).
      // Sends the UPDATED-plan WhatsApp + email to a test number/email, bypassing the change check,
      // so you can preview it without raising a real cutting program. Does not touch the daily baseline.
      if (body.plan_update_test) {
        const base = (process.env.PUBLIC_URL || `https://${req.headers.host}`).replace(/\/$/, "");
        const recips = await wheelsRecipients();
        const M = await planModel();
        const out = {};
        // WhatsApp (updated-plan template)
        const tmpl = process.env.WHEELS_WA_UPDATED_PLAN_TEMPLATE;
        let num = String(body.plan_update_test_to || "").trim();
        if (!num) num = recipientMobiles(recips, "pp_wa")[0] || "";
        if (!tmpl) out.whatsapp = { skipped: "WHEELS_WA_UPDATED_PLAN_TEMPLATE not set on server" };
        else if (!watiBase() || !watiKey()) out.whatsapp = { skipped: "WATI not configured on server" };
        else if (!num) out.whatsapp = { skipped: "no test number (enter one or tick someone for Production Plan WhatsApp)" };
        else {
          const url = base + "/wheels-plan.png?d=" + imgStamp();
          try { await renderAndCachePng("plan"); } catch(e){ out.image_error = String(e.message||e); }
          const whenIST = new Date().toLocaleString("en-IN",{ timeZone:"Asia/Kolkata", day:"2-digit", month:"short", year:"numeric", hour:"2-digit", minute:"2-digit", hour12:true });
          const params = [{ name:"report", value:url }, { name:"1", value:whenIST }];
          const sent = [];
          try { const r = await send(num, tmpl, params); sent.push({ num, ...(r || { ok:true }) }); } catch(e){ sent.push({ num, error:String(e.message||e) }); }
          out.whatsapp = { template: tmpl, sent };
        }
        // Email (updated-plan HTML with the red UPDATED banner)
        const toInput = String(body.plan_update_test_email || "").trim();
        const toList = toInput ? [toInput] : recipientEmails(recips, "pp_email");
        if (!toList.length) out.email = { skipped: "no test email (enter one or tick someone for Production Plan email)" };
        else {
          try {
            const html = await buildWheelsPlanHtml(M, true);
            await sendWheelsMail(toList, [], html, "[TEST] Updated Wheels India Production Plan — "+new Date().toLocaleDateString("en-IN"), null);
            out.email = { sent_to: toList };
          } catch(e){ out.email = { error: String(e.message||e) }; }
        }
        return json(res, 200, { ok:true, test:true, plan_count: (M.plan||[]).length, plan_date: M.planDate, ...out });
      }
      // Daily Stock (company-wide) WhatsApp — daily trigger (CRON_SECRET). Goes to Management only.
      // Template WHEELS_WA_DAILY_TEMPLATE (image header, variable "report" = /daily-stock.png).
      if (body.daily_whatsapp) {
        const auth = req.headers.authorization || "";
        if (!process.env.CRON_SECRET) return json(res, 503, { error: "CRON_SECRET not set" });
        if (auth !== "Bearer " + process.env.CRON_SECRET) return json(res, 401, { error: "unauthorized" });
        const tmpl = process.env.WHEELS_WA_DAILY_TEMPLATE || process.env.WHEELS_WA_PROD_TEMPLATE;
        if (!tmpl) return json(res, 400, { error: "WHEELS_WA_DAILY_TEMPLATE not set" });
        // Daily Stock on WhatsApp → everyone who ticked its WhatsApp box in Recipients.
        const recips = await wheelsRecipients();
        const nums = recipientMobiles(recips, "ds_wa");
        if (!nums.length) { await logSend({report:'daily_stock', channel:'whatsapp', status:'skipped', detail:'no recipients ticked for Daily Stock WhatsApp'}); return json(res, 200, { ok: true, skipped: "no whatsapp recipients ticked for Daily Stock" }); }
        const base = (process.env.PUBLIC_URL || `https://${req.headers.host}`).replace(/\/$/, "");
        const url = base + "/daily-stock.png?d=" + imgStamp();
        await renderAndCachePng("daily").catch(()=>{}); // pre-build so Meta's image fetch is instant (prevents silent drops)
        const sent = [];
        for (const num of nums) { try { const r = await sendRetry(num, tmpl, [{ name: "report", value: url }, { name: "1", value: waToday() }]); sent.push({ num, ...(r || { ok: true }) }); } catch (e) { sent.push({ num, error: String(e.message || e) }); } }
        await logSend({ report:'daily_stock', channel:'whatsapp', ...waSummary(sent, nameByMobile(recips)) });
        return json(res, 200, { ok: true, url, template: tmpl, sent });
      }
      // Daily Stock WhatsApp — test send from the settings page (no CRON_SECRET)
      if (body.daily_whatsapp_test) {
        const tmpl = process.env.WHEELS_WA_DAILY_TEMPLATE || process.env.WHEELS_WA_PROD_TEMPLATE;
        if (!tmpl) return json(res, 200, { ok: true, skipped: "WHEELS_WA_DAILY_TEMPLATE not set on server" });
        if (!watiBase() || !watiKey()) return json(res, 200, { ok: true, skipped: "WATI not configured on server (need WATI_API_URL + token)" });
        const rd = await sql`select mgmt_wa_to from wheels_settings where id=1`;
        const sd = rd[0] || {};
        let num = String(body.daily_wa_test_to || "").trim();
        if (!num) num = (sd.mgmt_wa_to || []).map(String)[0] || "";
        if (!num) return json(res, 200, { ok: true, skipped: "no test number (enter one or save a management number first)" });
        const base = (process.env.PUBLIC_URL || `https://${req.headers.host}`).replace(/\/$/, "");
        const url = base + "/daily-stock.png?d=" + imgStamp();
        const sent = [];
        try { const r = await send(num, tmpl, [{ name: "report", value: url }, { name: "1", value: waToday() }]); sent.push({ num, ...(r || { ok: true }) }); } catch (e) { sent.push({ num, error: String(e.message || e) }); }
        return json(res, 200, { ok: true, url, template: tmpl, sent });
      }
      // Daily Stock email — test send from the settings page
      if (body.daily_mail_test) {
        const rd = await sql`select mgmt_mail_to from wheels_settings where id=1`;
        const sd = rd[0] || {};
        const to = body.test_to ? [String(body.test_to)] : (sd.mgmt_mail_to || []);
        if (!to.length) return json(res, 400, { error: "no recipient (enter one or save a management email first)" });
        const stamp = new Date().toISOString().slice(0,10).replace(/-/g,"");
        const png = (await buildDailyStockPng()).toString("base64");
        const html = `<p>Dear Team,</p><p>Company-wide Daily Stock report:</p><img src="cid:dailyimg" style="max-width:100%;border:1px solid #d0d7dd"/><p>Bharat Steel (Chennai) Pvt. Ltd.</p>`;
        const attach = { name:"BSC_DailyStock_"+stamp+".png", b64:png, contentType:"image/png", cid:"dailyimg" };
        await sendWheelsMail(to, [], html, (body.test_to?"[TEST] ":"")+"BSC — Daily Stock Report — "+new Date().toLocaleDateString("en-IN"), attach);
        return json(res, 200, { ok:true, sent_to:to });
      }
      // AL Sales Dashboard (3 graphs) — test email to ANY address typed on the settings page
      if (body.almis_mail_test) {
        const to = String(body.test_to||"").split(/[,; ]+/).map(x=>x.trim()).filter(Boolean);
        if (!to.length) return json(res, 400, { error: "enter an email address" });
        try { await almisMail(to, almisLabel()); return json(res, 200, { ok:true, sent_to:to }); }
        catch(e){ return json(res, 200, { ok:true, error:String(e.message||e) }); }
      }
      // AL Sales Dashboard (3 graphs) — test WhatsApp to ANY number typed on the settings page
      if (body.almis_whatsapp_test) {
        const num = String(body.wa_to||"").trim();
        if (!num) return json(res, 400, { error: "enter a WhatsApp number" });
        if (!almisTemplates().length) return json(res, 200, { ok:true, skipped:"No WhatsApp template set (ALMIS_WA_TEMPLATE or AL_WA_TEMPLATE)" });
        if (!watiBase() || !watiKey()) return json(res, 200, { ok:true, skipped:"WATI not configured on server" });
        const base = (process.env.PUBLIC_URL || `https://${req.headers.host}`).replace(/\/$/, "");
        const url = base + "/al-mis-" + Date.now() + ".png";
        await renderAndCachePng("almis").catch(()=>{});
        try { const r = await almisWaOne(num, url, almisLabel(), false); return json(res, 200, { ok:true, url, sent:[{ num, ...r }] }); }
        catch(e){ return json(res, 200, { ok:true, url, sent:[{ num, error:String(e.message||e) }] }); }
      }
      // Ashok Leyland WhatsApp — test send from the settings page
      if (body.al_whatsapp_test) {
        const tmpl = process.env.AL_WA_TEMPLATE;
        if (!tmpl) return json(res, 200, { ok: true, skipped: "AL_WA_TEMPLATE not set on server" });
        if (!watiBase() || !watiKey()) return json(res, 200, { ok: true, skipped: "WATI not configured on server (need WATI_API_URL + token)" });
        let num = String(body.al_wa_test_to || "").trim();
        if (!num) { const recips = await wheelsRecipients(); num = recipientMobiles(recips, "al_wa")[0] || ""; }
        if (!num) return json(res, 200, { ok: true, skipped: "no test number (enter one or tick an Ashok Leyland WhatsApp recipient first)" });
        const base = (process.env.PUBLIC_URL || `https://${req.headers.host}`).replace(/\/$/, "");
        const url = base + "/al-stock-" + Date.now() + ".png";   // path-level cache-buster (Meta/WATI ignores ?query)
        await renderAndCachePng("al").catch(()=>{});
        const sent = [];
        try { const r = await send(num, tmpl, [{ name: "report", value: url }, { name: "1", value: waToday() }]); sent.push({ num, ...(r || { ok: true }) }); } catch (e) { sent.push({ num, error: String(e.message || e) }); }
        return json(res, 200, { ok: true, url, template: tmpl, sent });
      }
      // Ashok Leyland email — test send from the settings page
      if (body.al_mail_test) {
        const recips = await wheelsRecipients();
        const to = body.test_to ? [String(body.test_to)] : recipientEmails(recips, "al_email");
        if (!to.length) return json(res, 400, { error: "no recipient (enter one or tick an Ashok Leyland email recipient first)" });
        const stamp = new Date().toISOString().slice(0,10).replace(/-/g,"");
        const png = (await buildAlStockPng()).toString("base64");
        const html = `<p>Dear Team,</p><p>Ashok Leyland daily stock at Bharat Steel (Chennai):</p><img src="cid:alimg" style="max-width:100%;border:1px solid #d0d7dd"/><p>Bharat Steel (Chennai) Pvt. Ltd.</p>`;
        const attach = { name:"BSC_AshokLeyland_Stock_"+stamp+".png", b64:png, contentType:"image/png", cid:"alimg" };
        await sendWheelsMail(to, [], html, (body.test_to?"[TEST] ":"")+"BSC — Ashok Leyland Stock Report — "+new Date().toLocaleDateString("en-IN"), attach);
        return json(res, 200, { ok:true, sent_to:to });
      }
      // Ashok Leyland STOCK STATEMENT WhatsApp — test send (reuses the AL image template)
      if (body.al_stmt_whatsapp_test) {
        // sends the statement as a PDF document — needs a WATI template whose HEADER is Document type
        const tmpl = process.env.AL_STMT_WA_DOC_TEMPLATE;
        if (!tmpl) return json(res, 200, { ok: true, skipped: "AL_STMT_WA_DOC_TEMPLATE not set — create a WATI template with a Document (PDF) header and set this env var" });
        if (!watiBase() || !watiKey()) return json(res, 200, { ok: true, skipped: "WATI not configured on server (need WATI_API_URL + token)" });
        let num = String(body.al_wa_test_to || "").trim();
        if (!num) { const recips = await wheelsRecipients(); num = recipientMobiles(recips, "al_wa")[0] || ""; }
        if (!num) return json(res, 200, { ok: true, skipped: "no test number (enter one or tick an Ashok Leyland WhatsApp recipient first)" });
        const base = (process.env.PUBLIC_URL || `https://${req.headers.host}`).replace(/\/$/, "");
        const url = base + "/al-statement-" + Date.now() + ".pdf";
        const params = [{ name: "report", value: url }, { name: "1", value: waToday() }];
        const sent = [];
        try { const r = await send(num, tmpl, params); sent.push({ num, ...(r || { ok: true }) }); }
        catch (e) { sent.push({ num, error: String(e.message || e) }); }
        return json(res, 200, { ok: true, url, template: tmpl, doc: true, sent });
      }
      // Ashok Leyland STOCK STATEMENT email — test send
      if (body.al_stmt_mail_test) {
        const recips = await wheelsRecipients();
        const to = body.test_to ? [String(body.test_to)] : recipientEmails(recips, "al_email");
        if (!to.length) return json(res, 400, { error: "no recipient (enter one or tick an Ashok Leyland email recipient first)" });
        const stamp = new Date().toISOString().slice(0,10).replace(/-/g,"");
        const pdf = (await buildAlStmtPdf()).toString("base64");
        const html = `<p>Dear Team,</p><p>Please find attached the Ashok Leyland in-house stock statement — each coil tracked GRPO (received) → production (cut to sheets/plates) → sales, with balance, aging and status.</p><p>Bharat Steel (Chennai) Pvt. Ltd.</p>`;
        const attach = { name:"Ashok_Leyland_Stock_Statement_"+stamp+".pdf", b64:pdf, contentType:"application/pdf" };
        await sendWheelsMail(to, [], html, (body.test_to?"[TEST] ":"")+"BSC — Ashok Leyland Stock Statement — "+new Date().toLocaleDateString("en-IN"), attach);
        return json(res, 200, { ok:true, sent_to:to });
      }
      // update only the keys provided (settings save and WIP save are separate posts)
      if (Array.isArray(body.mail_to)) await sql`update wheels_settings set mail_to=${body.mail_to} where id=1`;
      if (Array.isArray(body.mail_cc)) await sql`update wheels_settings set mail_cc=${body.mail_cc} where id=1`;
      if (typeof body.send_time === "string") await sql`update wheels_settings set send_time=${body.send_time} where id=1`;
      if (typeof body.enabled === "boolean") await sql`update wheels_settings set enabled=${body.enabled} where id=1`;
      if (typeof body.mail_subject === "string") await sql`update wheels_settings set mail_subject=${body.mail_subject} where id=1`;
      if (typeof body.mail_body === "string") await sql`update wheels_settings set mail_body=${body.mail_body} where id=1`;
      if (Array.isArray(body.wip)) await sql`update wheels_settings set wip=${body.wip.map(String)} where id=1`;
      if (Array.isArray(body.wa_to)) await sql`update wheels_settings set wa_to=${body.wa_to.map(String)} where id=1`;
      if (typeof body.wa_enabled === "boolean") await sql`update wheels_settings set wa_enabled=${body.wa_enabled} where id=1`;
      if (Array.isArray(body.prod_mail_to)) await sql`update wheels_settings set prod_mail_to=${body.prod_mail_to.map(String)} where id=1`;
      if (Array.isArray(body.prod_wa_to)) await sql`update wheels_settings set prod_wa_to=${body.prod_wa_to.map(String)} where id=1`;
      if (typeof body.prod_enabled === "boolean") await sql`update wheels_settings set prod_enabled=${body.prod_enabled} where id=1`;
      if (body.prod_format==="pdf"||body.prod_format==="image") await sql`update wheels_settings set prod_format=${body.prod_format} where id=1`;
      if (Array.isArray(body.holidays)) await sql`update wheels_settings set holidays=${body.holidays.map(s=>String(s).slice(0,10)).filter(s=>/^\d{4}-\d{2}-\d{2}$/.test(s))} where id=1`;
      if (Array.isArray(body.mgmt_mail_to)) await sql`update wheels_settings set mgmt_mail_to=${body.mgmt_mail_to.map(String)} where id=1`;
      if (Array.isArray(body.mgmt_wa_to)) await sql`update wheels_settings set mgmt_wa_to=${body.mgmt_wa_to.map(String)} where id=1`;
      if (typeof body.mgmt_enabled === "boolean") await sql`update wheels_settings set mgmt_enabled=${body.mgmt_enabled} where id=1`;
      // test send: render from the last CSV and email to the given address (or configured To)
      if (body.send) {
        const rows = await sql`select mail_to, mail_cc from wheels_settings where id=1`;
        const s2 = rows[0] || {};
        const wipSet = new Set();   // WIP exclusion removed — all stock is shown
        const base = (process.env.PUBLIC_URL || `https://${req.headers.host}`).replace(/\/$/, "");
        const note = typeof body.mail_body === "string" ? body.mail_body : (s2.mail_body||"");
        const { html, gb, gq, rows: wrows } = await renderWheelsHtml(base, wipSet, note);
        const to = body.test_to ? [String(body.test_to)] : (s2.mail_to||[]);
        const cc = body.test_to ? [] : (s2.mail_cc||[]);
        if (!to.length) return json(res, 400, { error: "no recipient" });
        const baseSubj = (body.mail_subject || s2.mail_subject || "BSC — Wheels India Job Work Stock Statement — " + new Date().toLocaleDateString("en-IN"));
        const subj = (body.test_to ? "[TEST] " : "") + baseSubj;
        let attach = null, attachErr = null;
        try {
          const xlsxB64 = await buildWheelsXlsx(wrows);
          attach = { name: "WheelsIndia_Stock_" + new Date().toISOString().slice(0,10).replace(/-/g,"") + ".xlsx", b64: xlsxB64 };
        } catch(e){ attachErr = String(e.message||e); }
        await sendWheelsMail(to, cc, html, subj, attach);
        await sql`update wheels_settings set updated_at=now() where id=1`;
        return json(res, 200, { ok: true, sent_to: to, items: gb, mt: Number(gq.toFixed(3)), attached: !!attach, attach_error: attachErr });
      }
      await sql`update wheels_settings set updated_at=now() where id=1`;
      return json(res, 200, { ok: true });
    }
    const rows = await sql`select mail_to, mail_cc, send_time, enabled, wip, mail_subject, mail_body, wa_to, wa_enabled, prod_mail_to, prod_wa_to, prod_enabled, prod_format, holidays, mgmt_mail_to, mgmt_wa_to, mgmt_enabled from wheels_settings where id=1`;
    const s = rows[0] || {};
    return json(res, 200, {
      mail_to: s.mail_to || [], mail_cc: s.mail_cc || [],
      send_time: s.send_time || "09:30", enabled: s.enabled !== false,
      wip: s.wip || [], mail_subject: s.mail_subject || "", mail_body: s.mail_body || "",
      wa_to: s.wa_to || [], wa_enabled: s.wa_enabled !== false,
      prod_mail_to: s.prod_mail_to || [], prod_wa_to: s.prod_wa_to || [],
      prod_enabled: s.prod_enabled !== false, prod_format: s.prod_format || "image",
      holidays: s.holidays || [],
      mgmt_mail_to: s.mgmt_mail_to || [], mgmt_wa_to: s.mgmt_wa_to || [], mgmt_enabled: s.mgmt_enabled !== false,
      recipients: await wheelsRecipients()
    });
  }catch(e){
    return json(res, 500, { error: String(e.message || e) });
  }
}


// wheels-mail.js — render the branded statement from the last-pushed CSV and send via Graph.
function wheelsFormOf(n){ n=(n||"").toUpperCase();
  if(n.includes("SCRAP"))return "SCRAP";
  if(n.includes("BLANK")||n.includes("FLAT")||n.includes("STRIP"))return "STRIP";
  if(n.includes("PLATE"))return "PLATE";
  if(n.includes("COIL"))return "COIL"; return "OTHER"; }
// Approximate number of pieces: weight / per-piece weight (T x W x L x steel density
// 7850 kg/m3). Dimensioned items (plate/strip) are calculated; coils/scrap/end-bits
// without a usable length fall back to the batch count. Always approximate.
function wheelsPieces(x){
  const T=parseFloat(x.Thick), W=parseFloat(x.Width), L=parseFloat(x.Length), q=parseFloat(x.Quantity)||0;
  if(q<=0) return 0;
  if(T>0 && W>0 && L>0){ const pw=T*W*L*7.85e-9; if(pw>0) return Math.max(1, Math.round(q/pw)); }
  return Math.max(1, parseInt(x.BatchCount)||1);
}
function parseCsvSrv(t){ if(!t)return[]; if(t.charCodeAt(0)===0xFEFF)t=t.slice(1);
  const rows=[];let row=[],cur="",q=false;
  for(let i=0;i<t.length;i++){const c=t[i];
    if(q){if(c==='"'){if(t[i+1]==='"'){cur+='"';i++;}else q=false;}else cur+=c;}
    else{if(c==='"')q=true;else if(c===",")row.push(cur),cur="";else if(c==="\n")row.push(cur),rows.push(row),row=[],cur="";else if(c==="\r"){}else cur+=c;}}
  if(cur!==""||row.length){row.push(cur);rows.push(row);}
  const h=rows.shift().map(x=>x.trim());
  return rows.filter(r=>r.length>1).map(r=>{const o={};h.forEach((k,i)=>o[k]=(r[i]??"").trim());return o;}); }
function dimS(v){ const n=parseFloat(v); return isNaN(n)?"":(""+ +n.toFixed(2)); }
function lenS(v){ const n=parseFloat(v); return (n&&n>0)?(""+ +n.toFixed(0)):"—"; }
function esc2(s){ return String(s??"").replace(/[&<>]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;"}[c])); }
// Row sort per section. Coil Stock → Aging (days) desc, tie-break by Thickness desc.
// Other sections (Plate/Strip) keep quantity-desc.
function ageThresh(form){ return form==="STRIP"?3 : (form==="COIL"||form==="COIL_NP")?45 : form==="ENDBIT"?10 : 5; }  // red when Aging >= : Strip 3, Coil 45, Plate-End Bit 10, Plate 5
function wheelsSortCmp(formKey){
  const num=v=>{const n=parseFloat(v);return isNaN(n)?0:n;};
  // Every section: oldest material first (Aging descending), then thicker, then larger qty.
  return (a,b)=>(num(b.AgeDays)-num(a.AgeDays))||(num(b.Thick)-num(a.Thick))||(b.Quantity-a.Quantity);
}

async function renderWheelsHtml(baseUrl, wipSet, note){
  const DATA_BASE = process.env.DATA_BASE || "https://raw.githubusercontent.com/BSC23609/bsc-stock-data/main";
  const csvRes = await fetch(DATA_BASE + "/wheels_stock.csv?t=" + Date.now());
  const rows = parseCsvSrv(csvRes.ok ? await csvRes.text() : "").map(r=>((()=>{const o={...r, Quantity:parseFloat(r.Quantity)||0, form:wheelsFormOf(r.ItemName)}; if(o.form==="PLATE"&&!(parseFloat(o.Length)>0))o.form="ENDBIT"; if((r.WhsCode||"")==="51")o.form="COIL_NP"; return o;})()))
    .filter(r=>!wipSet.has(String(r.BatchNum)))
    .filter(r=>!(((r.form==="PLATE"||r.form==="ENDBIT")&&r.Quantity<0.1)||(r.form==="STRIP"&&r.Quantity<0.011))); // plate <0.1 MT, strip <0.011 MT not listed
  const SEC=[["PLATE","Plate Stock","#0e7a4b"],["ENDBIT","Plate-End Bit","#5b6670"],["STRIP","Strip Stock","#b5651d"],["SCRAP","Strip-End Bit","#8a1c1c"],["COIL","Coil Stock","#1367a6"],["COIL_NP","Coil Stock (without Packing Slip)","#7a4f1c"]]; // plate, end-bit, strip, coil
  let body="", gb=0, gq=0;
  for(const [k,t,c] of SEC){
    const rs=rows.filter(r=>r.form===k).sort(wheelsSortCmp(k)); if(!rs.length)continue;
    const tq=rs.reduce((a,r)=>a+r.Quantity,0); gb+=rs.length; gq+=tq;
    const pcs=rs.reduce((a,r)=>a+wheelsPieces(r),0);
    body+=`<tr><td colspan="10" style="background:${c};color:#fff;font-weight:700;padding:7px 10px;font-size:13px">${t}</td></tr>`+
      `<tr style="background:#eef3f7"><th>#</th><th>Mill</th><th>Grade</th><th>Thk</th><th>Width</th><th>Length</th><th>Coil / Batch No</th><th>Qty (MT)</th><th>No. of pcs</th><th>Aging (d)</th></tr>`;
    rs.forEach((x,i)=>{ const mill=(x.ItemName||"").split(" ")[0];
      const bc=(+x.BatchCount>1)?` <span style="color:#999">(${x.BatchCount} batches)</span>`:"";
      const old=(parseInt(x.AgeDays)||0)>=ageThresh(k);   // Plate only: 5 days and older -> red AGING CELL only
      const ageS=old?'text-align:center;color:#fff;font-weight:700;background:#b00020':'text-align:center;color:#888';
      body+=`<tr><td style="text-align:center;color:#888">${i+1}</td><td style="text-align:center">${esc2(mill)}</td><td style="text-align:center">${esc2(x.Grade)}</td><td style="text-align:center">${dimS(x.Thick)}</td><td style="text-align:center">${dimS(x.Width)}</td><td style="text-align:center">${k==="ENDBIT"?"EB":lenS(x.Length)}</td><td style="text-align:center;font-family:monospace;font-size:11px">${esc2(x.CoilNo||x.BatchNum)}${bc}</td><td style="text-align:center;font-weight:600">${x.Quantity.toFixed(3)}</td><td style="text-align:center">${wheelsPieces(x)}</td><td style="${ageS}">${esc2(x.AgeDays)}</td></tr>`; });
    body+=`<tr><td colspan="7" style="text-align:right;font-weight:700;padding:6px 10px;border-top:2px solid #333">${t} total</td><td style="text-align:center;font-weight:700;border-top:2px solid #333">${tq.toFixed(3)}</td><td style="text-align:center;font-weight:700;border-top:2px solid #333">${pcs}</td><td style="border-top:2px solid #333"></td></tr>`;
  }
  const asof=new Date().toLocaleString("en-IN",{timeZone:"Asia/Kolkata",day:"2-digit",month:"short",year:"numeric",hour:"2-digit",minute:"2-digit"});
  const noteHtml = note && note.trim() ? `<div style="padding:14px 22px 0;font-size:13px;color:#222;line-height:1.6">${esc2(note).replace(/\n/g,"<br>")}</div>` : "";
  const html=`<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><style>@media only screen and (max-width:600px){.wk-tbl{font-size:10px !important}.wk-tbl th,.wk-tbl td{padding:2px 3px !important}.wk-pad{padding:12px 8px 4px !important}.wk-hd{padding:12px 12px !important}}</style></head><body style="margin:0;padding:0;background:#fff;-webkit-text-size-adjust:100%">`+
    `<div style="font-family:Arial,Helvetica,sans-serif;color:#1a1a1a;max-width:920px;width:100%;margin:auto;border:1px solid #d0d7dd;box-sizing:border-box">
    <div style="background:#0e2a47;color:#fff;padding:16px 22px;text-align:center"><div style="font-size:18px;font-weight:700">Job Work Stock Statement - Wheels India</div></div>
    <div style="text-align:center;padding:14px 22px;background:#f7f9fb;border-bottom:1px solid #e3e8ec"><span style="display:inline-block;background:#0e2a47;color:#fff;padding:8px 24px;border-radius:5px;font-weight:700;font-size:19px">As on: ${asof}</span></div>
    <div class="wk-pad" style="padding:14px 22px 4px;overflow-x:auto;-webkit-overflow-scrolling:touch"><table class="wk-tbl" style="width:100%;border-collapse:collapse;font-size:12px">${body}</table></div>
    <div style="margin:14px 22px;padding:12px 16px;background:#0e2a47;color:#fff;border-radius:5px;display:flex;justify-content:space-between;font-size:15px;font-weight:700"><span>TOTAL MATERIAL HELD</span><span>${gb} items &middot; ${gq.toFixed(3)} MT</span></div>
    <div style="margin:0 22px 14px;padding:9px 13px;background:#fff8e1;border:1px solid #f0dc9a;color:#6b5200;font-size:11px;border-radius:5px">Plates currently under process (awaiting shearing) are excluded from this statement.</div>
    <div style="margin:0 22px 10px;font-size:10px;color:#777;font-style:italic">*The number of pieces shown is an approximate, calculated value and may vary slightly (plus or minus).</div>
    <div style="padding:6px 22px;font-size:9px;color:#aaa;font-style:italic">Computer generated Statement - may contain mistakes</div><div style="padding:16px 22px;font-size:11px;color:#667;border-top:1px solid #e3e8ec;line-height:1.6"><b>Bharat Steel (Chennai) Pvt. Ltd.</b> &middot; No.147, Survey No.133, Thirunilai Village, Ponneri Taluk, Chennai 600103 &middot; 044 6791 7800 &middot; info@bharatsteels.in<br>System-generated statement of your material held at BSC as on the date/time shown.</div></div></body></html>`;
  return { html, gb, gq, rows };
}

async function buildWheelsXlsx(rows){
  let XLSX;
  try { XLSX = await import("xlsx"); } catch(e){ throw new Error("xlsx module not available on server: "+e.message); }
  const SEC=[["PLATE","Plate Stock"],["ENDBIT","Plate-End Bit"],["STRIP","Strip Stock"],["SCRAP","Strip-End Bit"],["COIL","Coil Stock"],["COIL_NP","Coil Stock (without Packing Slip)"]]; // plate, end-bit, strip, strip-end-bit, coil, coil-no-packing
  const aoa=[["BHARAT STEEL (CHENNAI) PRIVATE LIMITED"],
             ["Job Work Stock Statement - Wheels India"],
             ["As on: "+new Date().toLocaleString("en-IN",{timeZone:"Asia/Kolkata"})],
             []];
  const hdr=["#","Mill","Grade","Thk","Width","Length","Coil / Batch No","Mother Coil","Qty (MT)","No. of pcs","Aging (d)"];
  let gGrand=0, secRanges=[];
  for(const [k,t] of SEC){
    const rs=rows.filter(r=>r.form===k).sort(wheelsSortCmp(k)); if(!rs.length)continue;
    const tq=rs.reduce((a,r)=>a+r.Quantity,0); gGrand+=tq;
    const pcs=rs.reduce((a,r)=>a+wheelsPieces(r),0);
    aoa.push([t]);
    aoa.push(hdr);
    rs.forEach((x,i)=>{ const mill=(x.ItemName||"").split(" ")[0];
      const T=parseFloat(x.Thick), W=parseFloat(x.Width), L=parseFloat(x.Length);
      aoa.push([i+1, mill, x.Grade, isNaN(T)?"":T, isNaN(W)?"":W, (k==="ENDBIT"?"EB":(L>0?L:"")), (x.CoilNo||x.BatchNum), (x.Mothercoil||"-"), Number(x.Quantity.toFixed(3)), wheelsPieces(x), x.AgeDays?parseInt(x.AgeDays):""]); });
    aoa.push(["","","","","","","","",Number(tq.toFixed(3)),pcs,""]);
    aoa.push([]);
  }
  aoa.push(["TOTAL MATERIAL HELD","","","","","","","",Number(gGrand.toFixed(3)),"",""]);
  aoa.push([]);
  aoa.push(["*The number of pieces shown is an approximate, calculated value and may vary slightly (plus or minus)."]);
  aoa.push(["System generated statement - might have mistakes"]);
  const ws=XLSX.utils.aoa_to_sheet(aoa);
  ws["!cols"]=[{wch:4},{wch:10},{wch:16},{wch:7},{wch:8},{wch:9},{wch:22},{wch:22},{wch:11},{wch:10},{wch:7}];
  const wb=XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb,ws,"Stock Statement");
  return XLSX.write(wb,{type:"base64",bookType:"xlsx"});
}
// Fetch + filter the current Wheels India stock rows from the data repo (shared by PDF/XLSX).
async function wheelsRows(){
  const DATA_BASE = process.env.DATA_BASE || "https://raw.githubusercontent.com/BSC23609/bsc-stock-data/main";
  const csvRes = await fetch(DATA_BASE + "/wheels_stock.csv?t=" + Date.now());
  return parseCsvSrv(csvRes.ok ? await csvRes.text() : "").map(r=>((()=>{const o={...r, Quantity:parseFloat(r.Quantity)||0, form:wheelsFormOf(r.ItemName)}; if(o.form==="PLATE"&&!(parseFloat(o.Length)>0))o.form="ENDBIT"; if((r.WhsCode||"")==="51")o.form="COIL_NP"; return o;})()))
    .filter(r=>!(((r.form==="PLATE"||r.form==="ENDBIT")&&r.Quantity<0.1)||(r.form==="STRIP"&&r.Quantity<0.011))); // plate <0.1 MT, strip <0.011 MT not listed
}
// Build the statement as a PDF (same sections/columns as the email). Pure pdfkit,
// no headless browser — safe on Vercel Hobby. Served at /api/wheels?fmt=pdf (and /wheels.pdf).
async function buildWheelsPdf(){
  let PDFDocument;
  try { PDFDocument = (await import("pdfkit")).default; } catch(e){ throw new Error("pdfkit module not available on server: "+e.message); }
  const rows = await wheelsRows();
  const SECDEF = {
    COIL:  ["Coil Stock","#1367a6"],
    COIL_NP:["Coil Stock (without Packing Slip)","#7a4f1c"],
    PLATE: ["Plate Stock","#0e7a4b"],
    ENDBIT:["Plate-End Bit","#5b6670"],
    STRIP: ["Strip Stock","#b5651d"],
    SCRAP: ["Strip-End Bit","#8a1c1c"]
  };
  // Page 1 = WIP / FG (plate + strip + scrap) ; Page 2 = Coil Stock (WH45 + WH51 no-packing)
  const PAGES = [
    { title:"WIP / FG Stock", forms:["PLATE","ENDBIT","STRIP","SCRAP"] },
    { title:"Coil Stock",     forms:["COIL","COIL_NP"] }
  ];

  const doc = new PDFDocument({ size:"A4", margin:28 });
  const chunks=[]; doc.on("data",c=>chunks.push(c));
  const done = new Promise(r=>doc.on("end",r));

  const L=28, R=567, W=R-L;                        // A4 = 595pt wide, 28pt margins
  const cols=[
    {k:"n",   t:"#",              w:22, a:"center"},
    {k:"mill",t:"Mill",           w:50, a:"center"},
    {k:"grade",t:"Grade",         w:92, a:"left"},
    {k:"thk", t:"Thk",            w:38, a:"center"},
    {k:"wid", t:"Width",          w:44, a:"center"},
    {k:"len", t:"Length",         w:48, a:"center"},
    {k:"coil",t:"Coil / Batch No",w:118,a:"left"},
    {k:"qty", t:"Qty (MT)",       w:56, a:"right"},
    {k:"pcs", t:"No. of pcs",     w:44, a:"center"},
    {k:"age", t:"Aging",          w:34, a:"center"}
  ];
  const sumW=cols.reduce((a,c)=>a+c.w,0), scale=W/sumW; let cx=L;
  cols.forEach(c=>{ c.w=c.w*scale; c.x=cx; cx+=c.w; });
  const qtyCol=cols.find(c=>c.k==="qty");

  const asof=new Date().toLocaleString("en-IN",{timeZone:"Asia/Kolkata",day:"2-digit",month:"short",year:"numeric",hour:"2-digit",minute:"2-digit"});
  const rowH=13.5, headH=15;
  let y=28;

  function drawHeadRow(){
    doc.rect(L,y,W,headH).fill("#eef3f7");
    doc.fillColor("#1a2a3a").font("Helvetica-Bold").fontSize(7.5);
    cols.forEach(c=>doc.text(c.t, c.x+2, y+4, {width:c.w-4, align:c.a, lineBreak:false}));
    y+=headH;
  }
  function ensure(h){ if(y+h>812){ doc.addPage(); y=28; return true; } return false; }

  function drawBrandHeader(pageTitle){
    y=28;
    doc.rect(L,y,W,30).fill("#0e2a47");
    doc.fillColor("#fff").font("Helvetica-Bold").fontSize(14).text("Job Work Stock Statement - Wheels India", L, y+8, {width:W, align:"center"});
    y+=38;
    doc.font("Helvetica-Bold").fontSize(13).fillColor("#0e7a4b").text("As on: "+asof, L, y, {width:W, align:"center"});
    y+=24;
    doc.rect(L,y,W,20).fill("#0e2a47");
    doc.fillColor("#fff").font("Helvetica-Bold").fontSize(11).text(pageTitle, L+8, y+5, {lineBreak:false});
    y+=26;
  }

  function drawSection(form){
    const [t,hex]=SECDEF[form];
    const rs=rows.filter(r=>r.form===form).sort(wheelsSortCmp(form));
    if(!rs.length) return { n:0, q:0 };
    const tq=rs.reduce((a,r)=>a+r.Quantity,0);
    ensure(16+headH+rowH*2);
    doc.rect(L,y,W,16).fill(hex);
    doc.fillColor("#fff").font("Helvetica-Bold").fontSize(9).text(t, L+8, y+4, {lineBreak:false});
    y+=16;
    drawHeadRow();
    rs.forEach((x,i)=>{
      if(ensure(rowH)) drawHeadRow();
      const old=(parseInt(x.AgeDays)||0)>=ageThresh(form); // Plate only: 5 days and older -> red AGING CELL only
      if(i%2){ doc.rect(L,y,W,rowH).fill("#f7fafc"); }
      const ageCol=cols.find(c=>c.k==="age");
      if(old && ageCol){ doc.rect(ageCol.x,y,ageCol.w,rowH).fill("#b00020"); } // red shade only on the Aging cell
      doc.fontSize(7.5);
      const mill=(x.ItemName||"").split(" ")[0];
      const vals={ n:String(i+1), mill, grade:x.Grade||"", thk:dimS(x.Thick), wid:dimS(x.Width), len:(form==="ENDBIT"?"EB":lenS(x.Length)), coil:(x.CoilNo||x.BatchNum||""), qty:x.Quantity.toFixed(3), pcs:String(wheelsPieces(x)), age:(x.AgeDays||"") };
      cols.forEach(c=>{ const redC=old&&c.k==="age"; doc.fillColor(redC?"#fff":"#222").font(redC?"Helvetica-Bold":"Helvetica").text(String(vals[c.k]), c.x+2, y+3.3, {width:c.w-4, align:c.a, lineBreak:false, ellipsis:true}); });
      y+=rowH;
    });
    ensure(rowH+4);
    doc.moveTo(L,y).lineWidth(1).lineTo(R,y).strokeColor("#333").stroke();
    doc.fillColor("#000").font("Helvetica-Bold").fontSize(8);
    doc.text(t+" total", L, y+3, {width:qtyCol.x-L-4, align:"right", lineBreak:false});
    doc.text(tq.toFixed(3), qtyCol.x+2, y+3, {width:qtyCol.w-4, align:"right", lineBreak:false});
    y+=rowH+8;
    return { n:rs.length, q:tq };
  }

  function pageTotal(label, n, q){
    ensure(30);
    doc.rect(L,y,W,22).fill("#0e2a47");
    doc.fillColor("#fff").font("Helvetica-Bold").fontSize(10).text(label, L+10, y+6, {lineBreak:false});
    doc.text(n+" items · "+q.toFixed(3)+" MT", L, y+6, {width:W-10, align:"right"});
    y+=30;
  }

  function footerNote(){
    ensure(26);
    doc.fillColor("#6b5200").font("Helvetica").fontSize(7).text("Plates currently under process (awaiting shearing) are excluded from this statement.", L, y, {width:W});
    y+=10;
    doc.fillColor("#777").font("Helvetica-Oblique").fontSize(7).text("*The number of pieces shown is an approximate, calculated value and may vary slightly (plus or minus).", L, y, {width:W});
    y+=11;
    doc.fillColor("#999").font("Helvetica-Oblique").fontSize(6.5).text("System generated statement - might have mistakes.  Bharat Steel (Chennai) Pvt. Ltd. · No.147, Survey No.133, Thirunilai Village, Ponneri Taluk, Chennai 600103 · 044 6791 7800 · info@bharatsteels.in", L, y, {width:W});
  }

  PAGES.forEach((pg, idx)=>{
    if(idx>0) doc.addPage();
    drawBrandHeader(pg.title);
    let pn=0, pq=0;
    pg.forms.forEach(f=>{ const r=drawSection(f); pn+=r.n; pq+=r.q; });
    pageTotal(pg.title+" — Total", pn, pq);
    footerNote();
  });

  doc.end();
  await done;
  return Buffer.concat(chunks);
}
// Stock statement as a PNG (for the WhatsApp image header). Same sections/columns as the PDF/email.
function wheelsStockSvg(rows, asof){
  const L=16;
  const SEC=[["PLATE","Plate Stock","#0e7a4b"],["ENDBIT","Plate-End Bit","#5b6670"],["STRIP","Strip Stock","#b5651d"],["SCRAP","Strip-End Bit","#8a1c1c"],["COIL","Coil Stock","#1367a6"],["COIL_NP","Coil Stock (without Packing Slip)","#7a4f1c"]];
  // content-sized columns (no stretch-to-fill) so the image stays compact on a phone
  const cols=[{k:"n",t:"#",w:22,a:"c"},{k:"mill",t:"Mill",w:52,a:"c"},{k:"grade",t:"Grade",w:54,a:"l"},{k:"thk",t:"Thk",w:40,a:"c"},{k:"wid",t:"Width",w:44,a:"c"},{k:"len",t:"Length",w:46,a:"c"},{k:"coil",t:"Coil / Batch No",w:142,a:"l"},{k:"qty",t:"Qty (MT)",w:64,a:"r"},{k:"pcs",t:"No. of pcs",w:58,a:"c"},{k:"age",t:"Aging",w:38,a:"c"}];
  let cx=L; cols.forEach(c=>{ c.x=cx; cx+=c.w; });
  const W=cx+L, R=W-L;
  const qtyCol=cols.find(c=>c.k==="qty");
  const els=[];
  const rect=(x,y,w,h,f)=>els.push(`<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="${f}"/>`);
  const txt=(x,y,s,o={})=>els.push(`<text x="${x}" y="${y}" font-family="DejaVu Sans" font-size="${o.size||9}"${o.bold?' font-weight="bold"':''} fill="${o.fill||'#222'}" text-anchor="${o.anchor||'start'}">${esc2(s)}</text>`);
  const put=(c,y,s,o)=>{ if(c.a==="r") txt(c.x+c.w-5,y,s,{...o,anchor:"end"}); else if(c.a==="c") txt(c.x+c.w/2,y,s,{...o,anchor:"middle"}); else txt(c.x+5,y,s,{...o,anchor:"start"}); };
  let y=0;
  rect(0,0,W,44,"#0e2a47");
  txt(W/2,28,"Job Work Stock Statement - Wheels India",{size:18,bold:true,fill:"#fff",anchor:"middle"});
  y=44;
  els.push(`<text x="${W/2}" y="${y+20}" font-family="DejaVu Sans" font-size="15" font-weight="bold" fill="#0e7a4b" text-anchor="middle">As on: ${esc2(asof)}</text>`);
  y+=34;
  const GC="#c4d0da"; const colXs=cols.map(c=>c.x).concat(R);
  function grid(rowYs){ const lft=colXs[0],rgt=colXs[colXs.length-1],top=rowYs[0],bot=rowYs[rowYs.length-1];
    rowYs.forEach(yy=>rect(lft,yy,rgt-lft,1,GC)); colXs.forEach(xx=>rect(xx,top,1,bot-top,GC)); }
  let gb=0, gq=0;
  for(const [form,title,hex] of SEC){
    const rs=rows.filter(r=>r.form===form).sort(wheelsSortCmp(form));
    if(!rs.length) continue;
    const tq=rs.reduce((a,r)=>a+r.Quantity,0); gb+=rs.length; gq+=tq;
    rect(L,y,R-L,23,hex); txt(L+8,y+16,title,{size:13,bold:true,fill:"#fff"}); y+=23;
    const rowYs=[y];
    rect(L,y,R-L,21,"#eef3f7"); cols.forEach(c=>put(c,y+14,c.t,{size:10,bold:true,fill:"#1a2a3a"})); y+=21; rowYs.push(y);
    const rH=19;
    rs.forEach((xr,i)=>{ const old=(parseInt(xr.AgeDays)||0)>=ageThresh(form);   // Plate only: 5 days and older -> red AGING CELL only
      if(i%2) rect(L,y,R-L,rH,"#f7fafc");
      const ageCol=cols.find(c=>c.k==="age");
      if(old && ageCol) rect(ageCol.x,y,ageCol.w,rH,"#b00020");   // red shade only on the Aging cell
      const mill=(xr.ItemName||"").split(" ")[0];
      const v={n:String(i+1),mill,grade:xr.Grade||"",thk:dimS(xr.Thick),wid:dimS(xr.Width),len:(form==="ENDBIT"?"EB":lenS(xr.Length)),coil:(xr.CoilNo||xr.BatchNum||""),qty:xr.Quantity.toFixed(3),pcs:String(wheelsPieces(xr)),age:(xr.AgeDays||"")};
      cols.forEach(c=>{ const redC=old&&c.k==="age"; put(c,y+13,String(v[c.k]),{size:10,fill:redC?"#fff":"#222",bold:redC}); }); y+=rH; rowYs.push(y); });
    rect(L,y,R-L,21,"#e7eef4"); txt(qtyCol.x-6,y+14,title+" total",{size:10.5,bold:true,fill:"#1a2233",anchor:"end"}); put(qtyCol,y+14,tq.toFixed(3),{size:10.5,bold:true,fill:"#1a2233"}); y+=21; rowYs.push(y);
    grid(rowYs);
    y+=4;
  }
  rect(L,y,R-L,27,"#0e2a47"); txt(L+10,y+18,"TOTAL MATERIAL HELD",{size:13,bold:true,fill:"#fff"}); txt(R-8,y+18,gb+" items · "+gq.toFixed(3)+" MT",{size:13,bold:true,fill:"#fff",anchor:"end"}); y+=36;
  txt(L,y,"*The number of pieces shown is an approximate, calculated value and may vary slightly (plus or minus).",{size:9,fill:"#777"}); y+=14;
  txt(L,y,"System generated statement - might have mistakes.  Bharat Steel (Chennai) Pvt. Ltd. · info@bharatsteels.in",{size:9.5,fill:"#999"}); y+=10;
  const H=y+6;
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}"><rect width="${W}" height="${H}" fill="#ffffff"/>${els.join("")}</svg>`;
}
async function buildWheelsStockPng(){
  let Resvg; try{ Resvg=(await import("@resvg/resvg-js")).Resvg; }catch(e){ throw new Error("resvg-js not available on server: "+e.message); }
  const ff=prodFontFiles();
  const rows=await wheelsRows();
  const asof=new Date().toLocaleString("en-IN",{timeZone:"Asia/Kolkata",day:"2-digit",month:"short",year:"numeric",hour:"2-digit",minute:"2-digit"});
  const M=await planModel();                       // Production Plan (today) on top, stock below
  const svg=wheelsPlanStockSvg(M, rows, asof);
  const r=new Resvg(svg, { fitTo:{ mode:"zoom", value:2 }, font:{ fontFiles:ff, loadSystemFonts: ff.length===0, defaultFontFamily:"DejaVu Sans" }, background:"#ffffff" });
  return Buffer.from(r.render().asPng());
}
// ================= Wheels India PRODUCTION report (machine-wise, 3 sections) =================
// Machines (MDS) in display order.
const PROD_MACHS=[
  {code:"MACHINE02 (MDS)", name:"CTL 01-06 MM (MDS)"},
  {code:"MACHINE01 (MDS)", name:"CTL 6-25 MM (MDS)"},
  {code:"MACHINE15 (MDS)", name:"Shearing 06-25 MM (MDS)"}
];
const PROD_MON=["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
async function wheelsProdData(){
  const DATA_BASE = process.env.DATA_BASE || "https://raw.githubusercontent.com/BSC23609/bsc-stock-data/main";
  const txt = await fetch(DATA_BASE+"/wheels_proddaily.csv?t="+Date.now()).then(r=>r.ok?r.text():"").catch(()=>"");
  return parseCsvSrv(txt); // rows: Date(YYYY-MM-DD), Machine, Machine Name, Total Qty, Wheels Qty
}
async function prodHolidays(){
  try{ const r=await sql`select holidays from wheels_settings where id=1`; return (r[0] && r[0].holidays) || []; }
  catch(e){ return []; }
}
function istYMD(){ const o={}; new Intl.DateTimeFormat("en-CA",{timeZone:"Asia/Kolkata",year:"numeric",month:"2-digit",day:"2-digit"}).formatToParts(new Date()).forEach(x=>o[x.type]=x.value); return {y:+o.year,m:+o.month,d:+o.day}; }
// daily cache-buster for WhatsApp image URLs (YYYYMMDD, IST) so Meta/WATI re-fetches a fresh image each day
function imgStamp(){ const {y,m,d}=istYMD(); return ""+y+String(m).padStart(2,"0")+String(d).padStart(2,"0")+"-"+Date.now(); } // per-send unique: WhatsApp/Meta must never serve a cached old image
// today's date, IST, for the WhatsApp body {{1}} on the Job Work Stock template ("Wheels India Daily Report <date>") -> e.g. "12 Nov 2026"
function waToday(){ return new Date().toLocaleDateString("en-IN",{timeZone:"Asia/Kolkata",day:"2-digit",month:"short",year:"numeric"}); }
function isoUTC(dt){ return dt.getUTCFullYear()+"-"+String(dt.getUTCMonth()+1).padStart(2,"0")+"-"+String(dt.getUTCDate()).padStart(2,"0"); }
function ddmmUTC(dt){ return String(dt.getUTCDate()).padStart(2,"0")+"-"+String(dt.getUTCMonth()+1).padStart(2,"0")+"-"+dt.getUTCFullYear(); }
// last working day strictly before `today`, skipping Sundays and holidays (array of 'YYYY-MM-DD').
function lastWorkingDay(y,m,d,holidays){
  const hol=new Set((holidays||[]).map(s=>String(s).slice(0,10)));
  let b=new Date(Date.UTC(y,m-1,d,12));
  do{ b.setUTCDate(b.getUTCDate()-1); } while(b.getUTCDay()===0 || hol.has(isoUTC(b)));
  return b;
}
async function prodModel(holidays){
  const rows = await wheelsProdData();
  if(holidays===undefined) holidays = await prodHolidays();
  const {y,m,d}=istYMD();
  const todayISO=`${y}-${String(m).padStart(2,"0")}-${String(d).padStart(2,"0")}`;
  // parse rows once
  const R=rows.map(r=>({ ds:String(r["Date"]||"").slice(0,10), mc:String(r["Machine"]||"").trim(),
                         tot:parseFloat(r["Total Qty"])||0, wh:parseFloat(r["Wheels Qty"])||0 }))
              .filter(r=>/^\d{4}-\d{2}-\d{2}$/.test(r.ds));
  // Anchor the report to the MOST RECENT day we actually have production for (on or before today),
  // so it follows live production across month/year boundaries instead of sliding back to an empty
  // "last working day" (which, right after New Year, landed on 31-Dec and showed all zeros even
  // though the plant was producing). Fall back to the last working day only if there is no data.
  const dataDays=R.map(r=>r.ds).filter(ds=>ds<=todayISO);
  const base = dataDays.length
    ? (()=>{ const mx=dataDays.reduce((a,b)=>b>a?b:a); const p=mx.split("-").map(Number); return new Date(Date.UTC(p[0],p[1]-1,p[2],12)); })()
    : lastWorkingDay(y,m,d,holidays);
  const baseISO=isoUTC(base);
  const bY=base.getUTCFullYear(), bM=base.getUTCMonth(), bD=base.getUTCDate();
  const monStart=isoUTC(new Date(Date.UTC(bY,bM,1,12)));
  const yrStart =isoUTC(new Date(Date.UTC(bY,0,1,12)));
  let ly=bY, lmo=bM-1; if(lmo<0){ lmo=11; ly--; }
  const dim=new Date(Date.UTC(ly,lmo+1,0,12)).getUTCDate();
  const lmDay=Math.min(bD,dim);
  const lmStart=isoUTC(new Date(Date.UTC(ly,lmo,1,12)));
  const lmEndDt=new Date(Date.UTC(ly,lmo,lmDay,12));
  const lmEnd=isoUTC(lmEndDt);
  const sum=(fld,mc,from,to)=>R.reduce((a,r)=>{ if(mc&&r.mc!==mc)return a; if(from&&r.ds<from)return a; if(to&&r.ds>to)return a; return a+r[fld]; },0);
  const fmt=n=>String(Math.round(n||0)); // Production report: whole numbers (MT), rounded
  // Section A: Total production (all grades) by machine
  const total={rows:[],grand:{on:0,mon:0,lm:0}};
  PROD_MACHS.forEach(mo=>{
    const on=sum("tot",mo.code,baseISO,baseISO), mon=sum("tot",mo.code,monStart,baseISO), lm=sum("tot",mo.code,lmStart,lmEnd);
    total.rows.push({name:mo.name,on,mon,lm}); total.grand.on+=on; total.grand.mon+=mon; total.grand.lm+=lm;
  });
  // Section B: Wheels India production (WIR grades) by machine
  const wheels={rows:[],grand:{on:0,mon:0,lm:0,yr:0}};
  PROD_MACHS.forEach(mo=>{
    const on=sum("wh",mo.code,baseISO,baseISO), mon=sum("wh",mo.code,monStart,baseISO),
          lm=sum("wh",mo.code,lmStart,lmEnd), yr=sum("wh",mo.code,yrStart,baseISO);
    wheels.rows.push({name:mo.name,on,mon,lm,yr}); wheels.grand.on+=on; wheels.grand.mon+=mon; wheels.grand.lm+=lm; wheels.grand.yr+=yr;
  });
  // Section C: Wheels India monthly (WIR) — month x machine
  const monthsWithData=R.filter(r=>r.wh!==0 && r.ds>=yrStart).map(r=>+r.ds.slice(5,7));
  let firstM=monthsWithData.length?Math.min(...monthsWithData):(bM+1);
  const monthly={rows:[],grand:{c:[0,0,0],tot:0}};
  for(let mm=firstM; mm<=bM+1; mm++){
    const from=isoUTC(new Date(Date.UTC(bY,mm-1,1,12))), to=isoUTC(new Date(Date.UTC(bY,mm,0,12)));
    const c=PROD_MACHS.map(mo=>sum("wh",mo.code,from,to));
    const tot=c.reduce((a,b)=>a+b,0);
    monthly.rows.push({month:PROD_MON[mm-1]+" "+bY, c, tot});
    c.forEach((v,i)=>monthly.grand.c[i]+=v); monthly.grand.tot+=tot;
  }
  const asof=new Date().toLocaleString("en-IN",{timeZone:"Asia/Kolkata",day:"2-digit",month:"short",year:"numeric",hour:"2-digit",minute:"2-digit"});
  const labels={
    on:"Production on "+ddmmUTC(base),
    mon:PROD_MON[bM]+" "+bY+" upto "+ddmmUTC(base),
    lm:"Last month upto "+ddmmUTC(lmEndDt),
    yr:"This Year upto "+ddmmUTC(base)
  };
  const machNames=PROD_MACHS.map(mo=>mo.name);
  return { asof, labels, machNames, total, wheels, monthly, fmt };
}
function prodFontFiles(){
  const dirs=[];
  try{ dirs.push(path.join(process.cwd(),"api","fonts")); }catch(e){}
  try{ dirs.push(path.join(path.dirname(fileURLToPath(import.meta.url)),"fonts")); }catch(e){}
  for(const dir of dirs){ try{ if(fs.existsSync(path.join(dir,"DejaVuSans.ttf"))) return [path.join(dir,"DejaVuSans.ttf"), path.join(dir,"DejaVuSans-Bold.ttf")]; }catch(e){} }
  return [];
}
function prodWrap(s,maxChars){ const w=String(s).split(/\s+/); const lines=[]; let cur="";
  for(const t of w){ if(((cur?cur+" ":"")+t).length<=maxChars){ cur=(cur?cur+" ":"")+t; } else { if(cur)lines.push(cur); cur=t; } }
  if(cur)lines.push(cur); return lines.length?lines:[""]; }
function prodSvg(M){
  const L=16, f=M.fmt, COLW=70, FW_MACH=140, FW_MONTH=92;
  // columns are a fixed, content-sized width (not stretched to the page) so the image stays compact on mobile
  const widest = Math.max(FW_MACH+4*COLW, FW_MONTH+4*COLW);
  const W = L + widest + L, R = W - L;
  const els=[]; let y=0;
  const rect=(x,yy,w,h,fill)=>els.push(`<rect x="${x}" y="${yy}" width="${w}" height="${h}" fill="${fill}"/>`);
  const txt=(x,yy,s,o={})=>els.push(`<text x="${x}" y="${yy}" font-family="DejaVu Sans" font-size="${o.size||11}"${o.bold?' font-weight="bold"':''} fill="${o.fill||'#222'}" text-anchor="${o.anchor||'start'}">${esc2(s)}</text>`);
  rect(0,0,W,58,"#0e2a47");
  txt(L,27,"Daily Production Report",{size:19,bold:true,fill:"#fff"});
  txt(L,47,"Bharat Steel (Chennai) Pvt. Ltd.  ·  Machine-wise  ·  Qty in MT",{size:11,fill:"#cfe0ef"});
  y=58; txt(L,y+18,"As on: "+M.asof,{size:11,fill:"#445"}); y+=30;
  const GC="#c4d0da"; // gridline colour
  function grid(colXs, rowYs){ const lft=colXs[0], rgt=colXs[colXs.length-1], top=rowYs[0], bot=rowYs[rowYs.length-1];
    rowYs.forEach(yy=>els.push(`<rect x="${lft}" y="${yy}" width="${rgt-lft}" height="1" fill="${GC}"/>`));
    colXs.forEach(xx=>els.push(`<rect x="${xx}" y="${top}" width="1" height="${bot-top}" fill="${GC}"/>`)); }
  function section(title, headers, firstW, dataRows, grand){
    const n=headers.length-1, colW=COLW, tw=firstW+n*colW;
    const colXs=[L, L+firstW]; for(let i=1;i<=n;i++) colXs.push(L+firstW+i*colW);
    rect(L,y,tw,24,"#0e2a47"); txt(L+8,y+16,title,{size:13,bold:true,fill:"#fff"}); y+=24;
    const rowYs=[y];
    const hl=headers.map((h,i)=> i===0?[h]:prodWrap(h, Math.max(6,Math.floor(colW/6.0))));
    const maxLines=Math.max(...hl.map(a=>a.length));
    const hH=13+maxLines*12+5;
    rect(L,y,tw,hH,"#eef3f7");
    txt(L+firstW/2,y+hH/2+4,headers[0],{size:11,bold:true,fill:"#1a2a3a",anchor:"middle"});
    for(let i=1;i<headers.length;i++){ const cx=L+firstW+(i-1)*colW+colW/2; const lines=hl[i]; const sY=y+17+(maxLines-lines.length)*6;
      lines.forEach((ln,li)=>txt(cx,sY+li*12,ln,{size:10,bold:true,fill:"#1a2a3a",anchor:"middle"})); }
    y+=hH; rowYs.push(y);
    const rH=24;
    dataRows.forEach((r,ri)=>{ rect(L,y,tw,rH, ri%2?"#f7fafc":"#ffffff");
      txt(L+firstW/2,y+16,r.label,{size:11,fill:"#222",anchor:"middle"});
      r.vals.forEach((v,i)=>{ const cx=L+firstW+i*colW+colW/2; txt(cx,y+16,v,{size:11,fill:"#222",anchor:"middle"}); }); y+=rH; rowYs.push(y); });
    rect(L,y,tw,rH,"#0e2a47"); txt(L+firstW/2,y+16,grand.label,{size:11,bold:true,fill:"#fff",anchor:"middle"});
    grand.vals.forEach((v,i)=>{ const cx=L+firstW+i*colW+colW/2; txt(cx,y+16,v,{size:11,bold:true,fill:"#fff",anchor:"middle"}); }); y+=rH; rowYs.push(y);
    grid(colXs, rowYs);
    y+=18;
  }
  section("TOTAL PRODUCTION REPORT",
    ["Machine", M.labels.on, M.labels.mon, M.labels.lm], FW_MACH,
    M.total.rows.map(r=>({label:r.name, vals:[f(r.on),f(r.mon),f(r.lm)]})),
    {label:"GRAND TOTAL", vals:[f(M.total.grand.on),f(M.total.grand.mon),f(M.total.grand.lm)]});
  section("WHEELS INDIA PRODUCTION REPORT",
    ["Machine", M.labels.on, M.labels.mon, M.labels.lm, M.labels.yr], FW_MACH,
    M.wheels.rows.map(r=>({label:r.name, vals:[f(r.on),f(r.mon),f(r.lm),f(r.yr)]})),
    {label:"GRAND TOTAL", vals:[f(M.wheels.grand.on),f(M.wheels.grand.mon),f(M.wheels.grand.lm),f(M.wheels.grand.yr)]});
  section("WHEELS INDIA MONTHLY PRODUCTION REPORT",
    ["Month", M.machNames[0], M.machNames[1], M.machNames[2], "Total"], FW_MONTH,
    M.monthly.rows.map(r=>({label:r.month, vals:[f(r.c[0]),f(r.c[1]),f(r.c[2]),f(r.tot)]})),
    {label:"TOTAL", vals:[f(M.monthly.grand.c[0]),f(M.monthly.grand.c[1]),f(M.monthly.grand.c[2]),f(M.monthly.grand.tot)]});
  txt(L,y,"Computer-generated report - may contain mistakes.  Bharat Steel (Chennai) Pvt. Ltd. · info@bharatsteels.in",{size:7.5,fill:"#999"}); y+=12;
  const H=y+6;
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}"><rect width="${W}" height="${H}" fill="#ffffff"/>${els.join("")}</svg>`;
}
async function buildWheelsProdPng(holidays){
  let Resvg; try{ Resvg=(await import("@resvg/resvg-js")).Resvg; }catch(e){ throw new Error("resvg-js not available on server: "+e.message); }
  const ff=prodFontFiles();
  const svg=prodSvg(await prodModel(holidays));
  const r=new Resvg(svg, { fitTo:{ mode:"zoom", value:2 }, font:{ fontFiles:ff, loadSystemFonts: ff.length===0, defaultFontFamily:"DejaVu Sans" }, background:"#ffffff" });
  return Buffer.from(r.render().asPng());
}
async function buildWheelsProdPdf(holidays){
  let PDFDocument; try{ PDFDocument=(await import("pdfkit")).default; }catch(e){ throw new Error("pdfkit not available on server: "+e.message); }
  const M=await prodModel(holidays), f=M.fmt;
  const doc=new PDFDocument({size:"A4",margin:28}); const chunks=[]; doc.on("data",c=>chunks.push(c)); const done=new Promise(r=>doc.on("end",r));
  const L=28,R=567,W=R-L; let y=28;
  doc.rect(L,y,W,44).fill("#0e2a47");
  doc.fillColor("#fff").font("Helvetica-Bold").fontSize(15).text("Daily Production Report",L+10,y+9);
  doc.font("Helvetica").fontSize(8).fillColor("#cfe0ef").text("Bharat Steel (Chennai) Pvt. Ltd.   Machine-wise   Qty in MT",L+10,y+28,{width:W-20});
  y+=52; doc.fillColor("#445").font("Helvetica").fontSize(9).text("As on: "+M.asof,L,y); y+=16;
  function section(title, headers, firstW, dataRows, grand){
    if(y>720){ doc.addPage(); y=28; }
    const n=headers.length-1, colW=(W-firstW)/n;
    doc.rect(L,y,W,18).fill("#0e2a47"); doc.fillColor("#fff").font("Helvetica-Bold").fontSize(10).text(title,L+8,y+5,{lineBreak:false}); y+=18;
    const hH=34; doc.rect(L,y,W,hH).fill("#eef3f7");
    doc.fillColor("#1a2a3a").font("Helvetica-Bold").fontSize(8).text(headers[0],L,y+hH/2-4,{width:firstW,align:"center"});
    for(let i=1;i<headers.length;i++){ const cx=L+firstW+(i-1)*colW; doc.font("Helvetica-Bold").fontSize(7).fillColor("#1a2a3a").text(headers[i],cx+2,y+5,{width:colW-4,align:"center"}); }
    y+=hH;
    const rH=18;
    dataRows.forEach((r,ri)=>{ if(ri%2){doc.rect(L,y,W,rH).fill("#f7fafc");}
      doc.font("Helvetica").fontSize(9).fillColor("#222").text(r.label,L,y+5,{width:firstW,align:"center",lineBreak:false});
      r.vals.forEach((v,i)=>{ const cx=L+firstW+i*colW; doc.font("Helvetica").fontSize(9).fillColor("#222").text(v,cx,y+5,{width:colW,align:"center",lineBreak:false}); }); y+=rH; });
    doc.rect(L,y,W,rH).fill("#0e2a47"); doc.font("Helvetica-Bold").fontSize(9).fillColor("#fff").text(grand.label,L,y+5,{width:firstW,align:"center",lineBreak:false});
    grand.vals.forEach((v,i)=>{ const cx=L+firstW+i*colW; doc.font("Helvetica-Bold").fontSize(9).fillColor("#fff").text(v,cx,y+5,{width:colW,align:"center",lineBreak:false}); }); y+=rH+14;
  }
  section("TOTAL PRODUCTION REPORT",
    ["Machine", M.labels.on, M.labels.mon, M.labels.lm], 150,
    M.total.rows.map(r=>({label:r.name, vals:[f(r.on),f(r.mon),f(r.lm)]})),
    {label:"GRAND TOTAL", vals:[f(M.total.grand.on),f(M.total.grand.mon),f(M.total.grand.lm)]});
  section("WHEELS INDIA PRODUCTION REPORT",
    ["Machine", M.labels.on, M.labels.mon, M.labels.lm, M.labels.yr], 150,
    M.wheels.rows.map(r=>({label:r.name, vals:[f(r.on),f(r.mon),f(r.lm),f(r.yr)]})),
    {label:"GRAND TOTAL", vals:[f(M.wheels.grand.on),f(M.wheels.grand.mon),f(M.wheels.grand.lm),f(M.wheels.grand.yr)]});
  section("WHEELS INDIA MONTHLY PRODUCTION REPORT",
    ["Month", M.machNames[0], M.machNames[1], M.machNames[2], "Total"], 90,
    M.monthly.rows.map(r=>({label:r.month, vals:[f(r.c[0]),f(r.c[1]),f(r.c[2]),f(r.tot)]})),
    {label:"TOTAL", vals:[f(M.monthly.grand.c[0]),f(M.monthly.grand.c[1]),f(M.monthly.grand.c[2]),f(M.monthly.grand.tot)]});
  doc.fillColor("#999").font("Helvetica-Oblique").fontSize(7).text("Computer-generated report - may contain mistakes. Bharat Steel (Chennai) Pvt. Ltd.",L,y,{width:W});
  doc.end(); await done; return Buffer.concat(chunks);
}

// ================= Wheels India PRODUCTION PLAN (Job Processing Plan) — image + PDF + email HTML =================
// Mirrors wheels/plan.html. Planned production date = WIPP (WI Production Plan date), else Schedule Master
// date, else Program date + next working day. Plan received = WIO (Wheels India order date).
const PLAN_MN=["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
const pFmtD=d=>{ if(!d) return "-"; const z=new Date(d); return String(z.getDate()).padStart(2,"0")+"-"+PLAN_MN[z.getMonth()]+"-"+z.getFullYear(); };
const pQty=v=>{ const n=parseFloat(v)||0; return n.toFixed(2); };
const pNum=v=>{ const n=parseFloat(v); return isNaN(n)?null:n; };
const pHasSize=r=>[r.thk,r.w,r.len].some(v=>{ const n=pNum(v); return n!==null&&n>0; });
const pDimTh=v=>{ const n=pNum(v); return n===null?"":(""+ +n.toFixed(2)); };
const pDimInt=v=>{ const n=pNum(v); return n===null?"":(""+Math.round(n)); };
const pSize=r=>pHasSize(r)?[pDimTh(r.thk),pDimInt(r.w),pDimInt(r.len)].filter(x=>x!=="").join(" x "):"Size not received";
async function planModel(){
  const DATA_BASE = process.env.DATA_BASE || "https://raw.githubusercontent.com/BSC23609/bsc-stock-data/main";
  const txt = await fetch(DATA_BASE + "/wheels_prod_schedule.csv?t=" + Date.now()).then(r=>r.ok?r.text():"").catch(()=>"");
  const raw = parseCsvSrv(txt);
  const HOL = (process.env.WHEELS_HOLIDAYS||"").split(/[,\s]+/).filter(Boolean);
  const WEEKLY_OFF=[0];   // Sundays off; Saturdays working
  const ymd=d=>{ const z=new Date(d); return z.getFullYear()+"-"+String(z.getMonth()+1).padStart(2,"0")+"-"+String(z.getDate()).padStart(2,"0"); };
  const isOff=d=>WEEKLY_OFF.includes(new Date(d).getDay())||HOL.includes(ymd(d));
  const nextWorkingDay=from=>{ const d=new Date(from); d.setDate(d.getDate()+1); let i=0; while(isOff(d)&&i<60){ d.setDate(d.getDate()+1); i++; } return d; };
  const parseYMD=s=>{ const m=/^(\d{4})-(\d{2})-(\d{2})/.exec(s||""); return m?new Date(+m[1],+m[2]-1,+m[3]):null; };
  const isWIR=r=>/(^|[\s/])WIR/i.test(r.in+" "+r.out);
  const isLeaf=r=>{ const n=(r.next||"").trim(); return !n||n==="0"; };
  const isScrap=r=>/\bSCRAP\b/i.test(r.out);
  const rows = raw.map(r=>({
    in:r["Input Item Name"]||"", out:r["Output Item Name"]||"", oqty:r["Output Qty"],
    thk:r["Thickness"], w:r["Output Width"], len:r["Output Length"],
    pcs:r["Actual Pcs"]||"", remarks:r["Remarks"]||"",
    coilNo:r["Coil No"]||"", coilItem:r["Coil Item"]||r["Input Item Name"]||"",
    next:r["Next Schedule No"]||"", status:r["Status"]||"",
    wipp:r["Schedule Master WI Production Plan Date"]||r["Schedule Output WI Production Plan Date"]||"",
    sm:r["Schedule Master Date"]||"",
    wio:r["Schedule Master WIO Date"]||r["Schedule Output WIO Date"]||"",
    prog:r["Program Date"]||r["Raised Date"]||""
  })).filter(r=>isWIR(r)&&isLeaf(r)&&!isScrap(r));   // Wheels India leaf outputs; Open/Close handled per-list below
  rows.forEach(r=>{
    r.planD = parseYMD(r.wipp) || parseYMD(r.sm) || (parseYMD(r.prog)?nextWorkingDay(parseYMD(r.prog)):null);
    r.recvD = parseYMD(r.wio);
  });
  const target=new Date(new Date().toLocaleString("en-US",{timeZone:"Asia/Kolkata"})); const tKey=ymd(target);   // plan for TODAY (IST) - sent same day at 9:30 AM
  const isToday=r=>r.planD&&ymd(r.planD)===tKey;
  // Today's Wheels India production — show it whether it is still Open or already completed (Closed),
  // so the plan doesn't go empty the moment the day's programs are produced.
  const plan = rows.filter(isToday).sort((a,b)=>a.out.localeCompare(b.out));
  // Upcoming backlog: only still-Open programs that are not for today.
  const pending = rows.filter(r=>r.status==="Open"&&!isToday(r)).sort((a,b)=>(a.planD&&b.planD)?(a.planD-b.planD):0);
  return { plan, pending, tomorrow:target, planDate:pFmtD(target), asof:pFmtD(new Date()), total: plan.length+pending.length };
}
// --- plan image (tomorrow's plan table) for WhatsApp ---
function planSvg(M, targetW){
  const L=16; let W=534; const els=[]; let y=0;
  const C={recv:66,plan:66,coil:150,size:106,qty:56,pcs:58};
  // When stacked above the (wider) stock statement, fill the full width so there is
  // no white strip on the right. Extra width goes into the two text columns.
  if(targetW && targetW>W){ const extra=targetW-W, a=Math.round(extra*0.55); C.coil+=a; C.size+=extra-a; W=targetW; }
  const rect=(x,yy,w,h,fill)=>els.push(`<rect x="${x}" y="${yy}" width="${w}" height="${h}" fill="${fill}"/>`);
  const txt=(x,yy,s,o)=>{ o=o||{}; els.push(`<text x="${x}" y="${yy}" font-family="DejaVu Sans" font-size="${o.size||11}"${o.bold?' font-weight="bold"':''} fill="${o.fill||'#222'}" text-anchor="${o.anchor||'start'}">${esc2(s)}</text>`); };
  const wrap=(s,maxC)=>{ const w=String(s).split(/\s+/); const lines=[]; let cur=""; for(const t of w){ if((cur+" "+t).trim().length>maxC){ if(cur)lines.push(cur); cur=t; } else cur=(cur+" "+t).trim(); } if(cur)lines.push(cur); return lines.length?lines:[""]; };
  rect(0,0,W,44,"#0e2a47");
  txt(L,28,"Wheels India Production Plan",{size:19,bold:true,fill:"#fff"});
  txt(W-L,28,M.planDate,{size:14,bold:true,fill:"#cfe0ef",anchor:"end"});
  y=44;
  const cols=[["recv","Date of order receipt"],["plan","Processing date"],["coil","Input coil"],["size","Size"],["qty","Qty (MT)"],["pcs","No. of pcs"]];
  const xs={}; let cx=L; for(const c of cols){ xs[c[0]]=cx; cx+=C[c[0]]; } const tw=cx-L;
  const startCol=k=>(k==="coil"||k==="size"||k==="rem");
  const hH=32; rect(L,y,tw,hH,"#eef3f7");
  for(const c of cols){ const k=c[0], label=c[1]; const lines=wrap(label,Math.max(6,Math.floor(C[k]/5.5))); const sy=y+hH/2-((lines.length-1)*6)-2; const start=startCol(k); const tx=start?xs[k]+5:xs[k]+C[k]/2; lines.forEach((ln,i)=>txt(tx,sy+i*12+4,ln,{size:9,bold:true,fill:"#1a2a3a",anchor:start?"start":"middle"})); }
  y+=hH;
  const list=M.plan; let ri=0, tot=0;
  if(!list.length){ rect(L,y,tw,30,"#fff7ec"); txt(L+tw/2,y+19,"No Production planned on "+M.planDate,{size:12,bold:true,fill:"#8a5b00",anchor:"middle"}); y+=30; }
  for(const r of list){
    const ci=(r.coilItem||"").trim(); const cl=ci?wrap(ci,Math.max(8,Math.floor(C.coil/5.6))):[];
    const rH=Math.max(24, 8+(1+cl.length)*12);
    rect(L,y,tw,rH, ri%2?"#f7fafc":"#ffffff");
    txt(xs.recv+C.recv/2,y+rH/2+4,pFmtD(r.recvD),{size:10,anchor:"middle"});
    txt(xs.plan+C.plan/2,y+rH/2+4,pFmtD(r.planD),{size:10,anchor:"middle"});
    txt(xs.coil+5,y+14,(r.coilNo||"-"),{size:10,bold:true});
    cl.forEach((ln,i)=>txt(xs.coil+5,y+14+(i+1)*12,ln,{size:8.5,fill:"#667"}));
    txt(xs.size+5,y+rH/2+4,pSize(r),pHasSize(r)?{size:10}:{size:9,fill:"#b36b00"});
    txt(xs.qty+C.qty-6,y+rH/2+4,pQty(r.oqty),{size:11,bold:true,anchor:"end"});
    txt(xs.pcs+C.pcs/2,y+rH/2+4,String(r.pcs||""),{size:10,anchor:"middle"});
    y+=rH; tot+=parseFloat(r.oqty)||0; ri++;
  }
  rect(L,y,tw,24,"#0e2a47"); txt(L+8,y+16,"TOTAL - "+list.length+" item(s)",{size:11,bold:true,fill:"#fff"}); txt(xs.qty+C.qty-6,y+16,tot.toFixed(2),{size:11,bold:true,fill:"#fff",anchor:"end"}); y+=24;
  const H=y+8;
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}"><rect width="${W}" height="${H}" fill="#ffffff"/>${els.join("")}</svg>`;
}
// --- Production Plan (top) + Job Work Stock Statement (below), stacked into one image ---
function wheelsPlanStockSvg(M, rows, asof){
  const gw=s=>(+((/width="(\d+)"/.exec(s))||[])[1])||0;
  const gh=s=>(+((/height="(\d+)"/.exec(s))||[])[1])||0;
  const stockS = wheelsStockSvg(rows, asof);
  const Ws=gw(stockS), Hs=gh(stockS);
  const planS  = planSvg(M, Ws);   // widen the plan to the stock width -> no right-side white strip
  const Wp=gw(planS), Hp=gh(planS);
  const gap=20, W=Math.max(Wp,Ws), H=Hp+gap+Hs;
  const inner=s=>s.replace(/^<svg[^>]*>/,"").replace(/<\/svg>\s*$/,"");
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}"><rect width="${W}" height="${H}" fill="#ffffff"/>`+
    `<svg x="0" y="0" width="${Wp}" height="${Hp}" viewBox="0 0 ${Wp} ${Hp}">${inner(planS)}</svg>`+
    `<svg x="0" y="${Hp+gap}" width="${Ws}" height="${Hs}" viewBox="0 0 ${Ws} ${Hs}">${inner(stockS)}</svg></svg>`;
}
async function buildWheelsPlanPng(){
  let Resvg; try{ Resvg=(await import("@resvg/resvg-js")).Resvg; }catch(e){ throw new Error("resvg-js not available on server: "+e.message); }
  const ff=prodFontFiles();
  const svg=planSvg(await planModel());
  const r=new Resvg(svg,{ fitTo:{ mode:"zoom", value:2 }, font:{ fontFiles:ff, loadSystemFonts: ff.length===0, defaultFontFamily:"DejaVu Sans" }, background:"#ffffff" });
  return Buffer.from(r.render().asPng());
}
async function buildWheelsPlanPdf(){
  let PDFDocument; try{ PDFDocument=(await import("pdfkit")).default; }catch(e){ throw new Error("pdfkit not available on server: "+e.message); }
  const M=await planModel();
  const doc=new PDFDocument({size:"A4",margin:28}); const chunks=[]; doc.on("data",c=>chunks.push(c)); const done=new Promise(r=>doc.on("end",r));
  const ff=prodFontFiles();
  if(ff.length){ doc.registerFont("N",ff[0]); doc.registerFont("B",ff[1]); } else { doc.registerFont("N","Helvetica"); doc.registerFont("B","Helvetica-Bold"); }
  const L=28,R=567,W=R-L; let y=28;
  const C={recv:66,plan:66,item:196,thk:44,wid:44,len:50,qty:67};
  const colX={recv:L,plan:L+C.recv,item:L+C.recv+C.plan,thk:L+C.recv+C.plan+C.item,wid:L+C.recv+C.plan+C.item+C.thk,len:L+C.recv+C.plan+C.item+C.thk+C.wid,qty:L+C.recv+C.plan+C.item+C.thk+C.wid+C.len};
  function head(){
    doc.rect(L,y,W,40).fill("#0e2a47");
    doc.fillColor("#fff").font("B").fontSize(15).text("Job Processing on "+M.planDate,L+10,y+8,{lineBreak:false});
    doc.font("N").fontSize(8).fillColor("#cfe0ef").text("Bharat Steel (Chennai) Pvt. Ltd.   Wheels India   Qty approx. in MT",L+10,y+26,{lineBreak:false});
    y+=46; doc.fillColor("#445").font("N").fontSize(8).text("As on: "+M.asof+"   -   Approx. quantities rounded to 2 decimals (MT).",L,y); y+=14;
  }
  function tableHeader(){
    const hH=26; doc.rect(L,y,W,hH).fill("#eef3f7");
    const hd=(x,w,t)=>doc.fillColor("#1a2a3a").font("B").fontSize(7).text(t,x+2,y+4,{width:w-4,align:"center"});
    hd(colX.recv,C.recv,"Plan recd. from\nWheels India"); hd(colX.plan,C.plan,"Planned\nprodn. date");
    doc.fillColor("#1a2a3a").font("B").fontSize(7.5).text("Item",colX.item+4,y+9,{width:C.item-6,align:"left"});
    hd(colX.thk,C.thk,"Thk"); hd(colX.wid,C.wid,"Wid"); hd(colX.len,C.len,"Len"); hd(colX.qty,C.qty,"Qty (MT)");
    y+=hH;
  }
  function section(title,list){
    if(y>740){ doc.addPage(); y=28; }
    doc.rect(L,y,W,18).fill("#0e2a47"); doc.fillColor("#fff").font("B").fontSize(10).text(title,L+8,y+5,{lineBreak:false}); y+=18;
    tableHeader();
    if(!list.length){ doc.rect(L,y,W,20).fill("#fff"); doc.fillColor("#777").font("N").fontSize(9).text("None.",L,y+5,{width:W,align:"center"}); y+=20; }
    let tot=0, ri=0;
    for(const r of list){
      const itemH=doc.font("N").fontSize(8).heightOfString(r.out,{width:C.item-8});
      const rH=Math.max(16,itemH)+6;
      if(y+rH>812){ doc.addPage(); y=28; tableHeader(); }
      if(ri%2) doc.rect(L,y,W,rH).fill("#f7fafc");
      doc.fillColor("#222");
      doc.font("N").fontSize(8).text(pFmtD(r.recvD),colX.recv,y+4,{width:C.recv,align:"center",lineBreak:false});
      doc.font("N").fontSize(8).text(pFmtD(r.planD),colX.plan,y+4,{width:C.plan,align:"center",lineBreak:false});
      doc.font("N").fontSize(8).text(r.out,colX.item+4,y+4,{width:C.item-8,align:"left"});
      if(pHasSize(r)){
        doc.font("N").fontSize(8).text(pDimTh(r.thk),colX.thk,y+4,{width:C.thk,align:"center",lineBreak:false});
        doc.text(pDimInt(r.w),colX.wid,y+4,{width:C.wid,align:"center",lineBreak:false});
        doc.text(pDimInt(r.len),colX.len,y+4,{width:C.len,align:"center",lineBreak:false});
      } else {
        doc.fillColor("#b36b00").font("N").fontSize(7.5).text("Size not received",colX.thk,y+4,{width:C.thk+C.wid+C.len,align:"center",lineBreak:false}); doc.fillColor("#222");
      }
      doc.font("B").fontSize(8.5).text(pQty(r.oqty),colX.qty,y+4,{width:C.qty-3,align:"right",lineBreak:false});
      y+=rH; tot+=parseFloat(r.oqty)||0; ri++;
    }
    doc.rect(L,y,W,18).fill("#0e2a47"); doc.font("B").fontSize(8.5).fillColor("#fff").text("TOTAL - "+list.length+" item(s)",L,y+4,{width:C.recv+C.plan+C.item+C.thk+C.wid+C.len-4,align:"left",lineBreak:false});
    doc.text(tot.toFixed(2),colX.qty,y+4,{width:C.qty-3,align:"right",lineBreak:false}); y+=18+12;
  }
  head();
  section("JOB PROCESSING PLAN (on "+M.planDate+")", M.plan);
  if(y>770){ doc.addPage(); y=28; }
  section("OTHER PENDING ORDERS", M.pending);
  if(y>800){ doc.addPage(); y=28; }
  doc.fillColor("#999").font("N").fontSize(7).text("Computer-generated report - may contain mistakes. Bharat Steel (Chennai) Pvt. Ltd. - info@bharatsteels.in",L,y,{width:W});
  doc.end(); await done; return Buffer.concat(chunks);
}
function planRowHtml(r){
  const td='style="padding:6px 8px;border:1px solid #d8dee6"';
  const size = pHasSize(r) ? `<td ${td}>${esc2(pSize(r))}</td>` : `<td ${td} style="padding:6px 8px;border:1px solid #d8dee6;color:#b36b00;font-style:italic">Size not received</td>`;
  const coil = `<td ${td}><b>${esc2(r.coilNo||"-")}</b>${r.coilItem?`<div style="font-size:10px;color:#667">${esc2(r.coilItem)}</div>`:""}</td>`;
  return `<tr><td ${td} align="center">${pFmtD(r.recvD)}</td><td ${td} align="center">${pFmtD(r.planD)}</td>${coil}${size}<td ${td} align="right"><b>${pQty(r.oqty)}</b></td><td ${td} align="right">${esc2(r.pcs||"")}</td></tr>`;
}
function planTableHtml(list){
  if(!list.length) return `<p style="color:#667">None.</p>`;
  const tot=list.reduce((a,r)=>a+(parseFloat(r.oqty)||0),0);
  const th='style="background:#eef3f7;color:#0e2a47;font-size:11px;text-transform:uppercase;padding:6px 8px;border:1px solid #d8dee6"';
  return `<table cellspacing="0" cellpadding="0" style="width:100%;border-collapse:collapse;font-family:Arial,sans-serif;font-size:12px">
    <thead><tr><th ${th}>Date of order receipt</th><th ${th}>Processing date</th><th ${th} align="left">Input coil</th><th ${th} align="left">Size</th>
    <th ${th}>Qty (MT)</th><th ${th}>No. of pcs</th></tr></thead>
    <tbody style="color:#1a2634">${list.map(planRowHtml).join("")}
    <tr style="background:#0e2a47;color:#fff;font-weight:bold"><td colspan="4" style="padding:6px 8px">TOTAL - ${list.length} item(s)</td><td align="right" style="padding:6px 8px">${tot.toFixed(2)}</td><td style="padding:6px 8px"></td></tr>
    </tbody></table>`;
}
async function buildWheelsPlanHtml(M, updated){
  M = M || await planModel();
  const nowIST = new Date().toLocaleString("en-IN",{timeZone:"Asia/Kolkata",hour:"2-digit",minute:"2-digit"});
  return `<div style="font-family:Arial,sans-serif;color:#1a2634">
    <div style="background:${updated?"#8a1c1c":"#0e2a47"};color:#fff;padding:14px 16px;border-radius:8px">
      <div style="font-size:20px;font-weight:bold">${updated?"Updated Wheels India Production Plan":"Wheels India Production Plan"}</div>
      <div style="font-size:12px;opacity:.85">Bharat Steel (Chennai) Pvt. Ltd. &middot; Qty approx. in MT</div></div>
    ${updated?`<p style="background:#fdecea;color:#8a1c1c;font-weight:bold;padding:8px 12px;border:1px solid #f3b6b0;border-radius:6px;margin:10px 0 4px">This is an UPDATED plan for ${M.planDate}, revised at ${nowIST} IST — it replaces the earlier plan sent today.</p>`:""}
    <p style="font-size:12px;color:#667">Date of report: ${M.asof}. Approx. quantities rounded to 2 decimals (MT).</p>
    <h3 style="color:#0e2a47;margin:14px 0 6px">Processing Plan (${M.planDate})</h3>
    ${M.plan.length ? planTableHtml(M.plan) : `<p style="background:#fff7ec;color:#8a5b00;font-weight:bold;padding:10px 12px;border:1px solid #f0dc9a;border-radius:6px;margin:0">No Production planned on ${M.planDate}</p>`}
    <p style="font-size:11px;color:#999;margin-top:14px">Computer-generated report - may contain mistakes. Bharat Steel (Chennai) Pvt. Ltd. &middot; info@bharatsteels.in</p>
  </div>`;
}

// ================= Company-wide DAILY STOCK report (PNG) — mirrors stock/daily.html =================
const DS_SHOWN_WH=["11","38","22","07","39","50","51","52"];
const DS_FYMON=["Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec","Jan","Feb","Mar"];
const dsFyOf=(y,m)=>m>=4?y:y-1;
const dsIdx=m=>(m+8)%12;
function f0IN(n){ return Number(n||0).toLocaleString("en-IN",{maximumFractionDigits:0}); }
function f3IN(n){ return Number(n||0).toLocaleString("en-IN",{minimumFractionDigits:3,maximumFractionDigits:3}); }
async function dailyStockData(){
  const DATA_BASE = process.env.DATA_BASE || "https://raw.githubusercontent.com/BSC23609/bsc-stock-data/main";
  const g=u=>fetch(DATA_BASE+"/"+u+"?t="+Date.now()).then(r=>r.ok?r.text():"").catch(()=>"");
  const [stock,sales,pur,jw,wstk,prod] = await Promise.all([
    g("mis_stock.csv"), g("mis_sales.csv"), g("mis_purchase.csv"), g("mis_jobwork_flow.csv"), g("wheels_stock.csv"), g("production.csv")
  ]);
  const meta = await fetch(DATA_BASE+"/mis_meta.json?t="+Date.now()).then(r=>r.ok?r.json():{}).catch(()=>({}));
  return { stock:parseCsvSrv(stock), sales:parseCsvSrv(sales), pur:parseCsvSrv(pur), jw:parseCsvSrv(jw), wstk:parseCsvSrv(wstk), prod:parseCsvSrv(prod), meta };
}
// month x category pivot (current FY). onlyJw: true=only job-work rows, false=exclude job-work, undefined=all rows.
function dsPivot(rows, fy, onlyJw){
  const data={}, tot={}; let latest=-1;
  rows.forEach(r=>{ const isJw=r.JW==="Y"; if(onlyJw!==undefined && (onlyJw?!isJw:isJw)) return;
    const y=+r.Yr, m=+r.Mth; if(!m || dsFyOf(y,m)!==fy) return; const i=dsIdx(m), q=parseFloat(r.Qty)||0;
    const c=r.Category||"(uncategorised)"; (data[c]??={})[i]=(data[c][i]||0)+q; tot[i]=(tot[i]||0)+q; if(i>latest)latest=i; });
  const cats=Object.keys(data).sort();
  const months=DS_FYMON.map((_,i)=>i).filter(i=>i<=latest);
  return { cats, months, data, tot };
}
async function dailyStockModel(){
  const D=await dailyStockData();
  const {y:iy,m:im}=istYMD(); const fy = im>=4 ? iy : iy-1;
  const num=v=>parseFloat(v)||0;
  const STOCK=D.stock.filter(r=>DS_SHOWN_WH.includes(r.WhsCode));
  // HR coil stock (WH 38, item-wise)
  const w38={}; STOCK.filter(r=>r.WhsCode==="38").forEach(r=>{ w38[r.ItemName]=(w38[r.ItemName]||0)+num(r.OnHand); });
  const coilArr=Object.entries(w38).sort((a,b)=>b[1]-a[1]); const t38=coilArr.reduce((s,[,q])=>s+q,0);
  // sales / job-work / purchase pivots
  const salesP=dsPivot(D.sales, fy, false);
  const jwP=dsPivot(D.sales, fy, true);
  const purP=dsPivot(D.pur, fy, undefined);
  const inFy=r=>dsFyOf(+r.Yr,+r.Mth)===fy;
  const ownMt=D.sales.filter(r=>r.JW!=="Y"&&inFy(r)).reduce((a,r)=>a+num(r.Qty),0);
  const jwMt =D.sales.filter(r=>r.JW==="Y"&&inFy(r)).reduce((a,r)=>a+num(r.Qty),0);
  // Wheels India throughput
  const isW=s=>/WHEELS INDIA/i.test(s||"");
  let recv=0,disp=0;
  D.jw.forEach(r=>{ if(dsFyOf(+r.Yr,+r.Mth)!==fy)return;
    if(isW(r.CardName)&&/VENDOR/i.test(r.CardName)&&/^Received/.test(r.Kind)) recv+=num(r.InQty);
    if(isW(r.CardName)&&/CUSTOMER/i.test(r.CardName)&&/^Dispatched/.test(r.Kind)) disp+=num(r.OutQty); });
  const held=D.wstk.reduce((a,r)=>a+num(r.Quantity),0);
  const wInv=D.sales.filter(r=>r.JW==="Y"&&isW(r.CardName)&&inFy(r)).reduce((a,r)=>a+num(r.Qty),0);
  // warehouse-wise (category x warehouse)
  const wd={}, ws=new Set(), wt={};
  STOCK.forEach(r=>{ const q=num(r.OnHand), c=r.Category||"8. OTHERS"; (wd[c]??={})[r.WhsCode]=(wd[c][r.WhsCode]||0)+q; ws.add(r.WhsCode); wt[r.WhsCode]=(wt[r.WhsCode]||0)+q; });
  const whCats=Object.keys(wd).sort(), whs=[...ws].sort();
  const whGrand=Object.values(wt).reduce((a,b)=>a+b,0);
  // production today / month-to-date
  const PC=["Today Prime Nos","Today Defective Nos","Today Scrap Nos","Today Prime Qty","Today Defective Qty","Today Scrap Qty","Month Prime Nos","Month Defective Nos","Month Scrap Nos","Month Prime Qty","Month Defective Qty","Month Scrap Qty"];
  const prodRows=D.prod.map(r=>({ name:(r["Machine Name"]||r["Machine Code"]||""), vals:PC.map(c=>num(r[c])) }));
  const prodTot=PC.map((_,i)=>prodRows.reduce((a,r)=>a+r.vals[i],0));
  const gen = D.meta.generated ? new Date(D.meta.generated) : new Date();
  const asof = gen.toLocaleString("en-IN",{day:"2-digit",month:"short",year:"numeric",hour:"2-digit",minute:"2-digit",timeZone:"Asia/Kolkata"});
  const dateDMY = gen.toLocaleDateString("en-GB",{day:"2-digit",month:"2-digit",year:"numeric",timeZone:"Asia/Kolkata"}); // DD/MM/YYYY
  return { fy, asof, dateDMY, coilArr, t38, salesP, jwP, purP, ownMt, jwMt, recv, disp, held, wInv, wd, whCats, whs, wt, whGrand, prodRows, prodTot };
}
function dailyStockSvg(M){
  // Two-column layout (mirrors the BSC Excel pivot sheet):
  //   LEFT  = HR Coil Stock (compact: Item | 38 | Grand Total)
  //   RIGHT = date box, then Sales / Purchase / Warehousewise tables.
  const salesN=(M.salesP.months||[]).length, purN=(M.purP.months||[]).length, whN=(M.whs||[]).length;
  const MW=60, CATW=138, GRW=88;                    // fixed right-column widths (no stretch-to-fill)
  const COILW=205+72+86;                            // left HR-coil table width
  const rightNeeded=Math.max(CATW+Math.max(1,salesN,purN)*MW+GRW, CATW+Math.max(1,whN)*MW+GRW, 200);
  const L=16, W=L+COILW+24+rightNeeded+L, R=W-L;
  const els=[];
  const rect=(x,yy,w,h,f)=>els.push(`<rect x="${x}" y="${yy}" width="${w}" height="${h}" fill="${f}"/>`);
  const txt=(x,yy,s,o={})=>els.push(`<text x="${x}" y="${yy}" font-family="DejaVu Sans" font-size="${o.size||9}"${o.bold?' font-weight="bold"':''} fill="${o.fill||'#222'}" text-anchor="${o.anchor||'start'}">${esc2(s)}</text>`);
  const put=(c,yy,s,o)=>{ if(c.align==="r") txt(c.x+c.w-5,yy,s,{...o,anchor:"end"}); else if(c.align==="c") txt(c.x+c.w/2,yy,s,{...o,anchor:"middle"}); else txt(c.x+5,yy,s,{...o,anchor:"start"}); };
  // draw a table with its own origin x0/y0; returns the y after the table.
  const GC="#c4d0da";
  function drawTable(ox, oy, title, cols, rows, headH){
    let x=ox; cols.forEach(c=>{ c.x=x; x+=c.w; }); const tw=x-ox; let y=oy;
    rect(ox,y,tw,23,"#ffe08a"); txt(ox+6,y+16,title,{size:13.5,bold:true,fill:"#5a4500"}); y+=23;
    const gridTop=y; const rowYs=[y];
    const hH=headH||25; rect(ox,y,tw,hH,"#dbeaf5");
    cols.forEach(c=>{ if(c.sub){ put(c,y+11,c.t,{size:10,bold:true,fill:"#1a2a3a"}); put(c,y+hH-4,c.sub,{size:10,bold:true,fill:"#1a2a3a"}); } else put(c,y+hH/2+4,c.t,{size:11.5,bold:true,fill:"#1a2a3a"}); });
    y+=hH; rowYs.push(y);
    const rH=23;
    rows.forEach((r,ri)=>{ if(r.gt) rect(ox,y,tw,rH,"#dbeaf5"); else if(ri%2) rect(ox,y,tw,rH,"#f7fafc");
      cols.forEach((c,ci)=>put(c,y+16,r.v[ci]==null?"":String(r.v[ci]),{size:11.5,bold:!!r.gt,fill:"#1a2233"})); y+=rH; rowYs.push(y); });
    // gridlines: a line under every row, and between every column
    rowYs.forEach(yy=>rect(ox,yy,tw,1,GC));
    cols.forEach(c=>rect(c.x,gridTop,1,y-gridTop,GC)); rect(ox+tw,gridTop,1,y-gridTop,GC);
    els.push(`<rect x="${ox}" y="${oy}" width="${tw}" height="${y-oy}" fill="none" stroke="#9fb3c4" stroke-width="1"/>`);
    return y;
  }
  // title bar
  rect(0,0,W,36,"#2f9fe0"); txt(W/2,24,"BHARAT STEEL (CHENNAI) PRIVATE LIMITED",{size:20,bold:true,fill:"#ffffff",anchor:"middle"});
  const startY=50;
  // ---- LEFT: HR coil stock ----
  const coilCols=[{t:"Row Labels",w:205,align:"l"},{t:"38",w:72,align:"r"},{t:"Grand Total",w:86,align:"r"}];
  const coilRows=M.coilArr.map(([n,q])=>({v:[n,f3IN(q),f3IN(q)]})).concat([{v:["Grand Total",f3IN(M.t38),f3IN(M.t38)],gt:true}]);
  const LW=COILW;
  const leftY=drawTable(L, startY, "BHARAT HR COIL STOCK (Warehouse 38 · MT)", coilCols, coilRows);
  // ---- RIGHT column ----
  const xR = L + LW + 24, rightW = R - xR;
  let ry = startY;
  rect(xR, ry, 210, 27, "#ffe08a"); txt(xR+105, ry+18, M.dateDMY, {size:16,bold:true,fill:"#5a4500",anchor:"middle"}); ry += 40;
  function pivotCols(months){
    return [{t:"Row Labels",w:CATW,align:"l"}].concat(months.map(i=>({t:DS_FYMON[i],w:MW,align:"r"}))).concat([{t:"Grand Total",w:GRW,align:"r"}]);
  }
  function pivotRows(P){
    const rows=P.cats.map(c=>{ const rt=P.months.reduce((a,i)=>a+(P.data[c][i]||0),0);
      return {v:[c].concat(P.months.map(i=>P.data[c][i]?f0IN(P.data[c][i]):"")).concat([f0IN(rt)])}; });
    rows.push({v:["Grand Total"].concat(P.months.map(i=>f0IN(P.tot[i]||0))).concat([f0IN(Object.values(P.tot).reduce((a,b)=>a+b,0))]), gt:true});
    return rows;
  }
  // Sales
  if(M.salesP.cats.length) ry=drawTable(xR, ry, "BHARAT SALES REPORT (own material, excl. job work · MT)", pivotCols(M.salesP.months), pivotRows(M.salesP));
  else ry=drawTable(xR, ry, "BHARAT SALES REPORT (MT)", [{t:"Row Labels",w:rightW,align:"l"}], [{v:["No data."]}]);
  ry+=16;
  // Purchase
  if(M.purP.cats.length) ry=drawTable(xR, ry, "BHARAT PURCHASE REPORT (MT)", pivotCols(M.purP.months), pivotRows(M.purP));
  else ry=drawTable(xR, ry, "BHARAT PURCHASE REPORT (MT)", [{t:"Row Labels",w:rightW,align:"l"}], [{v:["No data."]}]);
  ry+=16;
  // Warehousewise
  {
    const cols=[{t:"Row Labels",w:CATW,align:"l"}].concat(M.whs.map(w=>({t:w,w:MW,align:"r"}))).concat([{t:"Grand Total",w:GRW,align:"r"}]);
    const rows=M.whCats.map(c=>{ const rt=M.whs.reduce((a,w)=>a+(M.wd[c][w]||0),0);
      return {v:[c].concat(M.whs.map(w=>M.wd[c][w]?f0IN(M.wd[c][w]):"")).concat([f0IN(rt)])}; });
    rows.push({v:["Grand Total"].concat(M.whs.map(w=>f0IN(M.wt[w]||0))).concat([f0IN(M.whGrand)]), gt:true});
    ry=drawTable(xR, ry, "WAREHOUSEWISE STOCK (MT)", cols, rows);
  }
  const H=Math.max(leftY, ry)+28;
  txt(L, H-10, "Computer-generated report - may contain mistakes.  Bharat Steel (Chennai) Pvt. Ltd. · info@bharatsteels.in  ·  As on "+M.asof, {size:9,fill:"#999"});
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}"><rect width="${W}" height="${H}" fill="#ffffff"/>${els.join("")}</svg>`;
}
async function buildDailyStockPng(){
  let Resvg; try{ Resvg=(await import("@resvg/resvg-js")).Resvg; }catch(e){ throw new Error("resvg-js not available on server: "+e.message); }
  const ff=prodFontFiles();
  const svg=dailyStockSvg(await dailyStockModel());
  const r=new Resvg(svg, { fitTo:{ mode:"zoom", value:2.5 }, font:{ fontFiles:ff, loadSystemFonts: ff.length===0, defaultFontFamily:"DejaVu Sans" }, background:"#ffffff" });
  return Buffer.from(r.render().asPng());
}
// ===== Ashok Leyland daily stock report (image) =====
async function alStockModel(){
  const DATA_BASE = process.env.DATA_BASE || "https://raw.githubusercontent.com/BSC23609/bsc-stock-data/main";
  const g = u => fetch(DATA_BASE+"/"+u+"?t="+Date.now()).then(r=>r.ok?r.text():"").catch(()=>"");
  const [stockTxt, coilsTxt] = await Promise.all([g("al_stock.csv"), g("al_coils.csv")]);
  const stock = parseCsvSrv(stockTxt), coils = parseCsvSrv(coilsTxt);
  const num = v => parseFloat(v)||0;
  const catOf = n => /COIL/i.test(n||"") ? "coil" : (/PLATE/i.test(n||"") ? "plate" : "sheet");
  const ageDaysSrv = s => { const m=String(s||"").slice(0,10).match(/^(\d{4})-(\d{2})-(\d{2})/); if(!m) return null; const t=new Date(); const n=Math.round((Date.UTC(t.getFullYear(),t.getMonth(),t.getDate())-Date.UTC(+m[1],+m[2]-1,+m[3]))/86400000); return n>=0?n:null; };
  // one row per coil/piece (from al_coils.csv), sorted by aging DESCENDING (oldest first; no-date last)
  function pieces(cat){
    const k = x => (x.aging==null ? -1 : x.aging);
    return coils.filter(c=>catOf(c.ItemName)===cat).map(c=>({
      name:c.ItemName||"", coil:c.CoilNo||"", grade:c.Grade||"",
      thk:num(c.Thickness), wid:num(c.Width), qty:num(c.Quantity),
      aging: ageDaysSrv(c.GRPODate)
    })).sort((a,b)=> (k(b)-k(a)) || a.name.localeCompare(b.name) || String(a.coil).localeCompare(String(b.coil)));
  }
  const coilP = pieces("coil"), plateP = pieces("plate"), sheetP = pieces("sheet");
  const tot = arr => ({ mt: arr.reduce((a,r)=>a+r.qty,0), n: arr.length, items: new Set(arr.map(r=>r.name)).size });
  const coilT = tot(coilP), plateT = tot(plateP), sheetT = tot(sheetP);
  const asof = new Date().toLocaleString("en-IN",{day:"2-digit",month:"short",year:"numeric",hour:"2-digit",minute:"2-digit",timeZone:"Asia/Kolkata"});
  const dateDMY = new Date().toLocaleDateString("en-GB",{day:"2-digit",month:"2-digit",year:"numeric",timeZone:"Asia/Kolkata"});
  return { coilP, plateP, sheetP, coilT, plateT, sheetT, totalMt: coilT.mt+plateT.mt+sheetT.mt, asof, dateDMY };
}
function alStockSvg(M){
  const els=[];
  const rect=(x,yy,w,h,f)=>els.push(`<rect x="${x}" y="${yy}" width="${w}" height="${h}" fill="${f}"/>`);
  const txt=(x,yy,s,o={})=>els.push(`<text x="${x}" y="${yy}" font-family="DejaVu Sans" font-size="${o.size||9}"${o.bold?' font-weight="bold"':''} fill="${o.fill||'#222'}" text-anchor="${o.anchor||'start'}">${esc2(s)}</text>`);
  const put=(c,yy,s,o)=>{ if(c.align==="r") txt(c.x+c.w-6,yy,s,{...o,anchor:"end"}); else if(c.align==="c") txt(c.x+c.w/2,yy,s,{...o,anchor:"middle"}); else txt(c.x+6,yy,s,{...o,anchor:"start"}); };
  const GC="#c4d0da";
  const dimT=x=>x>0?String(Math.round(x*100)/100):"";   // thickness: 2, 3.8, 5.8
  const dimW=x=>x>0?String(Math.round(x)):"";            // width (mm): 1250
  function drawTable(ox, oy, title, cols, rows){
    let x=ox; cols.forEach(c=>{ c.x=x; x+=c.w; }); const tw=x-ox; let y=oy;
    rect(ox,y,tw,23,"#ffe08a"); txt(ox+8,y+16,title,{size:13.5,bold:true,fill:"#5a4500"}); y+=23;
    const gridTop=y; const rowYs=[y]; const hH=25; rect(ox,y,tw,hH,"#dbeaf5");
    cols.forEach(c=>put(c,y+hH/2+4,c.t,{size:11.5,bold:true,fill:"#1a2a3a"}));
    y+=hH; rowYs.push(y); const rH=23;
    rows.forEach((r,ri)=>{ if(r.gt) rect(ox,y,tw,rH,"#dbeaf5"); else if(ri%2) rect(ox,y,tw,rH,"#f7fafc");
      cols.forEach((c,ci)=>put(c,y+16,r.v[ci]==null?"":String(r.v[ci]),{size:11.5,bold:!!r.gt,fill:"#1a2233"})); y+=rH; rowYs.push(y); });
    rowYs.forEach(yy=>rect(ox,yy,tw,1,GC));
    cols.forEach(c=>rect(c.x,gridTop,1,y-gridTop,GC)); rect(ox+tw,gridTop,1,y-gridTop,GC);
    els.push(`<rect x="${ox}" y="${oy}" width="${tw}" height="${y-oy}" fill="none" stroke="#9fb3c4" stroke-width="1"/>`);
    return y;
  }
  const cols = coilLabel => [
    {t:"Item", w:330, align:"l"},
    {t:coilLabel, w:175, align:"l"},
    {t:"Grade", w:160, align:"l"},
    {t:"Qty (MT)", w:120, align:"r"},
    {t:"Aging", w:80, align:"r"},
  ];
  const tableW = 330+175+160+120+80;
  const L=16, W=L+tableW+L;
  rect(0,0,W,36,"#2f9fe0"); txt(W/2,24,"ASHOK LEYLAND — STOCK AT BHARAT STEEL (CHENNAI)",{size:18,bold:true,fill:"#ffffff",anchor:"middle"});
  let y=50;
  rect(L,y,210,27,"#ffe08a"); txt(L+105,y+18,"As on "+M.dateDMY,{size:14,bold:true,fill:"#5a4500",anchor:"middle"});
  txt(W-L, y+18, "Total "+f3IN(M.totalMt)+" MT", {size:14,bold:true,fill:"#0e2a47",anchor:"end"}); y+=40;
  // one row per piece, with its coil number; sorted by aging descending
  function section(title, rowsData, T, coilLabel, unitWord, emptyMsg){
    const rows = rowsData.map(r=>({v:[r.name, r.coil||"-", r.grade, f3IN(r.qty), (r.aging!=null?String(r.aging):"")]}))
      .concat([{v:["Grand Total","","",f3IN(T.mt),""],gt:true}]);
    return drawTable(L, y, title+"  ("+T.items+" items · "+f3IN(T.mt)+" MT · "+T.n+" "+unitWord+")",
      cols(coilLabel), rowsData.length?rows:[{v:[emptyMsg,"","","",""]}]);
  }
  // 1. Coils  2. Plates  3. Sheets  (each: one row per piece, aging ↓)
  y = section("COILS",  M.coilP,  M.coilT,  "Coil No",     "coils",  "No coil stock.");  y += 18;
  y = section("PLATES", M.plateP, M.plateT, "Source coil", "pieces", "No plate stock."); y += 18;
  y = section("SHEETS", M.sheetP, M.sheetT, "Source coil", "pieces", "No sheet stock.");
  const H = y+28;
  txt(L, H-10, "Computer-generated report - may contain mistakes.  Bharat Steel (Chennai) Pvt. Ltd. · info@bharatsteels.in  ·  As on "+M.asof, {size:9,fill:"#999"});
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}"><rect width="${W}" height="${H}" fill="#ffffff"/>${els.join("")}</svg>`;
}
async function buildAlStockPng(){
  let Resvg; try{ Resvg=(await import("@resvg/resvg-js")).Resvg; }catch(e){ throw new Error("resvg-js not available on server: "+e.message); }
  const ff=prodFontFiles();
  const svg=alStockSvg(await alStockModel());
  const r=new Resvg(svg, { fitTo:{ mode:"zoom", value:2.5 }, font:{ fontFiles:ff, loadSystemFonts: ff.length===0, defaultFontFamily:"DejaVu Sans" }, background:"#ffffff" });
  return Buffer.from(r.render().asPng());
}

// ===== Ashok Leyland STOCK STATEMENT image (in-house coils: received -> produced -> sold -> balance) =====
async function alStmtModel(){
  const DATA_BASE = process.env.DATA_BASE || "https://raw.githubusercontent.com/BSC23609/bsc-stock-data/main";
  const g = u => fetch(DATA_BASE+"/"+u+"?t="+Date.now()).then(r=>r.ok?r.text():"").catch(()=>"");
  const [stmtTxt, salesTxt] = await Promise.all([g("al_statement.csv"), g("al_sales.csv")]);
  const STMT = parseCsvSrv(stmtTxt), SALES = parseCsvSrv(salesTxt);
  const num=v=>parseFloat(v)||0;
  const key=s=>(s||"").toUpperCase().trim();
  const ageDaysSrv = s => { const m=String(s||"").slice(0,10).match(/^(\d{4})-(\d{2})-(\d{2})/); if(!m) return null; const t=new Date(); const n=Math.round((Date.UTC(t.getFullYear(),t.getMonth(),t.getDate())-Date.UTC(+m[1],+m[2]-1,+m[3]))/86400000); return n>=0?n:null; };
  const pcsOf=(name,qty)=>{const m=String(name||"").match(/(\d+(?:\.\d+)?)X(\d+)X(\d+)/i);if(!m)return null;const per=(+m[1])*(+m[2])*(+m[3])*7.85e-9;return per>0?Math.round(qty/per):null;};
  const ctlLen=(name,len)=>{const L=Math.round(num(len));const n=String(name||"");return (L>0&&/CTL/i.test(n))?n.replace(/CTL/ig,L):n;};
  const seen=new Set();
  const sal=SALES.filter(r=>{const k=[r.DocNum,r.BatchNum,r.ItemCode,r.Qty,r.Date].join("|");if(seen.has(k))return false;seen.add(k);return true;});
  const salesBy=new Map(); sal.forEach(r=>{const k=key(r.CoilNo);if(!salesBy.has(k))salesBy.set(k,[]);salesBy.get(k).push(r);});
  const groups=new Map(); STMT.forEach(r=>{const k=key(r.CoilNo)||("batch:"+r.BatchNum);if(!groups.has(k))groups.set(k,[]);groups.get(k).push(r);});
  const recs=[];
  groups.forEach((gp,k)=>{
    const coil=gp.find(r=>r.Cat==="coil");
    const prod=gp.filter(r=>r.Cat!=="coil");
    const sales=salesBy.get(k)||[];
    const recvDate=coil?coil.Date:(prod[0]?prod[0].Date:"");
    const coilQty=coil?num(coil.Qty):0;
    const coilItem=coil?coil.ItemName:"";   // GRPO = received coil only (no "cut from" fallback)
    const producedTot=prod.reduce((s,r)=>s+num(r.Qty),0);
    const soldTot=sales.reduce((s,r)=>s+num(r.Qty),0);
    const producedPcs=prod.reduce((s,r)=>s+(pcsOf(r.ItemName,num(r.Qty))||0),0);
    const soldPcs=sales.reduce((s,r)=>s+(pcsOf(r.ItemName,num(r.Qty))||0),0);
    const coilIssued=gp.filter(r=>r.Cat==="coil").reduce((s,r)=>s+num(r.IssuedQty),0);
    let scrap=coilIssued-producedTot; if(!(scrap>0.02&&coilIssued>0&&scrap<=0.10*coilIssued))scrap=0;
    const balance=gp.reduce((s,r)=>s+num(r.OnHand),0);
    const balPcs=gp.reduce((s,r)=>s+(r.Cat==="coil"?(num(r.OnHand)>0.01?1:0):(pcsOf(r.ItemName,num(r.OnHand))||0)),0);
    const prodDate=prod.map(r=>r.Date).filter(Boolean).sort()[0]||"";
    const salesDate=(function(){const d=sales.map(r=>r.Date).filter(Boolean).sort();return d.length?d[d.length-1]:"";})();
    const ag=ageDaysSrv(recvDate); const aging=(ag==null?-1:ag);
    const grade=coil?coil.Grade:(prod[0]?prod[0].Grade:"");
    const coilPcs=coil?1:null;
    const hasCoil=!!coil;
    const grpoDate=coil?coil.Date:"";
    const coilItemCode=coil?coil.ItemCode:"";
    const grpoCoilNo=coil?coil.CoilNo:"";
    const mkLine=r=>{const nm=ctlLen(r.ItemName,r.Length);return {date:r.Date,code:r.ItemCode,name:nm,coilNo:r.CoilNo,qty:num(r.Qty),pcs:pcsOf(nm,num(r.Qty))};};
    const prodLines=prod.slice().sort((a,b)=>String(a.Date).localeCompare(String(b.Date))).map(mkLine);
    const saleLines=sales.slice().sort((a,b)=>String(a.Date).localeCompare(String(b.Date))).map(r=>Object.assign(mkLine(r),{customer:r.Customer}));
    const e=0.01; let status;
    if(producedTot<=e&&coilQty>e&&balance>e)status="Coil in stock";
    else if(producedTot>e&&balance<=e)status="Sold out";
    else if(producedTot>e&&soldTot>e&&balance>e)status="Partly sold";
    else if(producedTot>e&&soldTot<=e)status="In stock (cut)";
    else if(balance>e)status="In stock";
    else status="Closed";
    recs.push({coilNo:(coil?coil.CoilNo:(gp[0].CoilNo||"-")),hasCoil,grpoDate,coilItemCode,grpoCoilNo,recvDate,coilItem,grade,coilQty,coilPcs,prodLines,saleLines,prodDate,salesDate,producedTot,soldTot,producedPcs,soldPcs,scrap,balance,balPcs,aging,status});
  });
  const list=recs.filter(r=>r.balance>0.01).sort((a,b)=>String(a.recvDate||"9").localeCompare(String(b.recvDate||"9")));
  const T={coils:list.length, prodMt:list.reduce((s,r)=>s+r.producedTot,0), soldMt:list.reduce((s,r)=>s+r.soldTot,0), balMt:list.reduce((s,r)=>s+r.balance,0)};
  const asof=new Date().toLocaleString("en-IN",{day:"2-digit",month:"short",year:"numeric",hour:"2-digit",minute:"2-digit",timeZone:"Asia/Kolkata"});
  const dateDMY=new Date().toLocaleDateString("en-GB",{day:"2-digit",month:"2-digit",year:"numeric",timeZone:"Asia/Kolkata"});
  return {list,T,asof,dateDMY};
}
function alStmtSvg(M){
  const els=[];
  const rect=(x,yy,w,h,f)=>els.push(`<rect x="${x}" y="${yy}" width="${w}" height="${h}" fill="${f}"/>`);
  const line=(x,yy,w,h,f)=>els.push(`<rect x="${x}" y="${yy}" width="${w}" height="${h}" fill="${f}"/>`);
  const txt=(x,yy,s,o={})=>els.push(`<text x="${x}" y="${yy}" font-family="DejaVu Sans" font-size="${o.size||9}"${o.bold?' font-weight="bold"':''}${o.italic?' font-style="italic"':''} fill="${o.fill||'#222'}" text-anchor="${o.anchor||'start'}">${esc2(s)}</text>`);
  const GC="#c4d0da", SEP="#9fb3c4";
  const fdmy2=s=>{const m=String(s||"").slice(0,10).match(/^(\d{4})-(\d{2})-(\d{2})/);return m?(m[3]+"-"+m[2]+"-"+m[1]):"";};
  const cut=(s,n)=>{s=String(s||"");return s.length>n?s.slice(0,n-1)+"…":s;};
  // detailed grouped layout (matches the web): GRPO / Production / Sales each with Date, Item Code, Item Name, Coil No, Qty, Pcs
  const grp=g=>[
    {k:g+"Date",t:"Date",     w:74,  align:"l", g},
    {k:g+"Code",t:"Item Code",w:122, align:"l", g},
    {k:g+"Item",t:"Item Name",w:176, align:"l", g},
    {k:g+"Coil",t:"Coil No",  w:100, align:"l", g},
    {k:g+"Qty", t:"Qty",      w:58,  align:"r", g},
    {k:g+"Pcs", t:"Pcs",      w:38,  align:"r", g},
  ];
  const C=[...grp("grpo"),...grp("prod"),...grp("sale"),
    {k:"dQty",t:"Qty",  w:58, align:"r", g:"diff"},
    {k:"dPcs",t:"Pcs",  w:38, align:"r", g:"diff"},
    {k:"age", t:"Aging",w:46, align:"r", g:"meta"},
    {k:"stat",t:"Status",w:98,align:"l", g:"meta"},
  ];
  let x=16; C.forEach(c=>{c.x=x;x+=c.w;}); const col=k=>C.find(c=>c.k===k);
  const tw=x-16; const W=tw+32;
  const put=(c,yy,s,o)=>{ if(c.align==="r") txt(c.x+c.w-6,yy,s,{...o,anchor:"end"}); else txt(c.x+6,yy,s,o); };
  const span2=["age","stat"];
  const sepX=[col("prodDate").x, col("saleDate").x, col("dQty").x, col("age").x, col("stat").x];
  // --- title ---
  rect(0,0,W,36,"#2f9fe0"); txt(W/2,24,"ASHOK LEYLAND — STOCK STATEMENT (IN-HOUSE)",{size:17,bold:true,fill:"#ffffff",anchor:"middle"});
  let y=50;
  rect(16,y,210,27,"#ffe08a"); txt(121,y+18,"As on "+M.dateDMY,{size:13,bold:true,fill:"#5a4500",anchor:"middle"});
  txt(W-16,y+18,M.T.coils+" coils · Balance "+f3IN(M.T.balMt)+" MT",{size:13,bold:true,fill:"#0e2a47",anchor:"end"}); y+=38;
  // --- two-tier header ---
  const gridTop=y; const h1=22, h2=20;
  rect(16,y,tw,h1,"#d3e3f2");
  rect(16,y+h1,tw,h2,"#e7f0f8");
  span2.forEach(k=>{ const c=col(k); const lx=c.align==="r"?c.x+c.w-6:c.x+6; txt(lx,y+(h1+h2)/2+4,c.t,{size:10,bold:true,fill:"#15314e",anchor:c.align==="r"?"end":"start"}); });
  const grpSpan=(g,label)=>{ const cc=C.filter(c=>c.g===g); const x0=cc[0].x, x1=cc[cc.length-1].x+cc[cc.length-1].w; txt((x0+x1)/2,y+15,label,{size:11,bold:true,fill:"#15314e",anchor:"middle"}); };
  grpSpan("grpo","GRPO — coil received");
  grpSpan("prod","Production — cut to sheets / plates");
  grpSpan("sale","Sales");
  grpSpan("diff","Balance");
  C.filter(c=>!span2.includes(c.k)).forEach(c=>put(c,y+h1+15,c.t,{size:9.5,bold:true,fill:"#2a3a4a"}));
  y+=h1+h2;
  const bodyTop=y, rH=22;
  const seps=[gridTop, bodyTop];
  if(!M.list.length){ txt(22,y+15,"No in-house stock.",{size:11,fill:"#888"}); y+=rH; seps.push(y); }
  M.list.forEach((r,ri)=>{
    const rows=Math.max(1, r.prodLines.length, r.saleLines.length);
    const by=y, blockH=rows*rH;
    if(ri%2) rect(16,by,tw,blockH,"#f7fafc");
    // GRPO — received coil only (top of block; blank for cut stock)
    if(r.hasCoil){
      put(col("grpoDate"),by+14,fdmy2(r.grpoDate),{size:9.5,fill:"#1a2233"});
      put(col("grpoCode"),by+14,cut(r.coilItemCode,18),{size:9,fill:"#667"});
      put(col("grpoItem"),by+12,cut(r.coilItem,27),{size:9.5,fill:"#1a2233"});
      if(r.grade) put(col("grpoItem"),by+21,cut(r.grade,30),{size:7.5,fill:"#8a94a0"});
      put(col("grpoCoil"),by+14,cut(r.grpoCoilNo,15),{size:9.5,bold:true,fill:"#12304d"});
      put(col("grpoQty"),by+14,(r.coilQty?f3IN(r.coilQty):""),{size:9.5,bold:true,fill:"#1a2233"});
      put(col("grpoPcs"),by+14,(r.coilPcs!=null?String(r.coilPcs):""),{size:9.5,fill:"#1a2233"});
    }
    // Production lines
    r.prodLines.forEach((p,i)=>{ const ry=by+i*rH;
      put(col("prodDate"),ry+14,fdmy2(p.date),{size:9.5,fill:"#1a2233"});
      put(col("prodCode"),ry+14,cut(p.code,18),{size:9,fill:"#667"});
      put(col("prodItem"),ry+14,cut(p.name,27),{size:9.5,fill:"#1a2233"});
      put(col("prodCoil"),ry+14,cut(p.coilNo,15),{size:9.5,fill:"#1a2233"});
      put(col("prodQty"),ry+14,(p.qty?f3IN(p.qty):""),{size:9.5,fill:"#1a2233"});
      put(col("prodPcs"),ry+14,(p.pcs!=null?String(p.pcs):""),{size:9.5,fill:"#1a2233"});
    });
    // Sales lines
    r.saleLines.forEach((s,i)=>{ const ry=by+i*rH;
      put(col("saleDate"),ry+14,fdmy2(s.date),{size:9.5,fill:"#1a2233"});
      put(col("saleCode"),ry+14,cut(s.code,18),{size:9,fill:"#667"});
      put(col("saleItem"),ry+14,cut(s.name,27),{size:9.5,fill:"#1a2233"});
      put(col("saleCoil"),ry+14,cut(s.coilNo,15),{size:9.5,fill:"#1a2233"});
      put(col("saleQty"),ry+14,(s.qty?f3IN(s.qty):""),{size:9.5,fill:"#1a2233"});
      put(col("salePcs"),ry+14,(s.pcs!=null?String(s.pcs):""),{size:9.5,fill:"#1a2233"});
    });
    // Balance + Aging + Status — once per coil (top of block)
    put(col("dQty"),by+14,f3IN(r.balance),{size:9.5,bold:true,fill:(r.balance>0.0005?"#1e63c7":"#8a94a0")});
    put(col("dPcs"),by+14,(r.balPcs?String(r.balPcs):""),{size:9.5,bold:true,fill:(r.balPcs>0?"#1e63c7":"#8a94a0")});
    put(col("age"),by+14,(r.aging>=0?String(r.aging):""),{size:9.5,fill:"#1a2233"});
    put(col("stat"),by+14,cut(r.status,15),{size:9,fill:"#333"});
    y+=blockH; seps.push(y);
  });
  // grid
  seps.forEach(yy=>line(16,yy,tw,1,GC));
  C.forEach(c=>{ const dark=sepX.includes(c.x); line(c.x,gridTop,1,y-gridTop,dark?SEP:GC); });
  line(16+tw,gridTop,1,y-gridTop,GC);
  line(16,bodyTop,tw,1,SEP);
  els.push(`<rect x="16" y="${gridTop}" width="${tw}" height="${y-gridTop}" fill="none" stroke="${SEP}" stroke-width="1"/>`);
  const H=y+26;
  txt(16,H-9,"Computer-generated · Bharat Steel (Chennai) Pvt. Ltd. · GRPO = received coil only · Production / Sales list each cut line.  As on "+M.asof,{size:8.5,fill:"#999"});
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}"><rect width="${W}" height="${H}" fill="#ffffff"/>${els.join("")}</svg>`;
}
async function buildAlStmtPng(){
  let Resvg; try{ Resvg=(await import("@resvg/resvg-js")).Resvg; }catch(e){ throw new Error("resvg-js not available on server: "+e.message); }
  const ff=prodFontFiles();
  const svg=alStmtSvg(await alStmtModel());
  const r=new Resvg(svg, { fitTo:{ mode:"zoom", value:2 }, font:{ fontFiles:ff, loadSystemFonts: ff.length===0, defaultFontFamily:"DejaVu Sans" }, background:"#ffffff" });
  return Buffer.from(r.render().asPng());
}
// Multi-page, landscape A2 PDF of the detailed statement (pure pdfkit — safe on Vercel).
async function buildAlStmtPdf(){
  let PDFDocument; try { PDFDocument=(await import("pdfkit")).default; } catch(e){ throw new Error("pdfkit not available on server: "+e.message); }
  const M = await alStmtModel();
  const doc = new PDFDocument({ size:"A2", layout:"landscape", margin:28 });
  const chunks=[]; doc.on("data",c=>chunks.push(c)); const done=new Promise(r=>doc.on("end",r));
  const PW=1684, L=28, R=PW-28, W=R-L, BOT=1190-28;
  const grp=g=>[
    {k:g+"Date",t:"Date",     w:58, a:"left",  g},
    {k:g+"Code",t:"Item Code",w:84, a:"left",  g},
    {k:g+"Item",t:"Item Name",w:150,a:"left",  g},
    {k:g+"Coil",t:"Coil No",  w:86, a:"left",  g},
    {k:g+"Qty", t:"Qty",      w:50, a:"right", g},
    {k:g+"Pcs", t:"Pcs",      w:32, a:"right", g},
  ];
  const cols=[...grp("grpo"),...grp("prod"),...grp("sale"),
    {k:"dQty",t:"Qty",  w:50, a:"right", g:"diff"},
    {k:"dPcs",t:"Pcs",  w:32, a:"right", g:"diff"},
    {k:"age", t:"Aging",w:36, a:"right", g:"meta"},
    {k:"stat",t:"Status",w:80,a:"left",  g:"meta"},
  ];
  const sumW=cols.reduce((a,c)=>a+c.w,0), scale=W/sumW; let cx=L;
  cols.forEach(c=>{ c.w=c.w*scale; c.x=cx; cx+=c.w; });
  const col=k=>cols.find(c=>c.k===k);
  const groups=[["grpo","GRPO — coil received"],["prod","Production — cut to sheets / plates"],["sale","Sales"],["diff","Balance"]];
  const fdmy2=s=>{const m=String(s||"").slice(0,10).match(/^(\d{4})-(\d{2})-(\d{2})/);return m?(m[3]+"-"+m[2]+"-"+m[1]):"";};
  const cut=(s,n)=>{s=String(s==null?"":s);return s.length>n?s.slice(0,n-1)+"…":s;};
  const cell=(c,yy,s,o={})=>{ doc.fillColor(o.fill||"#1a2233").font(o.bold?"Helvetica-Bold":"Helvetica").fontSize(o.size||7); doc.text(s==null?"":String(s), c.x+3, yy, {width:c.w-6, align:c.a, lineBreak:false}); };
  const g1=16, g2=14, rowH=13;
  let y=28;
  function brand(){
    doc.rect(L,y,W,30).fill("#2f9fe0");
    doc.fillColor("#fff").font("Helvetica-Bold").fontSize(15).text("ASHOK LEYLAND — STOCK STATEMENT (IN-HOUSE)", L, y+8, {width:W, align:"center"});
    y+=36;
    doc.rect(L,y,200,20).fill("#ffe08a"); doc.fillColor("#5a4500").font("Helvetica-Bold").fontSize(10).text("As on "+M.dateDMY, L+8, y+5, {lineBreak:false});
    doc.fillColor("#0e2a47").font("Helvetica-Bold").fontSize(10).text(M.T.coils+" coils · Balance "+f3IN(M.T.balMt)+" MT", L, y+5, {width:W-4, align:"right", lineBreak:false});
    y+=28;
  }
  function headRow(){
    doc.rect(L,y,W,g1).fill("#d3e3f2"); doc.rect(L,y+g1,W,g2).fill("#e7f0f8");
    doc.fillColor("#15314e").font("Helvetica-Bold").fontSize(7.5);
    groups.forEach(([g,label])=>{ const cc=cols.filter(c=>c.g===g); const x0=cc[0].x, x1=cc[cc.length-1].x+cc[cc.length-1].w; doc.text(label, x0, y+5, {width:x1-x0, align:"center", lineBreak:false}); });
    ["age","stat"].forEach(k=>{ const c=col(k); doc.text(c.t, c.x+3, y+(g1+g2)/2-3, {width:c.w-6, align:c.a, lineBreak:false}); });
    doc.fillColor("#2a3a4a").font("Helvetica-Bold").fontSize(6.8);
    cols.filter(c=>c.g!=="meta").forEach(c=>doc.text(c.t, c.x+3, y+g1+4, {width:c.w-6, align:c.a, lineBreak:false}));
    y+=g1+g2;
    doc.moveTo(L,y).lineTo(R,y).lineWidth(0.8).strokeColor("#9fb3c4").stroke();
  }
  function ensure(h){ if(y+h>BOT){ doc.addPage(); y=28; headRow(); return true; } return false; }
  brand(); headRow();
  if(!M.list.length){ doc.fillColor("#888").font("Helvetica").fontSize(9).text("No in-house stock.", L+6, y+6); }
  M.list.forEach((r,ri)=>{
    const rows=Math.max(1, r.prodLines.length, r.saleLines.length);
    for(let i=0;i<rows;i++){
      ensure(rowH);
      const ry=y+3;
      if(i===0){
        if(r.hasCoil){
          cell(col("grpoDate"),ry,fdmy2(r.grpoDate)); cell(col("grpoCode"),ry,cut(r.coilItemCode,16),{fill:"#667",size:6.5});
          cell(col("grpoItem"),ry,cut(r.coilItem,30)); cell(col("grpoCoil"),ry,cut(r.grpoCoilNo,16),{bold:true,fill:"#12304d"});
          cell(col("grpoQty"),ry,r.coilQty?f3IN(r.coilQty):"",{bold:true}); cell(col("grpoPcs"),ry,r.coilPcs!=null?String(r.coilPcs):"");
        }
        cell(col("dQty"),ry,f3IN(r.balance),{bold:true,fill:r.balance>0.0005?"#1e63c7":"#8a94a0"});
        cell(col("dPcs"),ry,r.balPcs?String(r.balPcs):"",{bold:true,fill:r.balPcs>0?"#1e63c7":"#8a94a0"});
        cell(col("age"),ry,r.aging>=0?String(r.aging):""); cell(col("stat"),ry,cut(r.status,16),{fill:"#333",size:6.8});
      }
      const p=r.prodLines[i];
      if(p){ cell(col("prodDate"),ry,fdmy2(p.date)); cell(col("prodCode"),ry,cut(p.code,16),{fill:"#667",size:6.5}); cell(col("prodItem"),ry,cut(p.name,30)); cell(col("prodCoil"),ry,cut(p.coilNo,16)); cell(col("prodQty"),ry,p.qty?f3IN(p.qty):""); cell(col("prodPcs"),ry,p.pcs!=null?String(p.pcs):""); }
      const s=r.saleLines[i];
      if(s){ cell(col("saleDate"),ry,fdmy2(s.date)); cell(col("saleCode"),ry,cut(s.code,16),{fill:"#667",size:6.5}); cell(col("saleItem"),ry,cut(s.name,30)); cell(col("saleCoil"),ry,cut(s.coilNo,16)); cell(col("saleQty"),ry,s.qty?f3IN(s.qty):""); cell(col("salePcs"),ry,s.pcs!=null?String(s.pcs):""); }
      y+=rowH;
    }
    doc.moveTo(L,y).lineTo(R,y).lineWidth(0.5).strokeColor("#dfe6ee").stroke();
  });
  // vertical group separators on the last page spill are omitted for simplicity; footer:
  doc.fillColor("#999").font("Helvetica").fontSize(7).text("Computer-generated · Bharat Steel (Chennai) Pvt. Ltd. · GRPO = received coil only · Production / Sales list each cut line. As on "+M.asof, L, Math.min(y+6, BOT+2), {width:W, lineBreak:false});
  doc.end(); await done;
  return Buffer.concat(chunks);
}
async function sendWheelsMail(to, cc, html, subject, attach){
  if (await isSendPaused()) throw new Error("blocked: sending is paused (global stop is ON)");
  const tenant=process.env.TENANT_ID, cid=process.env.CLIENT_ID, sec=process.env.CLIENT_SECRET;
  const sender=process.env.WHEELS_SENDER || "pdqc@bharatsteels.in";
  const tok = await fetch(`https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`, {
    method:"POST", headers:{"Content-Type":"application/x-www-form-urlencoded"},
    body:new URLSearchParams({client_id:cid,client_secret:sec,scope:"https://graph.microsoft.com/.default",grant_type:"client_credentials"})
  }).then(r=>r.json());
  if(!tok.access_token) throw new Error("token: "+(tok.error_description||tok.error||"failed"));
  const message={ subject, body:{contentType:"HTML",content:html},
    toRecipients:(to||[]).map(a=>({emailAddress:{address:a}})),
    ccRecipients:(cc||[]).map(a=>({emailAddress:{address:a}})) };
  if(attach && attach.b64){
    const a={ "@odata.type":"#microsoft.graph.fileAttachment", name:attach.name,
      contentType:(attach.contentType||"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"), contentBytes:attach.b64 };
    if(attach.cid){ a.contentId=attach.cid; a.isInline=true; }
    message.attachments=[a];
  }
  const msg={ message, saveToSentItems:true };
  const r = await fetch(`https://graph.microsoft.com/v1.0/users/${sender}/sendMail`, {
    method:"POST", headers:{Authorization:"Bearer "+tok.access_token,"Content-Type":"application/json"}, body:JSON.stringify(msg) });
  if(r.status!==202) throw new Error("sendMail HTTP "+r.status+" "+(await r.text()).slice(0,200));
}

// ================= Portal authentication (login + admin user management) =================
const PORTAL_MODULES = ["stock","wheels","dispatch","nmdc","fleet","al","settings"];
const AUTH_COOKIE = "bsc_session";
const AUTH_DAYS = 7;
function authSecret(){ return process.env.AUTH_SECRET || process.env.CRON_SECRET || ""; }
const _b64u = buf => Buffer.from(buf).toString("base64").replace(/\+/g,"-").replace(/\//g,"_").replace(/=+$/,"");
const _b64uToBuf = s => Buffer.from(String(s).replace(/-/g,"+").replace(/_/g,"/"), "base64");
async function _authHmac(bodyStr, secret){
  const key = await globalThis.crypto.subtle.importKey("raw", new TextEncoder().encode(secret), {name:"HMAC",hash:"SHA-256"}, false, ["sign"]);
  const sig = await globalThis.crypto.subtle.sign("HMAC", key, new TextEncoder().encode(bodyStr));
  return _b64u(new Uint8Array(sig));
}
async function authSign(payload){ const s=authSecret(); if(!s) return ""; const body=_b64u(new TextEncoder().encode(JSON.stringify(payload))); return body+"."+await _authHmac(body,s); }
async function authVerify(tok){ const s=authSecret(); if(!s||!tok) return null; const [body,sig]=String(tok).split("."); if(!body||!sig) return null;
  let exp; try{ exp=await _authHmac(body,s); }catch(e){ return null; } if(sig!==exp) return null;
  try{ const o=JSON.parse(_b64uToBuf(body).toString("utf8")); if(o.exp && Date.now()>o.exp) return null; return o; }catch(e){ return null; } }
function hashPw(pw){ const salt=crypto.randomBytes(16); const dk=crypto.scryptSync(String(pw),salt,32); return "scrypt$"+salt.toString("hex")+"$"+dk.toString("hex"); }
function checkPw(pw, stored){ try{ const [,saltHex,hashHex]=String(stored).split("$"); const dk=crypto.scryptSync(String(pw),Buffer.from(saltHex,"hex"),32); const hb=Buffer.from(hashHex,"hex"); return dk.length===hb.length && crypto.timingSafeEqual(dk,hb); }catch(e){ return false; } }
function getCookie(req, name){ const c=req.headers.cookie||""; const m=new RegExp("(?:^|; )"+name+"=([^;]+)").exec(c); return m?decodeURIComponent(m[1]):""; }
function authCookie(token, maxAge){ return AUTH_COOKIE+"="+token+"; Path=/; HttpOnly; Secure; SameSite=Lax; Max-Age="+maxAge; }
async function authUser(req){ return await authVerify(getCookie(req, AUTH_COOKIE)); }
async function ensurePortalUsers(){
  await sql`create table if not exists portal_users (
    id serial primary key, email text unique not null, pass_hash text not null,
    is_admin boolean default false, modules text[] default '{}',
    reset_token text, reset_expires timestamptz,
    created_at timestamptz default now(), updated_at timestamptz default now() )`;
  const c = await sql`select count(*)::int n from portal_users`;
  if ((c[0]?.n||0) === 0 && process.env.ADMIN_EMAIL && process.env.ADMIN_PASSWORD){
    try { await sql`insert into portal_users (email, pass_hash, is_admin, modules) values (${String(process.env.ADMIN_EMAIL).toLowerCase()}, ${hashPw(process.env.ADMIN_PASSWORD)}, true, ${PORTAL_MODULES}) on conflict (email) do nothing`; } catch(e){}
  }
}
async function handlerAuth(req, res){
  if (cors(req, res)) return;
  try{
    await ensurePortalUsers();
    let body = req.body; if (typeof body === "string"){ try{ body=JSON.parse(body); }catch{ body={}; } } body = body || {};
    const action = body.action || ((/[?&]action=([^&]*)/.exec(req.url||"")||[])[1]) || (req.method==="GET"?"me":"");
    const base = (process.env.PUBLIC_URL || `https://${req.headers.host}`).replace(/\/$/, "");

    if (action === "me"){ const u=await authUser(req); return json(res,200,{ user: u ? {email:u.email, admin:!!u.admin, modules:u.modules||[]} : null, gate: !!process.env.AUTH_SECRET }); }

    if (action === "login"){
      const email=String(body.email||"").trim().toLowerCase();
      // Email, or the group username set from the hub (portal_users.username; to_jsonb works before that column exists)
      const r=await sql`select * from portal_users p where lower(email)=${email} or lower(to_jsonb(p)->>'username')=${email} order by (lower(email)=${email}) desc limit 1`;
      const u=r[0];
      if(!u || !checkPw(body.password, u.pass_hash)) return json(res,401,{error:"Invalid email/username or password"});
      const modules = u.is_admin ? PORTAL_MODULES : (u.modules||[]);
      const tok=await authSign({uid:u.id, email:u.email, admin:!!u.is_admin, modules, exp:Date.now()+AUTH_DAYS*864e5});
      if(!tok) return json(res,500,{error:"AUTH_SECRET not set on server"});
      res.setHeader("Set-Cookie", authCookie(tok, AUTH_DAYS*86400));
      return json(res,200,{ ok:true, user:{email:u.email, admin:!!u.is_admin, modules} });
    }
    if (action === "logout"){ res.setHeader("Set-Cookie", authCookie("", 0)); return json(res,200,{ok:true}); }

    if (action === "forgot"){
      const email=String(body.email||"").trim().toLowerCase();
      const r=await sql`select id from portal_users where lower(email)=${email}`;
      if(r[0]){ const token=crypto.randomBytes(24).toString("hex");
        await sql`update portal_users set reset_token=${token}, reset_expires=${new Date(Date.now()+3600000).toISOString()} where id=${r[0].id}`;
        const link=base+"/reset.html?token="+token;
        try{ await sendWheelsMail([email],[],`<p>A password reset was requested for your Bharat Steel MIS portal account.</p><p><a href="${link}">Reset your password</a> (link valid for 1 hour).</p><p>If you did not request this, you can ignore this email.</p>`,"Bharat Steel MIS - Password Reset",null); }catch(e){}
      }
      return json(res,200,{ok:true}); // never reveal whether the email exists
    }
    if (action === "reset"){
      const token=String(body.token||""); const pw=String(body.password||"");
      if(pw.length<6) return json(res,400,{error:"Password must be at least 6 characters"});
      const r=await sql`select id from portal_users where reset_token=${token} and reset_expires > now()`;
      if(!r[0]) return json(res,400,{error:"Invalid or expired reset link"});
      await sql`update portal_users set pass_hash=${hashPw(pw)}, reset_token=null, reset_expires=null, updated_at=now() where id=${r[0].id}`;
      return json(res,200,{ok:true});
    }

    // ---- admin-only: user management ----
    const me = await authUser(req);
    if (action === "users_list"){
      if(!me||!me.admin) return json(res,403,{error:"admin only"});
      const r=await sql`select id,email,is_admin,modules,created_at from portal_users order by email`;
      return json(res,200,{ users:r, all_modules:PORTAL_MODULES });
    }
    if (action === "user_save"){
      if(!me||!me.admin) return json(res,403,{error:"admin only"});
      const email=String(body.email||"").trim().toLowerCase(); if(!email) return json(res,400,{error:"Email is required"});
      const admin=!!body.admin;
      const modules=Array.isArray(body.modules)?body.modules.filter(m=>PORTAL_MODULES.includes(m)):[];
      try{
        if(body.id){
          if(body.password) await sql`update portal_users set email=${email}, is_admin=${admin}, modules=${modules}, pass_hash=${hashPw(String(body.password))}, updated_at=now() where id=${body.id}`;
          else              await sql`update portal_users set email=${email}, is_admin=${admin}, modules=${modules}, updated_at=now() where id=${body.id}`;
        } else {
          if(!body.password) return json(res,400,{error:"Password is required for a new user"});
          await sql`insert into portal_users (email, pass_hash, is_admin, modules) values (${email}, ${hashPw(String(body.password))}, ${admin}, ${modules})`;
        }
      }catch(e){ if(String(e.message||e).includes("duplicate")) return json(res,400,{error:"That email already exists"}); throw e; }
      return json(res,200,{ok:true});
    }
    if (action === "user_delete"){
      if(!me||!me.admin) return json(res,403,{error:"admin only"});
      if(+body.id === +me.uid) return json(res,400,{error:"You can't delete your own account"});
      const admins=await sql`select count(*)::int n from portal_users where is_admin=true`;
      const target=await sql`select is_admin from portal_users where id=${body.id}`;
      if(target[0]?.is_admin && (admins[0]?.n||0)<=1) return json(res,400,{error:"Can't delete the last admin"});
      await sql`delete from portal_users where id=${body.id}`;
      return json(res,200,{ok:true});
    }
    return json(res,400,{error:"unknown action"});
  }catch(e){ return json(res,500,{error:String(e.message||e)}); }
}

// ================= Group single sign-on (app.thebharatsteelgroup.com) =================
// The group portal signs the person in once, then sends them to /auth/sso with a one-minute HS256
// token signed with GROUP_SSO_SECRET (shared only by the portal and this app). We check it, find the
// portal user by email and set the normal MIS session cookie. The email + password login still works.
function _ssoPage(res, msg){
  const esc = String(msg).replace(/[&<>"]/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
  res.statusCode = 401; res.setHeader("Content-Type","text/html; charset=utf-8"); res.setHeader("Cache-Control","no-store");
  res.end(`<!doctype html><meta name=viewport content="width=device-width,initial-scale=1"><body style="font-family:system-ui,sans-serif;max-width:440px;margin:15vh auto;padding:0 16px"><h2>Could not sign you in</h2><p style="color:#5b6b7b">${esc}</p><p><a href="/login.html">Sign in with your email and password</a></p>`);
}
function _verifyGroupToken(token, secret, audience){
  const parts = String(token||"").split(".");
  if (parts.length !== 3) throw new Error("bad");
  const [h, p, sig] = parts;
  const header = JSON.parse(_b64uToBuf(h).toString("utf8"));
  if (header.alg !== "HS256") throw new Error("bad");
  const expect = _b64u(crypto.createHmac("sha256", secret).update(h + "." + p).digest());
  const a = Buffer.from(expect), b = Buffer.from(sig);
  if (a.length !== b.length || !crypto.timingSafeEqual(a, b)) throw new Error("bad");
  const c = JSON.parse(_b64uToBuf(p).toString("utf8"));
  const now = Math.floor(Date.now()/1000);
  if (c.iss !== "bsg-hub") throw new Error("bad");
  if ((Array.isArray(c.aud) ? !c.aud.includes(audience) : c.aud !== audience)) throw new Error("bad");
  if (!c.exp || now > c.exp + 10) { const e = new Error("expired"); e.expired = true; throw e; }
  return c;
}
async function handlerGroupSso(req, res){
  try{
    const secret = process.env.GROUP_SSO_SECRET || "";
    if (!secret) return _ssoPage(res, "Group sign-in is not set up on this app yet.");
    const qs = new URL(req.url || "/", "http://x").searchParams;
    let claims;
    try { claims = _verifyGroupToken(qs.get("token"), secret, process.env.GROUP_SSO_APP_KEY || "mis"); }
    catch(e){ return _ssoPage(res, e.expired ? "That sign-in link expired. Open MIS again from the group portal." : "Group sign-in could not be verified."); }
    await ensurePortalUsers();
    const tries = [String(claims.sub||"").trim().toLowerCase(), String(claims.email||"").trim().toLowerCase()].filter(v => v.includes("@"));
    let u = null;
    for (const e of tries){ const r = await sql`select * from portal_users where lower(email)=${e}`; if (r[0]) { u = r[0]; break; } }
    if (!u) return _ssoPage(res, "Your group account is not linked to an MIS user. Ask IT to check your email in the group portal.");
    const modules = u.is_admin ? PORTAL_MODULES : (u.modules||[]);
    const tok = await authSign({uid:u.id, email:u.email, admin:!!u.is_admin, modules, exp:Date.now()+AUTH_DAYS*864e5});
    if (!tok) return _ssoPage(res, "AUTH_SECRET is not set on this app.");
    const next = qs.get("next") || "";
    res.statusCode = 303;
    // In a tab inside the group hub the browser only keeps a SameSite=None + Partitioned cookie
    // (sent only while the hub is the page around MIS, so no other site can use it).
    const embedded = qs.get("embed") === "1";
    res.setHeader("Set-Cookie", embedded
      ? authCookie(tok, AUTH_DAYS*86400).replace("SameSite=Lax", "SameSite=None; Partitioned")
      : authCookie(tok, AUTH_DAYS*86400));
    // Opened from the group hub: land on Stock; people without Stock go to Wheels India, then their first module.
    const LANDING = { stock: "/stock/daily.html", wheels: "/wheels/index.html", dispatch: "/dispatch/index.html", nmdc: "/nmdc/index.html", fleet: "/fleet/index.html" };
    const firstMod = ["stock", "wheels", "dispatch", "nmdc", "fleet"].find(m => modules.includes(m));
    const home = firstMod ? LANDING[firstMod] : "/";
    const wanted = next.startsWith("/") && !next.startsWith("//") && next !== "/" ? next : home;
    res.setHeader("Location", wanted);
    res.setHeader("Referrer-Policy", "no-referrer");
    res.setHeader("Cache-Control", "no-store");
    return res.end();
  }catch(e){ res.statusCode = 500; return res.end("error"); }
}

// _router.js
async function handler5(req, res) {
  const url = req.url || "";
  let route = decodeURIComponent((/[?&]route=([^&]*)/.exec(url) || [])[1] || req.query && req.query.route || "");
  if (!route || route === "index") route = url.split("?")[0].replace(/\/+$/, "").replace(/^\/api\/?/, "");
  route = route.replace(/^\/+|\/+$/g, "");
  if (route === "dispatch") return handler(req, res);
  if (route === "sync") return handler2(req, res);
  if (route === "wheels") return handlerWheels(req, res);
  if (route === "auth") return handlerAuth(req, res);
  if (route === "sso" || /^\/auth\/sso(\?|$)/.test(url)) return handlerGroupSso(req, res);
  res.setHeader("Cache-Control", "no-store");
  res.status(404).json({ error: "unknown route: " + route });
}
export {
  handler5 as default
};
