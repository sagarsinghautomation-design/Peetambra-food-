const express = require("express");
const { google } = require("googleapis");
const NodeCache = require("node-cache");
const cors = require("cors");
const crypto = require("crypto");

const app = express();
app.use(cors());
app.use(express.urlencoded({ extended: true }));
app.use(express.json({ limit: "20mb", type: ["application/json", "text/plain"] }));

// useClones:false — cache se data turant milta hai (copy banane ka time bachta hai)
const cache = new NodeCache({ stdTTL: 120, checkperiod: 30, useClones: false });
// 🆕 STALE-CACHE FIX: har key ki "generation". Koi read write se PEHLE shuru hua aur write ke BAAD khatam hua
// (purana Pending data le kar) to wo cache mein nahi jata — pehle yahi se approve wapas Pending dikhta tha.
const KEYGEN = {};
const _cacheDel = cache.del.bind(cache);
cache.del = function (k) { (Array.isArray(k) ? k : [k]).forEach(x => { KEYGEN[x] = (KEYGEN[x] || 0) + 1; }); return _cacheDel(k); };

const auth = new google.auth.GoogleAuth({
  credentials: JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT),
  scopes: ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"],
});
const sheets = google.sheets({ version: "v4", auth });

// 🆕 GOOGLE SHEETS AUTO-RETRY: 429 (quota) / 5xx / network ki temporary galti par khud dobara try karta hai.
// Pehle aisi ek galti par approve "fail" ho kar wapas Pending dikhne lagta tha.
// append aur structure-change (spreadsheets.batchUpdate) sirf 429 par retry hote hain (taaki double row na bane).
function _gCode(e) { return Number(e && (e.code || e.status || (e.response && e.response.status))) || 0; }
function _gTransient(e, strict) {
  const c = _gCode(e), m = String((e && e.message) || "");
  if (c === 429 || /rate.?limit|quota exceeded|RESOURCE_EXHAUSTED/i.test(m)) return true;
  if (strict) return false;
  return [500, 502, 503, 504].includes(c) || /ECONNRESET|ETIMEDOUT|EAI_AGAIN|ENOTFOUND|socket hang up|network error|currently unavailable|backend error/i.test(m);
}
function _wrapRetry(obj, name, strict) {
  const orig = obj[name].bind(obj);
  obj[name] = async function (...args) {
    for (let i = 0; ; i++) {
      try { return await orig(...args); }
      catch (e) {
        if (i >= 5 || !_gTransient(e, strict)) throw e;
        const wait = Math.min(8000, 700 * Math.pow(2, i)) + Math.floor(Math.random() * 400);
        console.warn("Sheets retry", i + 1, name, _gCode(e), String(e.message || "").slice(0, 80));
        await new Promise(r => setTimeout(r, wait));
      }
    }
  };
}
_wrapRetry(sheets.spreadsheets.values, "get", false);
_wrapRetry(sheets.spreadsheets.values, "update", false);
_wrapRetry(sheets.spreadsheets.values, "batchUpdate", false);
_wrapRetry(sheets.spreadsheets.values, "append", true);
_wrapRetry(sheets.spreadsheets, "get", false);
_wrapRetry(sheets.spreadsheets, "batchUpdate", true);
const SHEET_ID = process.env.SHEET_ID;
const APPS_SCRIPT_URL = process.env.APPS_SCRIPT_URL || "";

const S = {
  PRODUCTS: "Product & Stock Master", ATTENDANCE: "Attendance", DEMAND: "Demand",
  PO: "Purchase Orders", STAFF: "Staff", WHLOG: "Warehouse Entry Log",
  CYLINDER: "Cylinder Entry", SETTINGS: "Settings", RATEHIST: "Rate History", MSG: "Messages", COMPLAINT: "Complaints",
  PPDAY: "Petpooja Daily Sales", PPORD: "Petpooja Orders", ITEMREQ: "Item Requests", EXPENSE: "Expenses", ATTFIX: "Attendance Corrections",
};

// =================== HELPERS ===================
// num(): "₹1,246" / "1,200" / " 45 " sab ko sahi number banata hai; "NA"/khali → 0
function num(v) {
  if (v === null || v === undefined || v === "") return 0;
  if (typeof v === "number") return isNaN(v) ? 0 : v;
  const n = Number(String(v).replace(/[₹,\s]/g, ""));
  return isNaN(n) ? 0 : n;
}
// money(): rate ke liye — "NA"/khali → "" (blank), warna number
function money(v) {
  if (v === null || v === undefined) return "";
  if (typeof v === "number") return isNaN(v) ? "" : v;
  const s = String(v).replace(/[₹,\s]/g, "");
  if (!s) return "";
  const n = Number(s);
  return isNaN(n) ? "" : n;
}
function round3(v) { return Math.round(v * 1000) / 1000; }
function round2(v) { return Math.round(v * 100) / 100; }
function normH(s) { return String(s === undefined || s === null ? "" : s).toLowerCase().replace(/\s+/g, " ").trim(); }
function pad2(n) { return String(n).padStart(2, "0"); }
function toISODate(d) { return d.getFullYear() + "-" + pad2(d.getMonth() + 1) + "-" + pad2(d.getDate()); }
function isDaily(v) { return /daily/i.test(String(v || "")); }

// IST helpers — Indian Standard Time = UTC + 5:30
function toISTISO(d) {
  const dt = (d instanceof Date) ? d : new Date(d);
  if (isNaN(dt.getTime())) return "";
  const ist = new Date(dt.getTime() + 5.5 * 3600000);
  return ist.toISOString().slice(0, 19);
}

function normalizeDate(v) {
  if (v === null || v === undefined || v === "") return "";
  if (v instanceof Date) return toISODate(v);
  const s = String(v).trim(); if (!s) return "";
  if (/^\d{4}-\d{1,2}-\d{1,2}/.test(s)) return s.slice(0, 10);
  const us = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (us) return `${us[3]}-${pad2(us[1])}-${pad2(us[2])}`;
  const n = Number(s);
  if (!isNaN(n) && n > 20000 && n < 60000) {
    const d = new Date(Date.UTC(1899, 11, 30) + n * 86400000);
    return d.getUTCFullYear() + "-" + pad2(d.getUTCMonth() + 1) + "-" + pad2(d.getUTCDate());
  }
  if (!isNaN(n)) return "";
  const d = new Date(s);
  if (!isNaN(d.getTime())) return toISODate(d);
  return "";
}

function normalizeDateTime(v, dateHint) {
  if (v === null || v === undefined || v === "") return "";
  if (v instanceof Date) return toISTISO(v);
  const s = String(v).trim(); if (!s) return "";
  if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d+)?Z$/i.test(s)) {
    const d = new Date(s);
    if (!isNaN(d.getTime())) return toISTISO(d);
  }
  if (/^\d{4}-\d{2}-\d{2}T/.test(s)) return s.slice(0, 19);
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) { const d = new Date(s); if (!isNaN(d.getTime())) return d.toISOString().slice(0, 19); }
  const n = Number(s);
  if (!isNaN(n) && n > 20000 && n < 60000) { const ms = Date.UTC(1899, 11, 30) + Math.round(n * 86400000); return new Date(ms).toISOString().slice(0, 19); }
  const usFull = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})\s+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?/i);
  if (usFull) {
    let h = parseInt(usFull[4]); const ap = (usFull[7] || "").toUpperCase();
    if (ap === "PM" && h !== 12) h += 12; if (ap === "AM" && h === 12) h = 0;
    return `${usFull[3]}-${pad2(usFull[1])}-${pad2(usFull[2])}T${pad2(h)}:${usFull[5]}:${usFull[6] || "00"}`;
  }
  const tOnly = s.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?/i);
  if (tOnly && dateHint) {
    let h = parseInt(tOnly[1]); const ap = (tOnly[4] || "").toUpperCase();
    if (ap === "PM" && h !== 12) h += 12; if (ap === "AM" && h === 12) h = 0;
    return `${dateHint}T${pad2(h)}:${tOnly[2]}:${tOnly[3] || "00"}`;
  }
  const d = new Date(s);
  if (!isNaN(d.getTime())) return toISTISO(d);
  return "";
}

function colLetter(n) {
  let s = "";
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

async function readRange(sheetName, range = "A1:ZZ", renderOption = "UNFORMATTED_VALUE") {
  const res = await sheets.spreadsheets.values.get({
    spreadsheetId: SHEET_ID, range: `'${sheetName}'!${range}`,
    valueRenderOption: renderOption,
  });
  return res.data.values || [];
}

async function writeCell(sheetName, row, col, value) {
  await sheets.spreadsheets.values.update({
    spreadsheetId: SHEET_ID, range: `'${sheetName}'!${colLetter(col)}${row}`,
    valueInputOption: "USER_ENTERED", requestBody: { values: [[value]] },
  });
}

// 🆕 Ek hi API call mein kai cells likhna — sequential writeCell se 5-10x tez
async function batchWrite(sheetName, cells) {
  const list = (cells || []).filter(c => c && c.row && c.col);
  if (!list.length) return;
  await sheets.spreadsheets.values.batchUpdate({
    spreadsheetId: SHEET_ID,
    requestBody: {
      valueInputOption: "USER_ENTERED",
      data: list.map(c => ({ range: `'${sheetName}'!${colLetter(c.col)}${c.row}`, values: [[c.value === undefined || c.value === null ? "" : c.value]] })),
    },
  });
}

async function appendRow(sheetName, values) {
  const resp = await sheets.spreadsheets.values.append({
    spreadsheetId: SHEET_ID, range: `'${sheetName}'!A1`,
    valueInputOption: "USER_ENTERED", insertDataOption: "INSERT_ROWS",
    requestBody: { values: [values] },
  });
  const updatedRange = (resp.data.updates && resp.data.updates.updatedRange) || "";
  const m = updatedRange.match(/![A-Z]+(\d+)/);
  return m ? parseInt(m[1], 10) : 0;
}

function rowsToObjects(rows) {
  if (!rows.length) return [];
  const headers = rows[0].map((h) => String(h).trim());
  return rows.slice(1).map((r, i) => {
    const o = { _row: i + 2 };
    headers.forEach((h, idx) => { if (h) o[h] = r[idx]; });
    return o;
  });
}

// =================== SHEET META / HEADERS ===================
let META = null;
async function sheetMeta(force) {
  if (META && !force) return META;
  const r = await sheets.spreadsheets.get({ spreadsheetId: SHEET_ID, fields: "sheets.properties(sheetId,title,gridProperties)" });
  META = {};
  (r.data.sheets || []).forEach(s => {
    META[s.properties.title] = { sheetId: s.properties.sheetId, cols: (s.properties.gridProperties || {}).columnCount || 26 };
  });
  return META;
}
async function ensureSheet(name, headers) {
  const m = await sheetMeta();
  if (m[name]) return;
  await sheets.spreadsheets.batchUpdate({ spreadsheetId: SHEET_ID, requestBody: { requests: [{ addSheet: { properties: { title: name } } }] } });
  await sheetMeta(true);
  if (headers && headers.length) await batchWrite(name, headers.map((h, i) => ({ row: 1, col: i + 1, value: h })));
}
async function ensureCols(name, n) {
  const m = await sheetMeta();
  const s = m[name];
  if (!s || s.cols >= n) return;
  await sheets.spreadsheets.batchUpdate({ spreadsheetId: SHEET_ID, requestBody: { requests: [{ appendDimension: { sheetId: s.sheetId, dimension: "COLUMNS", length: n - s.cols } }] } });
  s.cols = n;
}
// Header naam se column dhoondhta hai; na mile to sheet ke end mein header bana deta hai.
// Isse kisi bhi sheet mein column aage-peeche ho jaye to bhi sahi column mein hi likha jayega.
const HDR_CACHE = {};
async function ensureHeaders(sheetName, wanted, aliases) {
  aliases = aliases || {};
  let hdr = HDR_CACHE[sheetName];
  if (!hdr) hdr = ((await readRange(sheetName, "1:1", "FORMATTED_VALUE"))[0] || []).map(h => String(h).trim());
  const map = {}, add = [];
  wanted.forEach(w => {
    let idx = hdr.findIndex(h => normH(h) === normH(w));
    if (idx < 0 && aliases[w]) idx = hdr.findIndex(h => aliases[w].test(h));
    if (idx < 0) { const j = add.indexOf(w); idx = j >= 0 ? hdr.length + j : hdr.length + add.push(w) - 1; }
    map[w] = idx + 1;
  });
  if (add.length) {
    await ensureCols(sheetName, hdr.length + add.length);
    await batchWrite(sheetName, add.map((w, i) => ({ row: 1, col: hdr.length + i + 1, value: w })));
    hdr = hdr.concat(add);
  }
  HDR_CACHE[sheetName] = hdr;
  return map;
}
async function appendByHeaders(sheetName, obj, aliases) {
  const map = await ensureHeaders(sheetName, Object.keys(obj), aliases);
  const len = Math.max(...Object.values(map));
  const arr = new Array(len).fill("");
  Object.keys(obj).forEach(k => { arr[map[k] - 1] = obj[k] === undefined || obj[k] === null ? "" : obj[k]; });
  return appendRow(sheetName, arr);
}
async function writeByHeaders(sheetName, row, obj, aliases) {
  const map = await ensureHeaders(sheetName, Object.keys(obj), aliases);
  await batchWrite(sheetName, Object.keys(obj).map(k => ({ row, col: map[k], value: obj[k] })));
}
async function readRowByHeaders(sheetName, row, wanted, aliases) {
  const map = await ensureHeaders(sheetName, wanted, aliases);
  const r = (await readRange(sheetName, `A${row}:ZZ${row}`, "UNFORMATTED_VALUE"))[0] || [];
  const o = {};
  wanted.forEach(k => { o[k] = r[map[k] - 1]; });
  return o;
}

// =================== CACHE ===================
const TTL = { itemreq: 10, complaints: 10, messages: 10, expenses: 10, attfix: 10, demands: 15, attendance: 20, products: 20, po: 20, po_batches: 20, mpo: 20, whlog: 20, cyl: 20, staff: 60, vendors: 60, settings: 60, ratehist: 60 };
let DATA_VER = 1; // har write par badhta hai — frontend isse turant refresh karta hai
async function cached(key, builder) {
  const hit = cache.get(key); if (hit !== undefined) return hit;
  const gen = KEYGEN[key] || 0;
  const data = await builder();
  if ((KEYGEN[key] || 0) === gen) cache.set(key, data, TTL[key] || 30);   // beech mein write hua to purana data cache nahi hoga
  return data;
}
function invalidate(...keys) { DATA_VER++; keys.forEach(k => cache.del(k)); }
function hashStr(str) { let h = 0; for (let i = 0; i < str.length; i++) { h = (h * 31 + str.charCodeAt(i)) | 0; } return (h >>> 0).toString(36); }
function parseIST(v) {
  const s = String(v || "").trim(); if (!s) return NaN;
  if (/Z$|[+-]\d{2}:\d{2}$/.test(s)) return Date.parse(s);
  if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}/.test(s)) return Date.parse(s.slice(0, 19) + "+05:30");
  return Date.parse(s);
}
const DEMAND_EDIT_WINDOW_MS = 60 * 60 * 1000;          // edit/delete: 1 ghanta
const DEMAND_FEEDBACK_WINDOW_MS = 3 * 24 * 3600 * 1000; // feedback: 3 din
const ENTRY_EDIT_WINDOW_MS = 60 * 60 * 1000;           // warehouse/purchase entry edit: 1 ghanta
const GRACE_MS = 2 * 60 * 1000;

// =================== 🆕 LOCK — ek saath do request ek hi item ko na bigaadein ===================
// Product Master ke saare read→calculate→write isi lock mein chalte hain, isliye do log ek saath
// approve/entry karein to bhi stock ka hisaab kabhi galat nahi hota.
const LOCKS = new Map();
function withLock(key, fn) {
  const prev = LOCKS.get(key) || Promise.resolve();
  const run = prev.then(() => fn(), () => fn());
  const tail = run.then(() => {}, () => {});
  LOCKS.set(key, tail);
  tail.then(() => { if (LOCKS.get(key) === tail) LOCKS.delete(key); });
  return run;
}

// =================== DUPLICATE-REQUEST GUARD (_rid) ===================
const RID_TTL_MS = 10 * 60 * 1000;
const ridStore = new Map();
setInterval(() => {
  const now = Date.now();
  for (const [k, v] of ridStore) if (now - v.t > RID_TTL_MS) ridStore.delete(k);
}, 60 * 1000).unref();

// =================== PHOTO UPLOAD (Apps Script → Google Drive) ===================
async function uploadPhotoToDrive(photoBase64, userId, name) {
  if (!photoBase64) return "";
  if (!APPS_SCRIPT_URL) { console.error("Photo upload skipped: APPS_SCRIPT_URL env variable set nahi hai"); return ""; }
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 60000);
  try {
    const r = await fetch(APPS_SCRIPT_URL, {
      method: "POST",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: JSON.stringify({ action: "uploadPhoto", photoBase64, userId: userId || "photo", name: name || "photo" }),
      signal: controller.signal,
    });
    const txt = await r.text();
    let j;
    try { j = JSON.parse(txt); } catch (e) { console.error("Photo upload: JSON nahi mila. Response:", txt.slice(0, 200)); return ""; }
    const url = (j && (j.url || (j.data && j.data.url))) || "";
    if (!url) console.error("Photo upload failed:", JSON.stringify(j).slice(0, 300));
    return url;
  } catch (e) {
    console.error("Photo upload error:", e.message);
    return "";
  } finally { clearTimeout(timer); }
}

// =================== SHIFT STATUS ===================
function parseClock(str) {
  const m = String(str).match(/(\d+):(\d+)\s*(AM|PM)/i);
  if (!m) return null;
  let h = Number(m[1]) % 12;
  if (m[3].toUpperCase() === "PM") h += 12;
  return h * 60 + Number(m[2]);
}
function istMinutes(d) {
  const t = new Date(d.getTime() + 5.5 * 3600000);
  return t.getUTCHours() * 60 + t.getUTCMinutes();
}
function computeInStatusAt(shift, minutes) {
  try {
    const start = parseClock(String(shift).split("-")[0].trim());
    if (start === null) return "Marked";
    return minutes > start + 15 ? "Late" : "On Time";
  } catch (e) { return "Marked"; }
}
function computeOutStatusAt(shift, minutes) {
  try {
    const parts = String(shift).split("-");
    const start = parseClock(parts[0].trim());
    let end = parseClock((parts[1] || "").trim());
    if (start === null || end === null) return "Marked";
    let n = minutes;
    if (end <= start) end += 1440;      // raat wali shift (jaise 6 PM - 2 AM)
    if (n < start) n += 1440;           // shift shuru hone se pehle ka OUT = aadhi raat ke baad (agla din)
    if (n < end - 60) return "Early Leave";
    if (n > end + 30) return "Overtime";
    return "On Time";
  } catch (e) { return "Marked"; }
}
function computeInStatus(shift, now) { return computeInStatusAt(shift, istMinutes(now)); }
function computeOutStatus(shift, now) { return computeOutStatusAt(shift, istMinutes(now)); }
function hmToMinutes(hm) {
  const m = String(hm || "").match(/^(\d{1,2}):(\d{2})/);
  return m ? Number(m[1]) * 60 + Number(m[2]) : null;
}

// =================== ROLES ===================
async function staffOf(p) {
  const uid = String(p._uid || "").toLowerCase().trim();
  if (!uid) return null;
  const staff = await cached("staff", readStaff);
  return staff.find(r => String(r.User || "").toLowerCase().trim() === uid) || null;
}
async function roleOf(p) { const s = await staffOf(p); return s ? String(s.Permission || "").trim() : ""; }
async function requireRole(p, roles, what) {
  const r = await roleOf(p);
  if (!roles.includes(r)) throw new Error((what || "Ye kaam") + " sirf " + roles.join(" / ") + " kar sakta hai.");
  return r;
}

// =================== PRODUCT MASTER — COLUMN MAP (header se) ===================
// Sheet A:X — S no | Item Names | Category | Packaging | Unit | W/H Opening Full Pack | W/H Opening Loose |
// Deman for canteen QTY | Demand Unit | Approved Demand Qty by supervisor | Approved QTY (Unit) |
// Purchase Stock QTy | Purchase Stock QTy (Unit) | Current Stock In Carton (FORMULA) | Current Stock in pcs (FORMULA) |
// Min | Max | Vendor | Rate | Unit of rate | Expiry Date | Base Unit | 1 Stock Unit = (Base Qty) | Stock Type
// Column ki position header ke naam se nikalti hai — aage koi column badhe to bhi galat column mein nahi likhega.
let PCOL = null;
function buildProdCols(hdrRow) {
  const H = (hdrRow || []).map(normH);
  const used = new Set();
  const find = (pred, def) => {
    for (let i = 0; i < H.length; i++) if (H[i] && !used.has(i) && pred(H[i])) { used.add(i); return i; }
    return def;
  };
  const C = {};
  // specific pehle, general baad mein (order zaroori hai)
  C.CURCARTON = find(x => x.includes("current stock") && x.includes("carton"), 13);
  C.CURPCS = find(x => x.includes("current stock"), 14);
  C.APPROVEDUNIT = find(x => x.includes("approved") && x.includes("(unit)"), 10);
  C.PURCHASEUNIT = find(x => x.includes("purchase") && x.includes("(unit)"), 12);
  C.APPROVED = find(x => x.includes("approved"), 9);
  C.PURCHASE = find(x => x.includes("purchase"), 11);
  C.DEMANDUNIT = find(x => x.startsWith("demand unit"), 8);
  C.DEMAND = find(x => x.startsWith("deman"), 7);
  C.RATEUNIT = find(x => x.startsWith("unit of rate"), 19);
  C.RATE = find(x => x === "rate" || x.startsWith("rate "), 18);
  C.SUQ = find(x => x.startsWith("1 stock unit") || x.includes("base qty"), 22);
  C.BASEUNIT = find(x => x.startsWith("base unit"), 21);
  C.STOCKTYPE = find(x => x.startsWith("stock type"), 23);
  C.UNIT = find(x => x === "unit", 4);
  C.NAME = find(x => x.startsWith("item name"), 1);
  C.SNO = find(x => /^s\.?\s*no\b/.test(x), 0);
  C.CAT = find(x => x.startsWith("category"), 2);
  C.PACK = find(x => x.startsWith("packaging"), 3);
  C.OPENFULL = find(x => x.includes("full pack"), 5);
  C.OPENLOOSE = find(x => x.includes("loose"), 6);
  C.MIN = find(x => x === "min" || x.startsWith("min "), 15);
  C.MAX = find(x => x === "max" || x.startsWith("max "), 16);
  C.VENDOR = find(x => x.startsWith("vendor"), 17);
  C.EXPIRY = find(x => x.startsWith("expiry"), 20);
  C.EXTRAUNITS = find(x => x.startsWith("extra unit"), undefined);   // 🆕 "box=12, tray=30" (1 box = 12 Unit) — na ho to Hero ke pehle naye unit par ban jata hai
  return C;
}
// 117 pcs, 1 pkt = 20 → "5 pkt + 17 pcs" (sheet mein N column "5.17")
function packText(cur, suq, unit, baseUnit) {
  if (suq <= 1 || normH(unit) === normH(baseUnit)) return `${cur} ${unit}`;
  const neg = cur < 0, a = Math.abs(cur), full = Math.floor(a / suq + 1e-9), loose = round3(a - full * suq);
  return `${neg ? "-" : ""}${full} ${baseUnit} + ${loose} ${unit}`;
}
function nb(v) { return (v === "" || v === undefined || v === null) ? "" : num(v); }

// Ek row se product object — Current Stock hamesha yahin calculate hota hai:
// Current (Unit/pcs) = Full Pack × (1 Base = qty) + Loose + Purchase − Approved   (Daily Market: Approved minus nahi hota)
function rowToProduct(r, rowNum, C) {
  const g = (i) => (r && i !== undefined && i >= 0) ? r[i] : undefined;
  const name = String(g(C.NAME) === undefined ? "" : g(C.NAME)).trim();
  if (!name) return null;
  const unit = String(g(C.UNIT) || "").trim();
  const baseUnit = String(g(C.BASEUNIT) || "").trim() || unit;
  const suq = num(g(C.SUQ)) || 1;
  const openFull = num(g(C.OPENFULL)), openLoose = num(g(C.OPENLOOSE));
  const purchase = num(g(C.PURCHASE)), approved = num(g(C.APPROVED));
  const stockType = String(g(C.STOCKTYPE) || "").trim() || "Stocked";
  const daily = isDaily(stockType);
  const opening = round3(openFull * suq + openLoose);
  const cur = round3(opening + purchase - (daily ? 0 : approved));
  return {
    _row: rowNum, "S no": g(C.SNO) === undefined ? "" : g(C.SNO),
    "Item Name (Standardized)": name,
    Category: String(g(C.CAT) || "").trim(), Unit: unit, Packaging: g(C.PACK) === undefined ? "" : g(C.PACK),
    "W/H Opening Full Pack": openFull, "W/H Opening Loose": openLoose,
    "Warehouse Stock Qty Opening STock": opening,
    "Deman for canteen": num(g(C.DEMAND)), "Demand Unit": String(g(C.DEMANDUNIT) || "").trim(),
    "Approved Demand Qty by supervisor": approved, "Approved QTY (Unit)": String(g(C.APPROVEDUNIT) || "").trim(),
    "Purchase Stock  QTy": purchase, "Purchase Stock QTy (Unit)": String(g(C.PURCHASEUNIT) || "").trim(),
    "Current Stock": cur, "Current Stock In Carton": round3(cur / suq), "Current Stock Pack": packText(cur, suq, unit, baseUnit),
    Min: nb(g(C.MIN)), Max: nb(g(C.MAX)), Vendor: String(g(C.VENDOR) || "").trim(),
    Rate: money(g(C.RATE)), "Unit of rate": String(g(C.RATEUNIT) || "").trim(),
    "Expiry Date": normalizeDate(g(C.EXPIRY)),
    "Base Unit": baseUnit, "1 Stock Unit = (Base Qty)": suq,
    "Stock Type": daily ? "Daily Market" : "Stocked",
    "Extra Units": formatExtraUnits(parseExtraUnits(g(C.EXTRAUNITS))),
  };
}
// 🆕 Item ke extra units: "box=12, tray=30" → [{unit:"box", factor:12}, …]  (1 box = 12 item ke Unit)
function parseExtraUnits(v) {
  const out = [];
  String(v === undefined || v === null ? "" : v).split(/[,;\n]+/).forEach(part => {
    const m = part.match(/^\s*([^=:]+?)\s*[=:]\s*([\d.]+)\s*$/);
    if (!m) return;
    const unit = m[1].trim().slice(0, 30), factor = Number(m[2]);
    if (unit && factor > 0 && !out.some(x => normH(x.unit) === normH(unit))) out.push({ unit, factor: round3(factor) });
  });
  return out;
}
function formatExtraUnits(list) { return (list || []).map(x => `${x.unit}=${x.factor}`).join(", "); }
function extraUnitOf(item, unit) { return parseExtraUnits(item["Extra Units"]).find(x => normH(x.unit) === normH(unit)) || null; }

// =================== READERS ===================
async function readStaff() { return rowsToObjects(await readRange(S.STAFF)); }

async function readDemands() {
  const rows = await readRange(S.DEMAND, "A1:U", "UNFORMATTED_VALUE");
  return rows.slice(1).reverse().map((r, i) => ({
    _row: rows.length - i, "Demand ID": r[0] || "",
    Timestamp: normalizeDateTime(r[1]),
    "Raised By": r[2] || "", "Item Name": r[3] || "", Category: r[4] || "",
    Unit: r[5] || "", "Qty Requested": r[6] || 0, Status: r[7] || "Pending",
    "Warehouse Stock After": r[8] === undefined ? "" : r[8], Notes: r[9] || "",
    "Approved Qty": r[10] === undefined ? "" : r[10], "Approved At": normalizeDateTime(r[11]),
    Feedback: r[12] || "", "Feedback At": normalizeDateTime(r[13]),
    "Approved By": r[14] || "",
    Rate: money(r[15]), Amount: money(r[16]),
    Source: r[17] || "", "Market Qty": r[18] === undefined ? "" : r[18], "Market Rate": money(r[19]), "Market Amount": money(r[20]),
  })).filter(d => d["Demand ID"] || d["Item Name"]);
}

async function readProducts() {
  const rows = await readRange(S.PRODUCTS, "A1:ZZ", "UNFORMATTED_VALUE");
  if (!rows.length) return [];
  PCOL = buildProdCols(rows[0]);
  const out = [];
  for (let i = 1; i < rows.length; i++) {
    const p = rowToProduct(rows[i], i + 1, PCOL);
    if (p) out.push(p);
  }
  return out;
}
async function getProdCols() {
  if (!PCOL) { cache.del("products"); await cached("products", readProducts); }
  return PCOL;
}
async function readProductRowRaw(row) {
  return (await readRange(S.PRODUCTS, `A${row}:ZZ${row}`, "UNFORMATTED_VALUE"))[0] || [];
}
async function findProduct(name) {
  const n = normH(name); if (!n) return null;
  let list = await cached("products", readProducts);
  let it = list.find(x => normH(x["Item Name (Standardized)"]) === n);
  if (!it) { cache.del("products"); list = await cached("products", readProducts); it = list.find(x => normH(x["Item Name (Standardized)"]) === n); }
  return it || null;
}
function patchProductCache(prod) {
  const list = cache.get("products");
  if (!list || !prod) return;
  let found = false;
  const next = list.map(x => { if (x._row === prod._row) { found = true; return prod; } return x; });
  if (!found) next.push(prod);
  cache.set("products", next, TTL.products);
}

// 🆕 Product Master ki kisi bhi row ko sahi tarike se badalna:
// lock → us row ko sheet se FRESH padho → naya value nikaalo → ek hi call mein likho → cache update.
// Current Stock (carton/pcs) ke formula columns mein kabhi nahi likhta.
async function mutateProduct(ref, fn) {
  return withLock("products", async () => {
    const C = await getProdCols();
    let item = null;
    if (ref.row) {
      item = (await cached("products", readProducts)).find(x => x._row === Number(ref.row));
      if (!item) { cache.del("products"); item = (await cached("products", readProducts)).find(x => x._row === Number(ref.row)); }
    } else item = await findProduct(ref.name);
    if (!item) throw new Error("Item nahi mila: " + (ref.name || ("row " + ref.row)));

    let raw = await readProductRowRaw(item._row);
    if (normH(raw[C.NAME]) !== normH(item["Item Name (Standardized)"])) {
      // Sheet mein kisi ne row upar-neeche kar di — fresh list se dobara dhoondo
      cache.del("products");
      const again = await findProduct(item["Item Name (Standardized)"]);
      if (!again) throw new Error("Sheet badal gayi hai — page refresh karke dobara try karo.");
      item = again;
      raw = await readProductRowRaw(item._row);
      if (normH(raw[C.NAME]) !== normH(item["Item Name (Standardized)"])) throw new Error("Sheet badal gayi hai — page refresh karke dobara try karo.");
    }
    const before = rowToProduct(raw, item._row, C);
    const changes = (await fn(before, C)) || {};
    const cells = [];
    for (const k of Object.keys(changes)) {
      const idx = Number(k);
      if (idx === C.CURCARTON || idx === C.CURPCS) throw new Error("Current Stock formula column mein likhna allowed nahi hai.");
      cells.push({ row: item._row, col: idx + 1, value: changes[k] });
      raw[idx] = changes[k];
    }
    await batchWrite(S.PRODUCTS, cells);
    const after = rowToProduct(raw, item._row, C);
    patchProductCache(after);
    DATA_VER++; cache.del("dash"); cache.del("vendors");
    return { before, after };
  });
}

// =================== 🆕 UNIT CONVERSION ===================
// Har item ke 2 hi unit allowed hain: "Unit" (chhota, jaise pcs) aur "Base Unit" (bada, jaise pkt/box/vori).
// Sheet ke saare totals (Opening Loose, Demand, Approved, Purchase) hamesha "Unit" mein rakhe jaate hain,
// isliye Base Unit mein di gayi qty ko × "1 Stock Unit = (Base Qty)" karke likha jata hai.
// Standard units: gm↔kg aur ml↔ltr apne aap convert (jaise 250 gm pudina = 0.25 kg)
const STD_UNIT = { g: ["mass", 1], gm: ["mass", 1], gms: ["mass", 1], gram: ["mass", 1], grams: ["mass", 1], kg: ["mass", 1000], kgs: ["mass", 1000], kilo: ["mass", 1000],
  ml: ["vol", 1], l: ["vol", 1000], ltr: ["vol", 1000], litre: ["vol", 1000], liter: ["vol", 1000] };
function stdOf(u) { return STD_UNIT[normH(u).replace(/\./g, "")] || null; }
function stdSibling(u) { const s = stdOf(u); if (!s) return ""; return s[0] === "mass" ? (s[1] === 1 ? "kg" : "gm") : (s[1] === 1 ? "ltr" : "ml"); }
function allowedUnits(item) {
  const s = [];
  [item.Unit, item["Base Unit"], stdSibling(item.Unit)].forEach(u => { u = String(u || "").trim(); if (u && !s.some(x => normH(x) === normH(u) || (stdOf(x) && stdOf(u) && stdOf(x)[0] === stdOf(u)[0] && stdOf(x)[1] === stdOf(u)[1]))) s.push(u); });
  parseExtraUnits(item["Extra Units"]).forEach(x => { if (!s.some(y => normH(y) === normH(x.unit))) s.push(x.unit); });
  return s;
}
// Kisi bhi unit ki qty ko item ke "Unit" mein badlo
function unitFactor(item, unit) {
  const u = normH(unit || item.Unit), nat = normH(item.Unit), base = normH(item["Base Unit"]);
  const suq = num(item["1 Stock Unit = (Base Qty)"]) || 1;
  if (!u || u === nat) return 1;
  if (u === base && base !== nat) return suq;
  const xu = extraUnitOf(item, unit); if (xu) return xu.factor;
  const su = stdOf(u), sn = stdOf(nat), sb = stdOf(base);
  if (su && sn && su[0] === sn[0]) return su[1] / sn[1];
  if (su && sb && su[0] === sb[0] && base !== nat) return (su[1] / sb[1]) * suq;
  return 1;
}
function toNative(item, qty, unit) { return round3(qty * unitFactor(item, unit)); }
function checkUnit(item, unit, role) {
  const allowed = allowedUnits(item);
  if (!unit) return item.Unit;
  const hit = allowed.find(u => normH(u) === normH(unit));
  if (hit) return hit;
  if (role === "Hero") throw new Error(`"${unit}" is item ka unit nahi hai — pehle dropdown mein "+ Naya Unit…" se banao (1 ${unit} = kitne ${item.Unit}), phir chuno.`);
  throw new Error(`"${unit}" unit "${item["Item Name (Standardized)"]}" ke liye allowed nahi — sirf ${allowed.join(" / ")}. Naya unit sirf Hero bana sakta hai.`);
}
// Full Pack / Loose ko total ke hisaab se adjust karna (total = Full × 1Base + Loose)
function openingCells(b, total, C) {
  const suq = num(b["1 Stock Unit = (Base Qty)"]) || 1;
  total = round3(total);
  if (suq <= 1) return { [C.OPENLOOSE]: round3(total - b["W/H Opening Full Pack"]) };
  if (total < 0) return { [C.OPENFULL]: 0, [C.OPENLOOSE]: total };
  const full = Math.floor(total / suq + 1e-9);
  return { [C.OPENFULL]: full, [C.OPENLOOSE]: round3(total - full * suq) };
}

// =================== 🆕 RATE HISTORY (purana rate → naya rate) ===================
const RATE_HDR = ["Timestamp", "Item Name", "Old Rate", "New Rate", "Unit of rate", "Source", "By", "Ref"];
function logRateChange(itemName, oldRate, newRate, unit, source, by, ref) {
  if (newRate === "" || newRate === null || newRate === undefined || isNaN(Number(newRate))) return;
  if (oldRate !== "" && oldRate !== undefined && Number(oldRate) === Number(newRate)) return;
  (async () => {
    try {
      await ensureSheet(S.RATEHIST, RATE_HDR);
      await appendRow(S.RATEHIST, [toISTISO(new Date()), itemName, (oldRate === "" || oldRate === undefined) ? "" : oldRate, Number(newRate), unit || "", source || "", by || "", ref || ""]);
      cache.del("ratehist");
    } catch (e) { console.error("Rate history:", e.message); }
  })();
}
async function readRateHistory() {
  const m = await sheetMeta();
  if (!m[S.RATEHIST]) return [];
  const objs = rowsToObjects(await readRange(S.RATEHIST, "A1:H", "UNFORMATTED_VALUE"));
  objs.forEach(o => { o.Timestamp = normalizeDateTime(o.Timestamp); o["Old Rate"] = money(o["Old Rate"]); o["New Rate"] = money(o["New Rate"]); });
  return objs.slice(-1500).reverse();
}

// =================== OTHER READERS ===================
// Sheet ke asli headers: Log ID | Timestamp | Item Name | Mode | Qty | Previous Stock | Resulting Stock | Entered By | Last Edited | Rate | Expiry Date | Status
// (Unit, Qty (pcs), Unit of rate, Vendor naye columns end mein apne aap ban jate hain)
const WH_HDR = ["Log ID", "Timestamp", "Item Name", "Mode", "Qty", "Unit", "Qty (pcs)", "Previous Stock", "Resulting Stock", "Entered By", "Rate", "Unit of rate", "Expiry Date", "Vendor", "Status", "Last Edited"];
const WH_ALIAS = { "Log ID": /\bid\b/i };
const PO_ALIAS = { "PO ID": /^po\s*id$/i };

async function readWarehouseEntries() {
  const objs = rowsToObjects(await readRange(S.WHLOG, "A1:ZZ", "FORMATTED_VALUE"));
  objs.forEach(o => { o["Timestamp"] = normalizeDateTime(o["Timestamp"]); o["Expiry Date"] = normalizeDate(o["Expiry Date"]); o["Last Edited"] = normalizeDateTime(o["Last Edited"]); o["Rate"] = money(o["Rate"]); });
  return objs.filter(o => o["Item Name"]).slice(-3000).reverse();
}
async function readCylinderEntries() {
  const objs = rowsToObjects(await readRange(S.CYLINDER, "A1:ZZ", "FORMATTED_VALUE"));
  objs.forEach(o => { o["Timestamp"] = normalizeDateTime(o["Timestamp"]); });
  return objs.filter(o => o["Timestamp"]).slice(-3000).reverse();
}
async function readPO() {
  const objs = rowsToObjects(await readRange(S.PO, "A1:ZZ", "FORMATTED_VALUE"));
  objs.forEach(o => { o["Timestamp"] = normalizeDateTime(o["Timestamp"]); o["Expiry Date"] = normalizeDate(o["Expiry Date"]); o["Last Edited"] = normalizeDateTime(o["Last Edited"]); if (o["Rate"] !== undefined) o["Rate"] = money(o["Rate"]); });
  return objs;
}
async function readManualPurchases() {
  const objs = await readPO();
  return objs.filter(r => String(r["PO ID"]).indexOf("MPO-") === 0).slice(-3000).reverse();
}
async function readAttendance() {
  const rows = await readRange(S.ATTENDANCE, "A1:ZZ", "FORMATTED_VALUE");   // 🆕 A:R ke baad "Absent Mark…" columns bhi
  if (rows.length < 2) return [];
  const headers = rows[0].map(h => String(h).trim());
  const out = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i]; const obj = { _row: i + 1 };
    headers.forEach((h, idx) => { if (h) obj[h] = r[idx]; });
    obj["Date"] = normalizeDate(obj["Date"]);
    obj["IN Time"] = normalizeDateTime(obj["IN Time"], obj["Date"]);
    obj["OUT Time"] = normalizeDateTime(obj["OUT Time"], obj["Date"]);
    if (!obj["User ID"] && !obj["Date"]) continue;
    out.push(obj);
  }
  return out;
}
async function readSettings() {
  const objs = rowsToObjects(await readRange(S.SETTINGS));
  const map = {}; objs.forEach(r => { map[String(r.Key).trim()] = r.Value; });
  return map;
}
async function getSetting(key, def) {
  const map = await cached("settings", readSettings);
  const v = map[String(key).trim()];
  return v === undefined ? def : v;
}
async function setSetting(key, val) {
  const objs = rowsToObjects(await readRange(S.SETTINGS));
  const match = objs.find(r => String(r.Key).trim() === key);
  if (match) await writeCell(S.SETTINGS, match._row, 2, val);
  else await appendRow(S.SETTINGS, [key, val]);
  cache.del("settings");
}
async function readVendors() {
  const products = await cached("products", readProducts);
  const names = new Set();
  products.forEach(p => { const v = String(p.Vendor || "").trim(); if (v) names.add(v); });
  const extra = await getSetting("ExtraVendors", "");
  if (extra) { try { JSON.parse(extra).forEach(v => { if (v) names.add(v); }); } catch (e) {} }
  return [...names].sort();
}

const VENDOR_ITEMS = {
  "Mauranipur (Shivam Sahu)": ["tel tin","nariyal","chabal","dal","haldi","lal mirch powder","dhaniya powder","namak","nirma","khatta meetha","aalu bhujia","navratan","bhel","kaju","magaj","meet masala","kichin king","chat masala","jeera powder masala","papad","jeera","nisree","green chilli","vinegar","red chilli","heeng","hani","gulab jal","methi","aajban","ararot","idli powder","ajinomoto","kali mirch powder","peanut","chole","long","sarso tel botal","imli","sambhar masala","white pepper","kastoori maithi","red kalar","green kalar","lal mirch khadi","khada dhaniya"],
  "Bada Bazar": ["kale dibba","combo","nepkin","spoon","clean wrap","silver rol","french fries lifafa","stro","chatni dibbi badi","lakdi chammach","chay gilas chote","chay gilas bade","pani gilas"],
  "Venktesh": ["french fries","dicheese","corn","cheese slices","cream","thaujan","myoonis","meggi","tameto ketchup","tameto sese","oregano","chilli flakes","white sauces","bread crumbs"],
};
function matchVendorForItem(name) {
  const norm = String(name).toLowerCase().replace(/\([^)]*\)/g, "").replace(/\s+/g, " ").trim();
  for (const v in VENDOR_ITEMS) if (VENDOR_ITEMS[v].indexOf(norm) !== -1) return v;
  return "";
}

// =================== AUTO-PO ENGINE ===================
async function checkAndCreateAutoPO(itemName) {
  if (!itemName) return null;
  return withLock("autopo", async () => {
    const item = await findProduct(itemName);
    if (!item || isDaily(item["Stock Type"])) return null;
    const min = num(item.Min), max = num(item.Max), cur = num(item["Current Stock"]);
    if (min <= 0 || cur > min) return null;
    // Zaroorat "Unit" (chhota, jaise pcs) mein nikalti hai, phir jitne poore carton/pkt (Base Unit) banein
    // utne hi auto PO mein jaate hain. Baaki (loose) hissa supervisor PO mein "Add-on" se jodta hai.
    const needNative = max > min ? Math.max(1, round3(max - cur)) : Math.max(1, round3(min * 2 - cur));
    const nativeUnit = String(item.Unit || "").trim();
    const baseUnit = String(item["Base Unit"] || "").trim();
    const suq = num(item["1 Stock Unit = (Base Qty)"]) || 1;
    let orderQty = needNative, orderUnit = nativeUnit;
    if (baseUnit && normH(baseUnit) !== normH(nativeUnit) && suq > 1) {
      orderQty = Math.max(1, Math.floor(needNative / suq + 1e-9)); // kam se kam 1 carton
      orderUnit = baseUnit;
    }
    cache.del("po");
    const pos = await cached("po", readPO);
    const existing = pos.find(p => normH(p["Item Name"]) === normH(itemName) && String(p.Status || "").trim() === "Pending");
    if (existing) return { skipped: true, reason: "Pending PO already exists", row: existing._row };
    const poId = "APO-" + Date.now() + "-" + Math.floor(Math.random() * 90 + 10);
    const vendor = item.Vendor || "Unassigned";
    await appendByHeaders(S.PO, {
      "PO ID": poId, "Timestamp": toISTISO(new Date()), "Item Name": item["Item Name (Standardized)"], "Category": item.Category || "",
      "Unit": orderUnit, "Qty Ordered": orderQty, "Auto Qty": orderQty, "Status": "Pending", "Requested By": "AUTO-PO",
      "Notes": `Auto: Stock ${cur} <= Min ${min} (need ${needNative} ${nativeUnit})`, "Vendor": vendor,
    }, PO_ALIAS);
    invalidate("po", "po_batches", "mpo", "dash");
    return { created: true, poId, itemName: item["Item Name (Standardized)"], qty: orderQty, unit: orderUnit, current: cur, min, max, vendor };
  });
}
async function runAutoPOForAll() {
  const products = await cached("products", readProducts);
  const results = { created: [], skipped: [], failed: [] };
  for (const p of products) {
    if (num(p.Min) > 0 && num(p["Current Stock"]) <= num(p.Min) && !isDaily(p["Stock Type"])) {
      try {
        const r = await checkAndCreateAutoPO(p["Item Name (Standardized)"]);
        if (r && r.created) results.created.push(r);
        else if (r && r.skipped) results.skipped.push({ name: p["Item Name (Standardized)"], reason: r.reason });
      } catch (e) { results.failed.push({ name: p["Item Name (Standardized)"], error: e.message }); }
    }
  }
  return results;
}

// =================== LOGIN / BOOTSTRAP / POLL / STATS ===================
function stripPw(s) { const o = Object.assign({}, s); delete o.Password; return o; }
function wantForRole(perm) {
  const want = [];
  if (perm === "SuperAdmin") want.push("staff", "allAttendance");
  else {
    want.push("myAttendance");
    if (perm === "Admin") want.push("stats", "products", "demands");
    else if (perm === "Hero" || perm === "Viewer") want.push("stats", "products", "demands", "vendors");
    else if (perm === "Supervisor") want.push("demands", "products", "vendors");
    else if (perm === "Cashier") want.push("products", "demands");
  }
  return want;
}

const WRITE_ROLES = {
  addStaff: ["Hero"], updateStaff: ["Hero"], deleteStaff: ["Hero"],
  editAttendancePunch: ["Hero", "SuperAdmin"],
  addPurchaseOrder: ["Supervisor", "Hero"], updatePOItem: ["Supervisor", "Hero"], cancelPO: ["Supervisor", "Hero"],
  clearPOBatch: ["Supervisor", "Hero"], generatePOBatch: ["Supervisor", "Hero"], autoTagVendors: ["Supervisor", "Hero"],
  runAutoPO: ["Supervisor", "Hero"], checkAutoPOForItem: ["Supervisor", "Hero"], setProductVendor: ["Supervisor", "Hero"], addVendor: ["Supervisor", "Hero"],
  addDemand: ["Cashier", "Supervisor", "Hero"], editDemand: ["Cashier", "Supervisor", "Hero"], deleteDemand: ["Cashier", "Supervisor", "Hero"],
  saveDemandFeedback: ["Cashier", "Supervisor", "Hero"], approveDemands: ["Cashier", "Supervisor", "Hero"], approveDemand: ["Cashier", "Supervisor", "Hero"],
  rejectDemands: ["Cashier", "Supervisor", "Hero"], rejectDemand: ["Cashier", "Supervisor", "Hero"],
  updateCylinderPrice: ["User", "Cashier", "Supervisor", "Hero"], addCylinderEntry: ["User", "Cashier", "Supervisor", "Hero"],
  // 🆕 Expense (kharcha) — Supervisor maangta hai, Admin/Hero approve karke paise bhejte hain
  addExpense: ["Supervisor"], uploadExpenseReceipt: ["Supervisor"],
  decideExpense: ["Admin", "Hero"], markExpensePaid: ["Admin", "Hero"], reopenExpenseReceipt: ["Admin", "Hero"],
  // 🆕 Attendance correction — request sirf Cashier, approve sirf Hero
  addAttFix: ["Cashier"], decideAttFix: ["Hero"],
  // 🆕 Admin absent — kisi bhi staff ka poora din ya double shift mein se 1 shift absent
  markAbsent: ["Admin", "Hero", "SuperAdmin"],
};
// =================== 🔐 LOGIN TOKEN (har request par pehchaan) ===================
// Login par server ek signed token deta hai — app use phone mein rakhta hai aur har request ke saath bhejta hai.
// Server sirf token se user maanta hai (_uid / userId jo app bheje wo nahi). Token ke andar password ka "nishaan" hai:
// password badla ya staff hataya → us user ke saare tokens turant bekaar. Koi table/sheet nahi — Render restart par bhi chalega.
// Env (optional): AUTH_SECRET (na ho to service-account se bana leta hai), AUTH_DAYS (default 30)
const AUTH_SECRET = (process.env.AUTH_SECRET || "").trim() || crypto.createHash("sha256").update("pfz-auth|" + (process.env.GOOGLE_SERVICE_ACCOUNT || "") + "|" + (process.env.SHEET_ID || "")).digest("hex");
const AUTH_DAYS = Math.max(1, Number(process.env.AUTH_DAYS) || 30);
function b64u(buf) { return Buffer.from(buf).toString("base64").replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, ""); }
function hmac(txt) { return crypto.createHmac("sha256", AUTH_SECRET).update(txt).digest(); }
function pwMark(user, password) { return b64u(hmac("pw|" + String(user).toLowerCase().trim() + "|" + String(password).trim())).slice(0, 16); }
function makeToken(staffRow) {
  const body = b64u(JSON.stringify({ u: String(staffRow.User).trim(), p: pwMark(staffRow.User, staffRow.Password), e: Date.now() + AUTH_DAYS * 86400000 }));
  return body + "." + b64u(hmac("t|" + body));
}
function authErr(msg) { return Object.assign(new Error(msg), { auth: true }); }
async function verifyToken(token) {
  const t = String(token || "");
  const dot = t.indexOf(".");
  if (!t || dot < 1) throw authErr("Login zaroori hai — dobara login karo.");
  const body = t.slice(0, dot), sig = Buffer.from(t.slice(dot + 1));
  const good = Buffer.from(b64u(hmac("t|" + body)));
  if (sig.length !== good.length || !crypto.timingSafeEqual(sig, good)) throw authErr("Login sahi nahi hai — dobara login karo.");
  let d; try { d = JSON.parse(Buffer.from(body.replace(/-/g, "+").replace(/_/g, "/"), "base64").toString("utf8")); } catch (e) { throw authErr("Login sahi nahi hai — dobara login karo."); }
  if (!(d.e > Date.now())) throw authErr("Login purana ho gaya — dobara login karo.");
  const staff = await cached("staff", readStaff);
  const me = staff.find(r => String(r.User || "").toLowerCase().trim() === String(d.u).toLowerCase().trim());
  if (!me) throw authErr("Ye ID ab Staff list mein nahi hai.");
  if (pwMark(me.User, me.Password) !== d.p) throw authErr("Password badal gaya hai — naye password se login karo.");
  return me;
}
// Galat password baar-baar: ek ID par 15 min mein 8 galat try → 15 min ke liye ruk jao
const LOGIN_FAILS = new Map();
function loginGuard(userId) {
  const k = String(userId || "").toLowerCase().trim(), now = Date.now();
  const f = (LOGIN_FAILS.get(k) || []).filter(t => now - t < 15 * 60000);
  LOGIN_FAILS.set(k, f);
  if (f.length >= 8) throw new Error("Bahut baar galat password — 15 minute baad try karo.");
  return () => { f.push(now); LOGIN_FAILS.set(k, f); };
}

async function handleLogin(p) {
  const fail = loginGuard(p.userId);
  cache.del("staff"); // naya password / naya staff turant chale
  const staff = await cached("staff", readStaff);
  const match = staff.find(r => String(r.User || "").toLowerCase().trim() === String(p.userId).toLowerCase().trim() && String(r.Password || "").trim() !== "" && String(r.Password || "").trim() === String(p.password).trim());
  if (!match) { fail(); throw new Error("Invalid User ID or Password"); }
  LOGIN_FAILS.delete(String(p.userId || "").toLowerCase().trim());
  const result = { userId: match.User, name: match.Name, designation: match.Designation, shift: match["Shift Timing"], permission: String(match.Permission || "").trim(), token: makeToken(match) };
  try { result.bootstrap = await handleBootstrap({ want: wantForRole(result.permission), userId: result.userId, showPasswords: ["Hero", "SuperAdmin"].includes(result.permission) }); }
  catch (e) { console.error("Bootstrap:", e.message); result.bootstrap = {}; }
  return result;
}

async function handleBootstrap(p) {
  const want = p.want || [];
  const out = { poll: null }; // sirf maangi hui lists bhejo — khali [] bhejne se app galat cache kar leta tha
  const tasks = [];
  if (want.includes("products")) tasks.push(cached("products", readProducts).then(d => out.products = d).catch(() => {}));
  if (want.includes("demands")) tasks.push(cached("demands", readDemands).then(d => out.demands = d).catch(() => {}));
  if (want.includes("staff")) tasks.push(cached("staff", readStaff).then(d => out.staff = p.showPasswords ? d : d.map(stripPw)).catch(() => {}));
  if (want.includes("vendors")) tasks.push(cached("vendors", readVendors).then(d => out.vendors = d).catch(() => {}));
  if (want.includes("stats")) tasks.push(buildDashboardStats().then(d => out.stats = d).catch(() => {}));
  if (want.includes("myAttendance") || want.includes("allAttendance")) {
    tasks.push(cached("attendance", readAttendance).then(d => {
      if (want.includes("myAttendance")) out.myAttendance = d.filter(r => String(r["User ID"]).toLowerCase().trim() === String(p.userId).toLowerCase().trim());
      if (want.includes("allAttendance")) out.allAttendance = d;
    }).catch(() => {}));
  }
  await Promise.all(tasks);
  try { out.poll = await buildPoll(); } catch (e) {}
  return out;
}

async function buildPoll() {
  const demands = await cached("demands", readDemands);
  const products = await cached("products", readProducts).catch(() => []);
  const dailyNames = new Set(products.filter(p => isDaily(p["Stock Type"])).map(p => normH(p["Item Name (Standardized)"])));
  let pending = 0, newest = null, pendingStocked = 0, newestStocked = null;
  demands.forEach(d => {
    if (d.Status !== "Pending") return;
    pending++; if (!newest || new Date(d.Timestamp) > new Date(newest.Timestamp)) newest = d;
    if (!dailyNames.has(normH(d["Item Name"]))) { pendingStocked++; if (!newestStocked || new Date(d.Timestamp) > new Date(newestStocked.Timestamp)) newestStocked = d; }
  });
  const brief = (d) => d ? { item: d["Item Name"], qty: d["Qty Requested"], unit: d.Unit, by: d["Raised By"] } : null;
  const sig = demands.length + "|" + demands.slice(0, 300).map(d => d["Demand ID"] + d.Status + d["Qty Requested"] + d["Approved Qty"] + d.Feedback + d.Rate).join(",")
    + "|" + products.map(p => p["Item Name (Standardized)"] + p["Current Stock"] + p.Rate).join(",");
  // pendingStocked/newestStocked = Supervisor ke liye (Daily Market wali demand Supervisor ko nahi dikhti)
  const ireq = await cached("itemreq", readItemRequests).catch(() => []);
  const ireqPending = ireq.filter(r => r.Status === "Pending");
  const ireqSig = ireq.slice(0, 200).map(r => r["Req ID"] + r.Status).join(",");
  return { ver: DATA_VER + "-" + hashStr(sig + "|" + ireqSig), pending, newest: brief(newest), pendingStocked, newestStocked: brief(newestStocked),
    itemReqPending: ireqPending.length, newestItemReq: ireqPending[0] ? { item: ireqPending[0]["Item Name"], by: ireqPending[0]["Requested By"], forType: ireqPending[0].For } : null };
}

async function buildDashboardStats() {
  const products = (await cached("products", readProducts)).filter(p => String(p["Item Name (Standardized)"] || "").trim() !== "");
  const attendance = (await cached("attendance", readAttendance)).slice(-700);
  const demands = await cached("demands", readDemands);
  const pos = await cached("po", readPO);
  const staff = await cached("staff", readStaff);
  const istNow = new Date(Date.now() + 5.5 * 3600000);
  const today = istNow.toISOString().slice(0, 10);
  const isPresentRow = (a) => a["IN Time"] && String(a["Absent Mark"] || "").trim() !== "Full Day";   // 🆕 admin ka Full Day absent = present nahi
  const presentIds = new Set(attendance.filter(a => String(a.Date || "").slice(0, 10) === today && isPresentRow(a)).map(a => a["User ID"]));
  const totalStaff = staff.filter(s => !["Admin", "SuperAdmin", "Hero", "Viewer"].includes(String(s.Permission || "").trim())).length;
  const health = { healthy: 0, low: 0, overstock: 0 };
  const categoryStock = {};
  products.forEach(p => {
    if (isDaily(p["Stock Type"])) return;
    const min = num(p.Min), max = num(p.Max), cur = num(p["Current Stock"]);
    const cat = p.Category || "Other"; categoryStock[cat] = round3((categoryStock[cat] || 0) + cur);
    if (min > 0 && cur <= min) health.low++; else if (max > 0 && cur >= max) health.overstock++; else health.healthy++;
  });
  const trend = [];
  for (let i = 6; i >= 0; i--) {
    const d = new Date(istNow); d.setDate(d.getDate() - i);
    const key = d.toISOString().slice(0, 10);
    const ids = new Set(attendance.filter(a => String(a.Date || "").slice(0, 10) === key && isPresentRow(a)).map(a => a["User ID"]));
    trend.push({ date: key, present: ids.size });
  }
  const poStatus = { Pending: 0, Ordered: 0, Received: 0, Cancelled: 0 };
  pos.forEach(p => { const s = String(p.Status || "").trim(); if (poStatus.hasOwnProperty(s)) poStatus[s]++; else if (s.indexOf("Received") === 0) poStatus.Received++; });
  const topDemandItems = products.map(p => ({ name: p["Item Name (Standardized)"], demand: num(p["Deman for canteen"]) })).filter(p => p.demand > 0).sort((a, b) => b.demand - a.demand).slice(0, 5);
  return { totalStaff, presentToday: presentIds.size, absentToday: Math.max(totalStaff - presentIds.size, 0), totalProducts: products.length, lowStockCount: health.low, pendingDemands: demands.filter(d => d.Status === "Pending").length, pendingPOs: pos.filter(p => p.Status === "Pending").length, attendanceTrend: trend, categoryStock, lateToday: attendance.filter(a => String(a.Date || "").slice(0, 10) === today && a["IN Status"] === "Late").length, stockHealth: health, poStatus, topDemandItems };
}

// =================== DEMAND HANDLERS ===================
// Demand sheet: A ID | B Timestamp | C Raised By | D Item | E Category | F Unit | G Qty | H Status |
// I Warehouse Stock After | J Notes | K Approved Qty | L Approved At | M Feedback | N Feedback At |
// O Approved By | P Rate (₹/unit) | Q Amount (₹)
let DEMAND_HDR_OK = false;
async function ensureDemandHeaders() {
  if (DEMAND_HDR_OK) return;
  try {
    await ensureCols(S.DEMAND, 21);
    const h = (await readRange(S.DEMAND, "O1:U1", "FORMATTED_VALUE"))[0] || [];
    const want = ["Approved By", "Rate (₹/unit)", "Amount (₹)", "Source", "Market Qty", "Market Rate (₹/unit)", "Market Amount (₹)"];
    const cells = [];
    want.forEach((w, i) => { if (!String(h[i] || "").trim()) cells.push({ row: 1, col: 15 + i, value: w }); });
    await batchWrite(S.DEMAND, cells);
    DEMAND_HDR_OK = true;
  } catch (e) { console.error("Demand headers:", e.message); }
}
async function readDemandRow(row) {
  return (await readRange(S.DEMAND, `A${row}:U${row}`, "UNFORMATTED_VALUE"))[0] || [];
}
function whoLabel(name, role) {
  const n = String(name || "").trim(); const r = String(role || "").trim();
  return n ? (r ? `${n} (${r})` : n) : "";
}

async function handleAddDemand(p) {
  // Cashier sirf list wale item ki demand daal sakta hai — naya item sirf Hero banata hai
  if (p.mode === "new" || p.newName) throw new Error("Naya item sirf Hero bana sakta hai — dropdown se item chuno.");
  const role = await roleOf(p);
  const item = await findProduct(p.itemName);
  if (!item) throw new Error(`"${p.itemName}" list mein nahi hai — Hero se item banwao.`);
  if (role === "Supervisor" && !isDaily(item["Stock Type"])) throw new Error("Supervisor sirf Daily Market item ki demand daal sakta hai — Stocked item ki demand Cashier daalta hai.");
  const qty = num(p.qty); if (!(qty > 0)) throw new Error("Valid quantity daalo");
  const unit = checkUnit(item, p.unit, role);
  await ensureDemandHeaders();
  const itemName = item["Item Name (Standardized)"];
  const id = "DMD-" + Date.now() + "-" + Math.floor(Math.random() * 90 + 10);
  const rowNum = await appendRow(S.DEMAND, [id, toISTISO(new Date()), p.raisedBy || "", itemName, item.Category || "", unit, qty, "Pending", "", p.notes || "", "", "", "", "", "", "", ""]);
  const native = toNative(item, qty, unit);
  const { after } = await mutateProduct({ name: itemName }, (b, C) => ({ [C.DEMAND]: round3(b["Deman for canteen"] + native), [C.DEMANDUNIT]: b.Unit }));
  invalidate("demands", "dash");
  return { id, row: rowNum, itemName, unit, product: after };
}

async function approveOne(it, role, by) {
  let row = Number(it.row); if (!row || row < 2) throw new Error("Invalid row");
  const approved = Number(it.approvedQty);
  if (it.approvedQty === "" || it.approvedQty === undefined || isNaN(approved) || approved < 0) throw new Error("Approve qty sahi nahi hai");
  let d = await readDemandRow(row);
  // 🆕 Demand ID match: sheet mein row upar-neeche ho gayi ho to bhi SAHI demand approve ho (galat row kabhi nahi)
  const wantId = String(it.demandId || "").trim();
  if (wantId && String(d[0] || "").trim() !== wantId) {
    const col = await readRange(S.DEMAND, "A1:A", "UNFORMATTED_VALUE");
    const idx = col.findIndex((r, i) => i > 0 && String((r && r[0]) || "").trim() === wantId);
    if (idx < 1) throw new Error("Ye demand sheet mein nahi mili (delete ya badal gayi) — page refresh karo.");
    row = idx + 1; d = await readDemandRow(row);
  }
  const status = String(d[7] || "Pending").trim();
  // 🆕 IDEMPOTENT: pehle hi Approved hai (retry / double-tap / net slow) → dobara stock nahi badlega, seedha OK
  if (status === "Approved") {
    return { autoPO: null, result: { row, ok: true, already: true, approvedQty: num(d[10]), unit: String(d[5] || ""), rate: money(d[15]), amount: money(d[16]), approvedBy: String(d[14] || ""), approvedAt: normalizeDateTime(d[11]), warning: "", product: null, marketQty: num(d[18]), marketRate: money(d[19]), marketAmount: money(d[20]) } };
  }
  if (status !== "Pending") throw new Error("Ye demand pehle hi " + status + " ho chuki hai.");
  const itemName = String(d[3] || "").trim();
  const item = await findProduct(itemName);
  if (!item) throw new Error(`"${itemName}" Product Master mein nahi mila — Hero se item check karwao.`);
  const daily = isDaily(item["Stock Type"]);
  if (role) {
    if (daily && !["Cashier", "Supervisor", "Hero"].includes(role)) throw new Error("Daily-Market demand Cashier / Supervisor (ya Hero) approve karta hai.");
    if (!daily && !["Supervisor", "Hero"].includes(role)) throw new Error("Stocked demand sirf Supervisor (ya Hero) approve kar sakta hai.");
  }
  let unit;
  try { unit = checkUnit(item, it.unit || d[5] || item.Unit, role); }
  catch (e) { if (it.unit) throw e; unit = item.Unit; } // purani demand ka galat unit → item ka Unit

  // Daily Market: rate ya kul amount zaroori (kitne ka pada)
  let rate = "", amount = "";
  if (daily && approved > 0) {
    rate = money(it.rate); amount = money(it.amount);
    const okRate = rate !== "" && rate > 0, okAmt = amount !== "" && amount > 0;
    if (!okRate && !okAmt) throw new Error(`${itemName}: Daily Market approve karte time rate ya kul amount daalna zaroori hai.`);
    if (!okRate) rate = round2(amount / approved);
    if (!okAmt) amount = round2(rate * approved);
  }
  const nowIso = toISTISO(new Date());
  const native = toNative(item, approved, unit);
  let product = item, warning = "", productDelta = 0, beforeProd = null;
  // 🆕 BAHAR SE (Market / Loose) — Stocked item godown mein kam / khatam ho aur Supervisor bahar se laakar de.
  // marketQty = approved qty ka wo hissa jo godown se nahi, bahar se aaya (same unit mein).
  //   Approved += poori approved qty   |   Purchase += marketQty   →   Current = Opening + Purchase − Approved
  //   Net asar godown par sirf (approved − marketQty) ka hota hai, isliye stock kabhi galat minus nahi hota.
  let mkQty = 0, mkRate = "", mkAmount = "", mkNative = 0;
  if (!daily && approved > 0 && it.marketQty !== undefined && String(it.marketQty).trim() !== "") {
    mkQty = round3(num(it.marketQty));
    if (mkQty < 0) throw new Error(`${itemName}: bahar se laayi qty negative nahi ho sakti.`);
    if (mkQty > round3(approved)) throw new Error(`${itemName}: bahar se laayi qty (${mkQty}) approve qty (${approved}) se zyada nahi ho sakti.`);
    if (mkQty > 0) {
      mkRate = money(it.marketRate); mkAmount = money(it.marketAmount);
      const okR = mkRate !== "" && mkRate > 0, okA = mkAmount !== "" && mkAmount > 0;
      if (!okR && !okA) throw new Error(`${itemName}: bahar se liya hai to rate ya kul amount daalna zaroori hai.`);
      if (!okR) mkRate = round2(mkAmount / mkQty);
      if (!okA) mkAmount = round2(mkRate * mkQty);
      mkNative = Math.min(toNative(item, mkQty, unit), native);
    }
  }
  if (!daily && native > 0) {
    // Stocked: Approved Demand Qty (J) mein Unit (pcs) ke hisaab se jodo, K = Unit
    const res = await mutateProduct({ name: itemName }, (b, C) => {
      const ch = { [C.APPROVED]: round3(b["Approved Demand Qty by supervisor"] + native), [C.APPROVEDUNIT]: b.Unit };
      if (mkNative > 0) {
        ch[C.PURCHASE] = round3(b["Purchase Stock  QTy"] + mkNative); ch[C.PURCHASEUNIT] = b.Unit;   // bahar se aaya maal = purchase
        ch[C.RATE] = mkRate; ch[C.RATEUNIT] = unit;                                                  // latest market rate
      }
      return ch;
    });
    product = res.after; productDelta = native; beforeProd = res.before;
    if (product["Current Stock"] < 0) warning = `${itemName}: approve ke baad stock ${product["Current Stock"]} ${product.Unit} (minus) ho gaya — bahar se laayi qty daalo ya Manual Purchase entry karo.`;
  } else if (daily && rate !== "") {
    // Daily Market: Product Master ka Rate + Unit of rate update, purana→naya Rate History mein
    const res = await mutateProduct({ name: itemName }, (b, C) => {
      const ch = {};
      if (String(b.Rate) !== String(rate)) ch[C.RATE] = rate;
      if (normH(b["Unit of rate"]) !== normH(unit)) ch[C.RATEUNIT] = unit;
      return ch;
    });
    product = res.after;
    if (String(res.before.Rate) !== String(rate)) logRateChange(itemName, res.before.Rate, rate, unit, "Daily Market approve", by, d[0]);
  }
  const fb = String(it.feedback || "").trim().slice(0, 500);
  const cells = [
    { row, col: 8, value: "Approved" }, { row, col: 6, value: unit }, { row, col: 11, value: approved },
    { row, col: 12, value: nowIso }, { row, col: 9, value: daily ? "" : product["Current Stock"] },
  ];
  if (by) cells.push({ row, col: 15, value: by });
  if (rate !== "") cells.push({ row, col: 16, value: rate }, { row, col: 17, value: amount });
  if (fb) cells.push({ row, col: 13, value: fb }, { row, col: 14, value: nowIso });
  if (!daily && approved > 0) {
    cells.push({ row, col: 18, value: mkQty <= 0 ? "Godown" : (mkQty >= round3(approved) ? "Market" : "Godown + Market") });
    if (mkQty > 0) cells.push({ row, col: 19, value: mkQty }, { row, col: 20, value: mkRate }, { row, col: 21, value: mkAmount });
  }
  let mpoRow = 0;
  try {
    if (mkNative > 0) {
      // Purchase Orders sheet mein pakka record (MPO-…) — Manual Purchase list mein bhi dikhega, demand se linked
      const mpoId = "MPO-" + Date.now() + "-" + Math.floor(Math.random() * 90 + 10);
      mpoRow = await appendByHeaders(S.PO, {
        "PO ID": mpoId, "Timestamp": nowIso, "Item Name": itemName, "Category": item.Category || "", "Unit": unit, "Qty Ordered": mkQty,
        "Status": "Received (Manual)", "Requested By": by || "", "Notes": `Market se (loose) — demand ${d[0] || ("row " + row)}`, "Vendor": "Market (Bahar se)",
        "Rate": mkRate, "Unit of rate": unit, "Expiry Date": "", "Qty (pcs)": mkNative, "Source Demand": d[0] || ("row " + row), "Amount": mkAmount,
      }, PO_ALIAS);
      invalidate("po", "po_batches", "mpo");
    }
    await batchWrite(S.DEMAND, cells);
  } catch (e) {
    if (productDelta) {
      try {
        await mutateProduct({ name: itemName }, (b, C) => {
          const ch = { [C.APPROVED]: round3(b["Approved Demand Qty by supervisor"] - productDelta) };
          if (mkNative > 0) {
            ch[C.PURCHASE] = round3(b["Purchase Stock  QTy"] - mkNative);
            if (beforeProd) { ch[C.RATE] = beforeProd.Rate === undefined ? "" : beforeProd.Rate; ch[C.RATEUNIT] = beforeProd["Unit of rate"] || ""; }
          }
          return ch;
        });
      } catch (_) {}
    }
    if (mpoRow) { try { await writeByHeaders(S.PO, mpoRow, { "Status": "Cancelled", "Last Edited": toISTISO(new Date()) }, PO_ALIAS); invalidate("po", "po_batches", "mpo"); } catch (_) {} }
    throw e;
  }
  if (mkNative > 0 && beforeProd) logRateChange(itemName, beforeProd.Rate, mkRate, unit, "Market purchase (demand)", by, d[0] || "");
  cache.del("demands"); DATA_VER++;   // status sheet mein likh gaya — turant fresh dikhe
  // Auto-PO ab background mein (approve ko slow nahi karta) — app is result ko use nahi karta
  let autoPO = null;
  if (!daily) { checkAndCreateAutoPO(itemName).catch(e => console.error("AutoPO:", e.message)); }
  return { autoPO, result: { row, ok: true, approvedQty: approved, unit, rate, amount, approvedBy: by, approvedAt: nowIso, warning, product, marketQty: mkQty, marketRate: mkRate, marketAmount: mkAmount } };
}

async function handleApproveDemands(p) {
  const items = Array.isArray(p.items) ? p.items : [];
  if (!items.length) throw new Error("Koi demand select nahi hui.");
  await ensureDemandHeaders();
  const role = await roleOf(p);
  const by = whoLabel(p.approvedBy || p.by, role || p.role);
  const results = [], autoPOs = [];
  for (const it of items) {
    try {
      const r = await withLock("demand:" + Number(it.row), () => approveOne(it, role, by));
      if (r.autoPO) autoPOs.push(r.autoPO);
      results.push(r.result);
    } catch (e) { results.push({ row: it.row, ok: false, error: e.message }); }
  }
  invalidate("demands", "dash");
  return { results, autoPOs };
}

async function reduceProductDemand(itemName, qty, unit) {
  if (!itemName || !qty) return null;
  const item = await findProduct(itemName);
  if (!item) return null;
  const native = toNative(item, qty, unit || item.Unit);
  const { after } = await mutateProduct({ name: itemName }, (b, C) => ({ [C.DEMAND]: Math.max(0, round3(b["Deman for canteen"] - native)) }));
  return after;
}

async function handleRejectDemands(p) {
  const rows = Array.isArray(p.rows) ? p.rows.map(Number) : [];
  if (!rows.length) throw new Error("Koi demand select nahi hui.");
  await ensureDemandHeaders();
  const role = await roleOf(p);
  const by = whoLabel(p.approvedBy || p.by, role || p.role);
  const results = [];
  for (const row of rows) {
    try {
      const product = await withLock("demand:" + row, async () => {
        if (!row || row < 2) throw new Error("Invalid row");
        const d = await readDemandRow(row);
        const status = String(d[7] || "Pending").trim();
        if (status !== "Pending") throw new Error("Ye demand pehle hi " + status + " ho chuki hai.");
        const it = await findProduct(String(d[3] || "").trim());
        const daily = it && isDaily(it["Stock Type"]);
        if (role && role !== "Hero") {
          if (daily && !["Cashier", "Supervisor"].includes(role)) throw new Error("Daily-Market demand Cashier / Supervisor (ya Hero) reject karta hai.");
          if (!daily && role !== "Supervisor") throw new Error("Stocked demand sirf Supervisor (ya Hero) reject kar sakta hai.");
        }
        const after = await reduceProductDemand(String(d[3] || "").trim(), num(d[6]), d[5]);
        const cells = [{ row, col: 8, value: "Rejected" }, { row, col: 12, value: toISTISO(new Date()) }];
        if (by) cells.push({ row, col: 15, value: by });
        await batchWrite(S.DEMAND, cells);
        return after;
      });
      results.push({ row, ok: true, product });
    } catch (e) { results.push({ row, ok: false, error: e.message }); }
  }
  invalidate("demands", "dash");
  return { results };
}

function assertEditable(r, p) {
  const status = String(r[7] || "Pending").trim();
  if (status !== "Pending") throw new Error("Ye demand pehle hi " + status + " ho chuki hai.");
  const t = parseIST(normalizeDateTime(r[1]));
  if (!isNaN(t) && Date.now() - t > DEMAND_EDIT_WINDOW_MS + GRACE_MS) throw new Error("1 ghanta ho gaya — ab ye demand edit/delete nahi ho sakti (lock).");
  if (p.by && String(r[2] || "").trim() && normH(r[2]) !== normH(p.by)) throw new Error("Sirf demand banane wala hi edit/delete kar sakta hai.");
}

async function handleEditDemand(p) {
  const row = Number(p.row);
  if (!row || row < 2) throw new Error("Invalid row");
  const newQty = Number(p.newQty);
  if (isNaN(newQty) || newQty <= 0) throw new Error("Invalid quantity");
  return withLock("demand:" + row, async () => {
    const r = await readDemandRow(row);
    assertEditable(r, p);
    const itemName = String(r[3] || "").trim();
    const oldQty = num(r[6]);
    const item = await findProduct(itemName);
    let product = null;
    if (item) {
      const diff = round3(toNative(item, newQty, r[5]) - toNative(item, oldQty, r[5]));
      if (diff !== 0) product = (await mutateProduct({ name: itemName }, (b, C) => ({ [C.DEMAND]: Math.max(0, round3(b["Deman for canteen"] + diff)) }))).after;
    }
    await batchWrite(S.DEMAND, [{ row, col: 7, value: newQty }]);
    invalidate("demands", "dash");
    return { row, oldQty, newQty, product };
  });
}

async function handleDeleteDemand(p) {
  const row = Number(p.row);
  if (!row || row < 2) throw new Error("Invalid row");
  return withLock("demand:" + row, async () => {
    const r = await readDemandRow(row);
    assertEditable(r, p);
    const product = await reduceProductDemand(String(r[3] || "").trim(), num(r[6]), r[5]);
    await batchWrite(S.DEMAND, [{ row, col: 8, value: "Cancelled" }]);
    invalidate("demands", "dash");
    return { row, product };
  });
}

async function handleSaveDemandFeedback(p) {
  const row = Number(p.row); if (!row || row < 2) throw new Error("Invalid row");
  const feedback = String(p.feedback || "").trim().slice(0, 500);
  if (!feedback) throw new Error("Feedback khali hai");
  const r = await readDemandRow(row);
  if (String(r[7] || "").trim() !== "Approved") throw new Error("Feedback sirf approved demand par diya ja sakta hai.");
  const base = parseIST(normalizeDateTime(r[11])) || parseIST(normalizeDateTime(r[1]));
  if (!isNaN(base) && Date.now() - base > DEMAND_FEEDBACK_WINDOW_MS + GRACE_MS) throw new Error("3 din ho gaye — feedback ab lock ho chuka hai.");
  const nowIso = toISTISO(new Date());
  await batchWrite(S.DEMAND, [{ row, col: 13, value: feedback }, { row, col: 14, value: nowIso }]);
  invalidate("demands");
  return { row, feedback, feedbackAt: nowIso };
}

// =================== ATTENDANCE HANDLERS ===================
function businessDateKey(d) {
  const ist = new Date(new Date(d).getTime() + 5.5 * 3600000);
  if (ist.getUTCHours() < 3) ist.setUTCDate(ist.getUTCDate() - 1);
  return ist.toISOString().slice(0, 10);
}

async function handleMarkAttendance(p) {
  const now = new Date();
  const dateStr = businessDateKey(now);
  const type = p.type === "OUT" ? "OUT" : "IN";
  const rows = await readRange(S.ATTENDANCE, "A1:R", "FORMATTED_VALUE");
  if (rows.length < 1) throw new Error("Attendance sheet khaali");
  const headers = rows[0].map(h => String(h).trim());
  const ci = {}; headers.forEach((h, i) => { ci[h] = i; });
  let todayRow = -1;
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][ci["User ID"]] || "").trim() === String(p.userId).trim() && normalizeDate(rows[i][ci["Date"]]) === dateStr) { todayRow = i + 1; break; }
  }
  if (type === "IN" && todayRow > 0 && rows[todayRow - 1][ci["IN Time"]]) throw new Error("Aap already IN punch kar chuke ho.");
  if (type === "OUT") {
    if (todayRow <= 0) throw new Error("Pehle IN punch karo.");
    if (rows[todayRow - 1][ci["OUT Time"]]) throw new Error("Aap already OUT punch kar chuke ho.");
  }
  const photoUrl = await uploadPhotoToDrive(p.photoBase64, p.userId, p.name || p.userId);
  const mapsLink = (p.lat && p.lng) ? ("https://www.google.com/maps?q=" + p.lat + "," + p.lng) : "";
  const nowIso = toISTISO(now);
  let status;
  if (type === "IN") {
    status = computeInStatus(p.shift, now);
    await appendRow(S.ATTENDANCE, [dateStr, p.userId, p.name || "", p.designation || "", p.shift || "", nowIso, photoUrl, mapsLink, p.lat || "", p.lng || "", status, "", "", "", "", "", "", "Present"]);
  } else {
    status = computeOutStatus(p.shift, now);
    const cells = [];
    const put = (h, v) => { if (ci[h] !== undefined) cells.push({ row: todayRow, col: ci[h] + 1, value: v }); };
    put("OUT Time", nowIso); put("OUT Photo URL", photoUrl); put("OUT Maps Link", mapsLink);
    put("OUT Latitude", p.lat || ""); put("OUT Longitude", p.lng || ""); put("OUT Status", status);
    await batchWrite(S.ATTENDANCE, cells);
  }
  invalidate("attendance", "dash");
  return { status, type, photoUrl, istTime: nowIso };
}

async function handleEditAttendancePunch(p) {
  const rows = await readRange(S.ATTENDANCE, "A1:R", "FORMATTED_VALUE");
  const headers = rows[0].map(h => String(h).trim());
  const ci = {}; headers.forEach((h, i) => { ci[h] = i; });
  const note = "Manually corrected by " + (p.editedBy || "SuperAdmin");
  let ex = -1;
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][ci["User ID"]] || "").trim() === String(p.userId).trim() && normalizeDate(rows[i][ci["Date"]]) === p.dateISO) { ex = i + 1; break; }
  }
  if (p.inTime) {
    const ts = p.dateISO + "T" + p.inTime + ":00";
    const inMin = hmToMinutes(p.inTime);
    const inStatus = inMin === null ? "Marked" : computeInStatusAt(p.shift, inMin);
    if (ex > 0) {
      const cells = [{ row: ex, col: ci["IN Time"] + 1, value: ts }, { row: ex, col: ci["IN Photo URL"] + 1, value: note }];
      if (ci["IN Status"] !== undefined) cells.push({ row: ex, col: ci["IN Status"] + 1, value: inStatus });
      await batchWrite(S.ATTENDANCE, cells);
    } else {
      ex = await appendRow(S.ATTENDANCE, [p.dateISO, p.userId, p.name, p.designation, p.shift, ts, note, "", "", "", inStatus, "", "", "", "", "", "", "Present"]);
    }
  }
  if (p.outTime) {
    if (ex <= 0) throw new Error("Pehle IN set karo");
    const ts = p.dateISO + "T" + p.outTime + ":00";
    const outMin = hmToMinutes(p.outTime);
    const outStatus = outMin === null ? "Marked" : computeOutStatusAt(p.shift, outMin);
    const cells = [{ row: ex, col: ci["OUT Time"] + 1, value: ts }, { row: ex, col: ci["OUT Photo URL"] + 1, value: note }];
    if (ci["OUT Status"] !== undefined) cells.push({ row: ex, col: ci["OUT Status"] + 1, value: outStatus });
    await batchWrite(S.ATTENDANCE, cells);
  }
  invalidate("attendance", "dash");
  return { ok: true };
}

// =================== 🆕 STOCK ENTRY (Warehouse + Manual Purchase) — common logic ===================
// kind "wh"  → W/H Opening (Full Pack / Loose) mein judta hai, log "Warehouse Entry Log" mein
// kind "mp"  → Purchase Stock QTy (L) mein judta hai, M = Unit, log "Purchase Orders" (MPO-...) mein
function readEntryInputs(p, item, role) {
  const qty = num(p.qty !== undefined ? p.qty : p.newQty);
  if (!(qty > 0)) throw new Error("Valid quantity daalo");
  const unit = checkUnit(item, p.unit || item.Unit, role);
  const rate = money(p.rate);
  let rateUnit = String(p.rateUnit || "").trim();
  if (rateUnit) rateUnit = (allowedUnits(item).find(u => normH(u) === normH(rateUnit))) || (role === "Hero" ? rateUnit : (normH(rateUnit) === normH(item["Unit of rate"]) ? item["Unit of rate"] : unit));
  const expiry = p.expiryDate ? (normalizeDate(p.expiryDate) || "") : "";
  const vendor = (p.vendor === undefined || p.vendor === null) ? null : String(p.vendor).trim();
  return { qty, unit, native: toNative(item, qty, unit), rate, rateUnit, expiry, vendor };
}
function extraProductCells(b, C, inp) {
  const ch = {};
  if (inp.rate !== "") { if (String(b.Rate) !== String(inp.rate)) ch[C.RATE] = inp.rate; ch[C.RATEUNIT] = inp.rateUnit || b["Unit of rate"] || inp.unit; }
  if (inp.expiry) ch[C.EXPIRY] = inp.expiry;
  if (inp.vendor !== null && inp.vendor !== b.Vendor) ch[C.VENDOR] = inp.vendor;
  return ch;
}
function stockDeltaCells(kind, b, C, delta) {
  if (kind === "wh") return openingCells(b, b["Warehouse Stock Qty Opening STock"] + delta, C);
  return { [C.PURCHASE]: round3(b["Purchase Stock  QTy"] + delta), [C.PURCHASEUNIT]: b.Unit };
}
const MP_HDR = ["PO ID", "Timestamp", "Item Name", "Category", "Unit", "Qty Ordered", "Status", "Requested By", "Notes", "Vendor", "Rate", "Unit of rate", "Expiry Date", "Qty (pcs)", "Last Edited", "Source Demand"];

async function addStockEntry(kind, p) {
  const role = await requireRole(p, ["Supervisor", "Hero"], kind === "wh" ? "Warehouse Stock Entry" : "Purchase entry");
  if (p.mode === "new" || p.newName) throw new Error("Naya item sirf Hero bana sakta hai (Item Master se).");
  const item = await findProduct(p.itemName);
  if (!item) throw new Error(`"${p.itemName}" list mein nahi hai — Hero se item banwao.`);
  if (isDaily(item["Stock Type"])) throw new Error("Daily-Market item mein stock entry nahi hoti.");
  const inp = readEntryInputs(p, item, role);
  const name = item["Item Name (Standardized)"];
  const { before, after } = await mutateProduct({ name }, (b, C) => Object.assign({}, stockDeltaCells(kind, b, C, inp.native), extraProductCells(b, C, inp)));
  const ts = toISTISO(new Date());
  let logRow;
  if (kind === "wh") {
    const id = "WH-" + Date.now();
    logRow = await appendByHeaders(S.WHLOG, {
      "Log ID": id, "Timestamp": ts, "Item Name": name, "Mode": "add", "Qty": inp.qty, "Unit": inp.unit, "Qty (pcs)": inp.native,
      "Previous Stock": before["Current Stock"], "Resulting Stock": after["Current Stock"], "Entered By": p.enteredBy || "",
      "Rate": inp.rate, "Unit of rate": inp.rate !== "" ? (inp.rateUnit || after["Unit of rate"]) : "", "Expiry Date": inp.expiry,
      "Vendor": after.Vendor, "Status": "Active",
    }, WH_ALIAS);
    if (inp.rate !== "") logRateChange(name, before.Rate, inp.rate, inp.rateUnit, "Warehouse entry", p.enteredBy, id);
    cache.del("whlog");
  } else {
    const id = "MPO-" + Date.now();
    logRow = await appendByHeaders(S.PO, {
      "PO ID": id, "Timestamp": ts, "Item Name": name, "Category": item.Category || "", "Unit": inp.unit, "Qty Ordered": inp.qty,
      "Status": "Received (Manual)", "Requested By": p.enteredBy || "", "Notes": "Manual purchase entry", "Vendor": after.Vendor,
      "Rate": inp.rate, "Unit of rate": inp.rate !== "" ? (inp.rateUnit || after["Unit of rate"]) : "", "Expiry Date": inp.expiry, "Qty (pcs)": inp.native,
    }, PO_ALIAS);
    if (inp.rate !== "") logRateChange(name, before.Rate, inp.rate, inp.rateUnit, "Manual purchase", p.enteredBy, id);
    cache.del("po"); cache.del("mpo"); cache.del("po_batches");
  }
  DATA_VER++;
  return { itemName: name, newValue: after["Current Stock"], unit: after.Unit, row: logRow, product: after };
}

async function editStockEntry(kind, p, del) {
  const role = await requireRole(p, ["Supervisor", "Hero"], "Entry edit/delete");
  const row = Number(kind === "wh" ? (p.logRow || p.row) : (p.row || p.logRow));
  if (!row || row < 2) throw new Error("Invalid row");
  const sheet = kind === "wh" ? S.WHLOG : S.PO;
  const H = kind === "wh" ? WH_HDR : MP_HDR;
  const qtyKey = kind === "wh" ? "Qty" : "Qty Ordered";
  return withLock("entry:" + kind + ":" + row, async () => {
    const e = await readRowByHeaders(sheet, row, H, kind === "wh" ? WH_ALIAS : PO_ALIAS);
    if (String(e["Status"] || "").trim() === "Cancelled" || String(e["Entered By"] || "").trim() === "Cancelled") throw new Error("Ye entry pehle hi delete ho chuki hai.");
    if (kind === "mp" && String(e["PO ID"] || "").indexOf("MPO-") !== 0) throw new Error("Ye manual purchase entry nahi hai.");
    if (kind === "mp" && String(e["Source Demand"] || "").trim()) throw new Error("Ye purchase demand approve ke saath bani hai (Market se) — yahan edit/delete nahi ho sakti, warna Approved aur Purchase ka hisaab bigad jayega.");
    const t = parseIST(normalizeDateTime(e["Timestamp"]));
    if (role !== "Hero" && !isNaN(t) && Date.now() - t > ENTRY_EDIT_WINDOW_MS + GRACE_MS) throw new Error("1 ghanta ho gaya — entry lock ho chuki hai (sirf Hero badal sakta hai).");
    const item = await findProduct(e["Item Name"]);
    if (!item) throw new Error("Item Product Master mein nahi mila: " + e["Item Name"]);
    const oldNative = (e["Qty (pcs)"] !== undefined && e["Qty (pcs)"] !== "") ? num(e["Qty (pcs)"]) : toNative(item, num(e[qtyKey]), e["Unit"] || item.Unit);
    const name = item["Item Name (Standardized)"];
    const nowIso = toISTISO(new Date());
    if (del) {
      const { after } = await mutateProduct({ name }, (b, C) => stockDeltaCells(kind, b, C, -oldNative));
      await writeByHeaders(sheet, row, { "Status": "Cancelled", "Last Edited": nowIso }, kind === "wh" ? WH_ALIAS : PO_ALIAS);
      invalidate(kind === "wh" ? "whlog" : "mpo", "po", "po_batches");
      return { row, product: after };
    }
    const inp = readEntryInputs(Object.assign({}, p, { unit: p.unit || e["Unit"] || item.Unit }), item, role);
    const diff = round3(inp.native - oldNative);
    const { before, after } = await mutateProduct({ name }, (b, C) => Object.assign({}, diff ? stockDeltaCells(kind, b, C, diff) : {}, extraProductCells(b, C, inp)));
    const upd = { [qtyKey]: inp.qty, "Unit": inp.unit, "Qty (pcs)": inp.native, "Last Edited": nowIso, "Expiry Date": inp.expiry };
    if (inp.rate !== "") { upd["Rate"] = inp.rate; upd["Unit of rate"] = inp.rateUnit || after["Unit of rate"]; }
    if (kind === "wh") upd["Resulting Stock"] = after["Current Stock"];
    if (inp.vendor !== null) upd["Vendor"] = inp.vendor;
    await writeByHeaders(sheet, row, upd, kind === "wh" ? WH_ALIAS : PO_ALIAS);
    if (inp.rate !== "") logRateChange(name, before.Rate, inp.rate, inp.rateUnit, kind === "wh" ? "Warehouse entry edit" : "Purchase edit", p.enteredBy || "", e["Log ID"] || e["PO ID"] || "");
    invalidate(kind === "wh" ? "whlog" : "mpo", "po", "po_batches");
    return { row, product: after, diff };
  });
}

// =================== CYLINDER ===================
async function handleAddCylinderEntry(p) {
  const qty = Number(p.qty) || 0; if (qty <= 0) throw new Error("Invalid quantity");
  const price = Number(await getSetting("CylinderPrice", "2900")) || 2900;
  const total = qty * price;
  const photoUrl = await uploadPhotoToDrive(p.photoBase64, "cyl_" + Date.now(), "cyl");
  await appendRow(S.CYLINDER, ["CYL-" + Date.now(), toISTISO(new Date()), p.receivedBy || "", qty, price, total, photoUrl]);
  invalidate("cyl", "dash");
  return { qty, price, total, photoUrl };
}

// =================== PO HANDLERS ===================
async function handleAddPurchaseOrder(p) {
  const item = await findProduct(p.itemName);
  const qty = Number(p.qty) || 0; if (qty <= 0) throw new Error("Quantity 0 se zyada honi chahiye");
  // Unit sirf item ke apne unit (Unit / Base Unit) mein se hi — naya unit yahan se nahi ban sakta (sirf Hero item master se)
  const unit = item ? checkUnit(item, p.unit, "") : (p.unit || "");
  const id = "PO-" + Date.now();
  await appendByHeaders(S.PO, {
    "PO ID": id, "Timestamp": toISTISO(new Date()), "Item Name": item ? item["Item Name (Standardized)"] : p.itemName,
    "Category": p.category || (item && item.Category) || "", "Unit": unit, "Qty Ordered": qty,
    "Status": "Pending", "Requested By": p.requestedBy || "", "Notes": p.notes || "", "Vendor": (item && item.Vendor) || "",
    "Item Note": String(p.itemNote || "").trim().slice(0, 200),
  }, PO_ALIAS);
  invalidate("po", "po_batches");
  return { id };
}
// PO item par Add-on qty (auto qty ke upar extra) aur Note — Pending / Generated dono par chalta hai
async function handleUpdatePOItem(p) {
  const row = Number(p.row); if (!row || row < 2) throw new Error("Invalid row");
  const cur = await readRowByHeaders(S.PO, row, ["PO ID", "Item Name", "Status", "Unit"], PO_ALIAS);
  if (!cur["PO ID"]) throw new Error("PO row nahi mili");
  if (String(cur["PO ID"]).indexOf("MPO-") === 0) throw new Error("Manual purchase yahan edit nahi hota");
  const st = String(cur.Status || "").trim();
  if (st !== "Pending" && st !== "Generated") throw new Error((st || "Ye") + " PO item edit nahi ho sakta");
  const upd = {};
  if (p.addonQty !== undefined) {
    const q = Number(p.addonQty) || 0;
    if (q < 0) throw new Error("Add-on qty negative nahi ho sakti");
    let u = "";
    if (q > 0) {
      u = String(p.addonUnit || "").trim() || String(cur.Unit || "").trim();
      const item = await findProduct(cur["Item Name"]);
      if (item) u = checkUnit(item, u, "");
    }
    upd["Add-on Qty"] = q > 0 ? round3(q) : "";
    upd["Add-on Unit"] = u;
  }
  if (p.itemNote !== undefined) upd["Item Note"] = String(p.itemNote || "").trim().slice(0, 200);
  if (!Object.keys(upd).length) throw new Error("Kuch badla nahi");
  await writeByHeaders(S.PO, row, upd, PO_ALIAS);
  invalidate("po", "po_batches");
  return { row, addonQty: upd["Add-on Qty"] === undefined ? undefined : upd["Add-on Qty"], addonUnit: upd["Add-on Unit"], itemNote: upd["Item Note"] };
}
async function handleCancelPO(p) {
  const row = Number(p.row); if (!row || row < 2) throw new Error("Invalid row");
  await writeByHeaders(S.PO, row, { "Status": "Cancelled" }, PO_ALIAS);
  invalidate("po", "po_batches");
  return { row };
}
async function handleClearPOBatch(p) {
  const rows = await readRange(S.PO, "A1:ZZ", "FORMATTED_VALUE");
  const headers = rows[0].map(h => String(h).trim());
  const ci = {}; headers.forEach((h, i) => { ci[h] = i; });
  const cells = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if ((r[ci["Vendor"]] || "Unassigned") === p.vendor && (r[ci["Batch ID"]] || "Legacy") === p.batchId && r[ci["Status"]] === "Generated") cells.push({ row: i + 1, col: ci["Status"] + 1, value: "Cleared" });
  }
  await batchWrite(S.PO, cells);
  invalidate("po", "po_batches");
  return { cleared: cells.length };
}
async function handleGeneratePOBatch(p) {
  const rows = await readRange(S.PO, "A1:ZZ", "FORMATTED_VALUE");
  const headers = rows[0].map(h => String(h).trim());
  const ci = {}; headers.forEach((h, i) => { ci[h] = i; });
  const selected = Array.isArray(p.rows) ? p.rows.map(Number) : [];
  const cells = []; let remainingPending = 0;
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (String(r[ci["PO ID"]] || "").indexOf("MPO-") === 0) continue;
    if ((r[ci["Vendor"]] || "Unassigned") === p.vendor && (r[ci["Batch ID"]] || "Legacy") === p.batchId && r[ci["Status"]] === "Pending") {
      if (selected.length === 0 || selected.indexOf(i + 1) !== -1) cells.push({ row: i + 1, col: ci["Status"] + 1, value: "Generated" });
      else remainingPending++;
    }
  }
  await batchWrite(S.PO, cells);
  invalidate("po", "po_batches");
  return { itemCount: cells.length, remainingPending, pdfUrl: "" };
}
async function handleAutoTagVendors() {
  return withLock("products", async () => {
    const C = await getProdCols();
    cache.del("products");
    const products = await cached("products", readProducts);
    const cells = [];
    products.forEach(p => {
      if (String(p.Vendor || "").trim()) return;
      const m = matchVendorForItem(p["Item Name (Standardized)"]);
      if (m) cells.push({ row: p._row, col: C.VENDOR + 1, value: m });
    });
    await batchWrite(S.PRODUCTS, cells);
    invalidate("products", "vendors");
    return { tagged: cells.length, total: products.length };
  });
}

// =================== STAFF ===================
async function handleAddStaff(p) {
  const staff = await cached("staff", readStaff);
  const userId = p.userId || (String(p.name).replace(/\s+/g, "") + "-" + String(staff.length + 1).padStart(3, "0"));
  await appendRow(S.STAFF, [p.name, p.designation, p.shift, userId, p.permission, p.password || "123"]);
  invalidate("staff", "dash");
  return { userId };
}
async function handleUpdateStaff(p) {
  const row = Number(p.row); if (!row || row < 2) throw new Error("Invalid row");
  await batchWrite(S.STAFF, [
    { row, col: 1, value: p.name }, { row, col: 2, value: p.designation }, { row, col: 3, value: p.shift },
    { row, col: 4, value: p.userId }, { row, col: 5, value: p.permission }, { row, col: 6, value: p.password },
  ]);
  invalidate("staff", "dash");
  return { row };
}
async function handleDeleteStaff(p) {
  const row = Number(p.row); if (!row || row < 2) throw new Error("Invalid row");
  try {
    const m = await sheetMeta();
    const sheetId = m[S.STAFF] && m[S.STAFF].sheetId;
    if (sheetId !== undefined) {
      await sheets.spreadsheets.batchUpdate({
        spreadsheetId: SHEET_ID,
        requestBody: { requests: [{ deleteDimension: { range: { sheetId, dimension: "ROWS", startIndex: row - 1, endIndex: row } } }] },
      });
    }
  } catch (e) { console.error("Delete staff:", e.message); }
  invalidate("staff", "dash");
  return { deleted: row };
}

// =================== 🆕 HERO — ITEM CREATE / UPDATE (Product & Stock Master ka har column) ===================
async function copyStockFormulas(rowNum, C) {
  try {
    if (rowNum < 3) return;
    const src = rowNum - 1;
    const lo = Math.min(C.CURCARTON, C.CURPCS), hi = Math.max(C.CURCARTON, C.CURPCS);
    const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: `'${S.PRODUCTS}'!${colLetter(lo + 1)}${src}:${colLetter(hi + 1)}${src}`, valueRenderOption: "FORMULA" });
    const v = (res.data.values || [])[0] || [];
    if (!v.some(x => typeof x === "string" && x.trim().startsWith("="))) return; // ARRAYFORMULA ya value — copy ki zaroorat nahi
    const m = await sheetMeta();
    const sid = m[S.PRODUCTS].sheetId;
    await sheets.spreadsheets.batchUpdate({ spreadsheetId: SHEET_ID, requestBody: { requests: [{ copyPaste: {
      source: { sheetId: sid, startRowIndex: src - 1, endRowIndex: src, startColumnIndex: lo, endColumnIndex: hi + 1 },
      destination: { sheetId: sid, startRowIndex: rowNum - 1, endRowIndex: rowNum, startColumnIndex: lo, endColumnIndex: hi + 1 },
      pasteType: "PASTE_FORMULA" } }] } });
  } catch (e) { console.error("Formula copy:", e.message); }
}
function heroVals(f, unit) {
  return {
    CAT: String(f.category || "").trim(), PACK: f.packaging === undefined ? undefined : String(f.packaging).trim(),
    OPENFULL: f.openFull === undefined ? undefined : num(f.openFull), OPENLOOSE: f.openLoose === undefined ? undefined : num(f.openLoose),
    DEMAND: f.demand === undefined ? undefined : num(f.demand), APPROVED: f.approved === undefined ? undefined : num(f.approved),
    PURCHASE: f.purchase === undefined ? undefined : num(f.purchase),
    DEMANDUNIT: unit, APPROVEDUNIT: unit, PURCHASEUNIT: unit, UNIT: unit,
    MIN: f.min === undefined ? undefined : (String(f.min).trim() === "" ? "" : num(f.min)),
    MAX: f.max === undefined ? undefined : (String(f.max).trim() === "" ? "" : num(f.max)),
    VENDOR: f.vendor === undefined ? undefined : String(f.vendor).trim(),
    RATE: f.rate === undefined ? undefined : money(f.rate),
    RATEUNIT: f.rateUnit === undefined ? undefined : (String(f.rateUnit).trim() || unit),
    EXPIRY: f.expiry === undefined ? undefined : (f.expiry ? (normalizeDate(f.expiry) || String(f.expiry)) : ""),
    BASEUNIT: f.baseUnit === undefined ? undefined : (String(f.baseUnit).trim() || unit),
    SUQ: f.suq === undefined ? undefined : (num(f.suq) || 1),
    STOCKTYPE: f.stockType === undefined ? undefined : (isDaily(f.stockType) ? "Daily Market" : "Stocked"),
    EXTRAUNITS: f.extraUnits === undefined ? undefined : formatExtraUnits(parseExtraUnits(f.extraUnits)),
  };
}
async function heroCreateProduct(f, by) {
  const out = await withLock("products", async () => {
    const C = await getProdCols();
    cache.del("products");
    const list = await cached("products", readProducts);
    if (list.find(x => normH(x["Item Name (Standardized)"]) === normH(f.name))) throw new Error("Ye item pehle se hai: " + f.name);
    const unit = f.unit;
    const vals = heroVals(Object.assign({ openFull: 0, openLoose: 0, demand: 0, approved: 0, purchase: 0, baseUnit: unit, suq: 1, stockType: "Stocked", rateUnit: unit }, f), unit);
    const maxIdx = Math.max(...Object.values(C).filter(v => typeof v === "number"));
    const arr = new Array(maxIdx + 1).fill("");
    arr[C.SNO] = "=ROW()-1"; // sheet jaisa hi S no formula
    arr[C.NAME] = f.name;
    Object.keys(vals).forEach(k => { if (vals[k] !== undefined && C[k] !== undefined) arr[C[k]] = vals[k]; });
    arr[C.CURCARTON] = null; arr[C.CURPCS] = null; // formula columns — chhod do
    const rowNum = await appendRow(S.PRODUCTS, arr);
    await copyStockFormulas(rowNum, C);
    cache.del("products"); DATA_VER++; cache.del("dash"); cache.del("vendors");
    const fresh = (await cached("products", readProducts)).find(x => x._row === rowNum) || null;
    return { fresh, rate: vals.RATE, rateUnit: vals.RATEUNIT };
  });
  if (out.rate !== "" && out.rate !== undefined) logRateChange(f.name, "", out.rate, out.rateUnit, "Hero: naya item", by, "");
  return out.fresh || await findProduct(f.name);
}


// 🆕 Extra Units ki safety: jo unit kisi demand / entry mein use ho chuka hai uska hisaab badalna ya hatana mana —
// warna purani demand ka edit/delete/report naye hisaab se convert hoke stock galat kar dega.
async function unitUsage(itemName, unit) {
  const n = normH(itemName), u = normH(unit), hits = [];
  const dem = await cached("demands", readDemands).catch(() => []);
  const d = dem.filter(x => normH(x["Item Name"]) === n && normH(x.Unit) === u);
  if (d.length) hits.push(d.length + " demand");
  const wh = await cached("whlog", readWarehouseEntries).catch(() => []);
  const w = wh.filter(x => normH(x["Item Name"]) === n && normH(x.Unit) === u);
  if (w.length) hits.push(w.length + " stock entry");
  const po = await cached("po", readPO).catch(() => []);
  const pp = po.filter(x => normH(x["Item Name"]) === n && (normH(x.Unit) === u || normH(x["Add-on Unit"]) === u));
  if (pp.length) hits.push(pp.length + " PO/purchase");
  return hits;
}
async function guardExtraUnitChange(cur, f) {
  const oldX = parseExtraUnits(cur["Extra Units"]);
  const unitChanged = f.unit && normH(f.unit) !== normH(cur.Unit);
  if (f.extraUnits === undefined) {
    if (unitChanged && oldX.length) throw new Error(`Unit "${cur.Unit}" → "${f.unit}" badal rahe ho, par Extra Units (${formatExtraUnits(oldX)}) purane Unit ke hisaab se hain — unhe bhi naye Unit ke hisaab se sahi karo.`);
    return;
  }
  const newX = parseExtraUnits(f.extraUnits);
  if (unitChanged && oldX.length && formatExtraUnits(oldX) === formatExtraUnits(newX)) throw new Error(`Unit "${cur.Unit}" → "${f.unit}" badal rahe ho — Extra Units (${formatExtraUnits(oldX)}) ka hisaab bhi naye Unit ke hisaab se badlo (1 box = kitne ${f.unit}).`);
  // naye extra unit ka naam item ke Unit / Base Unit / kg-gm jaisa na ho
  const baseUnits = [f.unit || cur.Unit, f.baseUnit || cur["Base Unit"]].filter(Boolean);
  for (const x of newX) {
    if (baseUnits.some(b => normH(b) === normH(x.unit))) throw new Error(`"${x.unit}" pehle se Unit / Base Unit hai — Extra Units mein mat likho.`);
    if (stdOf(x.unit) && baseUnits.some(b => stdOf(b) && stdOf(b)[0] === stdOf(x.unit)[0])) throw new Error(`"${x.unit}" apne aap convert hota hai (kg↔gm, ltr↔ml) — Extra Units mein mat likho.`);
  }
  // purana unit hataya ya hisaab badla — use hua ho to mana
  for (const o of oldX) {
    const nx = newX.find(x => normH(x.unit) === normH(o.unit));
    if (nx && nx.factor === o.factor && !unitChanged) continue;
    const used = await unitUsage(cur["Item Name (Standardized)"], o.unit);
    if (used.length) throw new Error(`"${o.unit}" (1 = ${o.factor} ${cur.Unit}) ${used.join(", ")} mein use ho chuka hai — iska hisaab badla ya hataya to purani entries ka stock galat ho jayega. Naya hisaab chahiye to naye naam se unit banao (jaise "${o.unit} bada").`);
  }
}

// 🆕 "Extra Units" column Product sheet mein na ho to header ke end mein bana do
async function ensureExtraUnitsCol() {
  let C = await getProdCols();
  if (C.EXTRAUNITS !== undefined) return C;
  await withLock("products", async () => {
    const hdr = ((await readRange(S.PRODUCTS, "1:1", "FORMATTED_VALUE"))[0] || []);
    if (hdr.some(h => normH(h).startsWith("extra unit"))) return;
    await ensureCols(S.PRODUCTS, hdr.length + 1);
    await batchWrite(S.PRODUCTS, [{ row: 1, col: hdr.length + 1, value: "Extra Units" }]);
  });
  PCOL = null; cache.del("products");
  return getProdCols();
}
// Hero: kisi item ka naya unit (1 X = n Unit) — demand / purchase / approve sab dropdown mein dikhega
async function handleHeroAddUnit(p) {
  await requireRole(p, ["Hero"], "Naya unit banana");
  const unit = String(p.unit || "").replace(/[=,;:]/g, " ").replace(/\s+/g, " ").trim().slice(0, 30);
  const factor = round3(num(p.factor));
  if (!unit) throw new Error("Unit ka naam likho");
  if (!(factor > 0)) throw new Error("1 " + unit + " = kitne? — 0 se zyada number daalo");
  await ensureExtraUnitsCol();
  const item = p.row ? null : await findProduct(p.itemName);
  if (!p.row && !item) throw new Error("Item nahi mila: " + p.itemName);
  const { after } = await mutateProduct(p.row ? { row: Number(p.row) } : { name: item["Item Name (Standardized)"] }, (b, C) => {
    if (allowedUnits(b).some(u => normH(u) === normH(unit)) || stdOf(unit) && allowedUnits(b).some(u => stdOf(u) && stdOf(u)[0] === stdOf(unit)[0])) throw new Error(`"${unit}" is item mein pehle se hai (ya apne aap convert hota hai).`);
    const list = parseExtraUnits(b["Extra Units"]); list.push({ unit, factor });
    return { [C.EXTRAUNITS]: formatExtraUnits(list) };
  });
  return { product: after, unit, factor };
}
async function handleHeroSaveProduct(p) {
  await requireRole(p, ["Hero"], "Item create/update");
  const st = await staffOf(p);
  const by = st ? st.Name : "Hero";
  const f = p.fields || {};
  if (f.extraUnits !== undefined && String(f.extraUnits).trim() !== "") await ensureExtraUnitsCol();
  const name = String(f.name || "").trim(), category = String(f.category || "").trim(), unit = String(f.unit || "").trim();
  if (!name) throw new Error("Item ka naam likho");
  if (!category || !unit) throw new Error("Category aur Unit dono zaroori hain");
  if (f.suq !== undefined && !(num(f.suq) > 0)) throw new Error("1 Base Unit = qty 0 se zyada honi chahiye");
  const ff = Object.assign({}, f, { name, category, unit });
  if (!p.row) return { product: await heroCreateProduct(ff, by), created: true };

  const list = await cached("products", readProducts);
  const clash = list.find(x => normH(x["Item Name (Standardized)"]) === normH(name) && x._row !== Number(p.row));
  if (clash) throw new Error("Is naam ka item pehle se hai (row " + clash._row + ")");
  const cur = list.find(x => x._row === Number(p.row));
  if (cur) await guardExtraUnitChange(cur, ff);
  const res = await mutateProduct({ row: Number(p.row) }, (b, C) => {
    if (p.originalName && normH(b["Item Name (Standardized)"]) !== normH(p.originalName)) throw new Error("Sheet mein ye row badal gayi hai — page refresh karke dobara try karo.");
    const ch = { [C.NAME]: name };
    const vals = heroVals(ff, unit);
    Object.keys(vals).forEach(k => { if (vals[k] !== undefined && C[k] !== undefined) ch[C[k]] = vals[k]; });
    return ch;
  });
  const newRate = money(f.rate);
  if (f.rate !== undefined && newRate !== "" && String(res.before.Rate) !== String(newRate)) logRateChange(name, res.before.Rate, newRate, res.after["Unit of rate"], "Hero update", by, "");
  cache.del("vendors");
  return { product: res.after };
}
async function handleAddProduct(p) {
  // purana action — ab sirf Hero
  return handleHeroSaveProduct(Object.assign({}, p, { row: null, fields: {
    name: p.name, category: p.category, unit: p.unit, packaging: p.packaging, min: p.minStock, max: p.maxStock,
    baseUnit: p.baseUnit, suq: p.stockUnitQty, stockType: p.stockType,
  } }));
}
async function handleAddVendor(p) {
  const name = String(p.name || "").trim(); if (!name) throw new Error("Vendor name khali hai");
  const extra = await getSetting("ExtraVendors", "");
  let list = []; if (extra) { try { list = JSON.parse(extra); } catch (e) {} }
  if (!list.some(v => String(v).toLowerCase() === name.toLowerCase())) { list.push(name); await setSetting("ExtraVendors", JSON.stringify(list)); }
  invalidate("vendors");
  return { name, added: true };
}
async function handleSetProductVendor(p) {
  const { after } = await mutateProduct({ name: p.itemName }, (b, C) => ({ [C.VENDOR]: String(p.vendor || "").trim() }));
  return { itemName: p.itemName, vendor: p.vendor, product: after };
}

// =================== PO BATCHES ===================
async function readPOBatches() {
  const pos = (await cached("po", readPO)).filter(po => po.Status !== "Cancelled" && String(po["PO ID"] || "").indexOf("MPO-") !== 0 && String(po.Status || "").indexOf("Received") !== 0);
  const batches = {};
  pos.forEach(po => {
    const vendor = po.Vendor || "Unassigned"; const batchId = po["Batch ID"] || "Legacy";
    const key = vendor + "|" + batchId;
    if (!batches[key]) batches[key] = { vendor, batchId, items: [], pdfUrl: "" };
    batches[key].items.push({ row: po._row, name: po["Item Name"], unit: po.Unit, qty: po["Qty Ordered"], autoQty: po["Auto Qty"] === undefined ? "" : po["Auto Qty"], addonQty: po["Add-on Qty"] === undefined ? "" : po["Add-on Qty"], addonUnit: po["Add-on Unit"] || "", note: po["Item Note"] || "", status: po.Status, timestamp: po.Timestamp });
    if (po["PDF URL"]) batches[key].pdfUrl = po["PDF URL"];
  });
  const list = Object.values(batches).filter(b => b.items.length);
  list.forEach(b => {
    if (b.items.every(i => i.status === "Cleared")) b.status = "Cleared";
    else if (b.items.some(i => i.status === "Generated")) b.status = "Generated";
    else b.status = "Pending";
  });
  const order = { Pending: 0, Generated: 1, Cleared: 2 };
  return list.sort((a, b) => (order[a.status] - order[b.status]));
}

// =================== 🆕 MESSAGES (Admin → Staff, staff ko reply karna zaroori) ===================
// "Messages" sheet apne aap banti hai: har recipient ki ek row.
const MSG_HDR = ["Msg ID", "Timestamp", "From", "From ID", "To ID", "To Name", "Message", "Status", "Reply", "Replied At", "Seen At"];
const MSG_SENDERS = ["Admin", "Hero", "SuperAdmin"];
const MSG_VIEWERS = MSG_SENDERS.concat(["Viewer"]);   // Viewer sab messages dekh sakta hai, bhej nahi sakta
async function appendRows(sheetName, rows) {
  if (!rows.length) return;
  await sheets.spreadsheets.values.append({
    spreadsheetId: SHEET_ID, range: `'${sheetName}'!A1`, valueInputOption: "RAW", insertDataOption: "INSERT_ROWS",
    requestBody: { values: rows },
  });
}
async function readMessages() {
  const m = await sheetMeta();
  if (!m[S.MSG]) return [];
  const objs = rowsToObjects(await readRange(S.MSG, "A1:K", "FORMATTED_VALUE"));
  objs.forEach(o => { o.Timestamp = normalizeDateTime(o.Timestamp); o["Replied At"] = normalizeDateTime(o["Replied At"]); o["Seen At"] = normalizeDateTime(o["Seen At"]); o.Status = o.Status || "Pending"; });
  return objs.filter(o => o["Msg ID"]).reverse();
}
async function handleSendMessage(p) {
  await requireRole(p, MSG_SENDERS, "Message bhejna");
  const me = await staffOf(p);
  const text = String(p.message || "").trim().slice(0, 1000);
  if (!text) throw new Error("Message khali hai");
  const staff = await cached("staff", readStaff);
  let to = Array.isArray(p.to) ? p.to.map(x => String(x).toLowerCase().trim()) : [];
  const list = staff.filter(s => String(s.User || "").trim() && String(s.Permission || "").trim() !== "Viewer" && String(s.User).toLowerCase().trim() !== String(me.User).toLowerCase().trim() && (p.toAll || to.includes(String(s.User).toLowerCase().trim())));
  if (!list.length) throw new Error("Kam se kam ek staff chuno");
  await ensureSheet(S.MSG, MSG_HDR);
  const ts = toISTISO(new Date());
  const base = "MSG-" + Date.now();
  await appendRows(S.MSG, list.map((s, i) => [base + "-" + i, ts, me.Name, me.User, s.User, s.Name, text, "Pending", "", "", ""]));
  invalidate("messages");
  return { sent: list.length, to: list.map(s => s.Name) };
}
async function handleGetMessages(p) {
  const role = await roleOf(p);
  const all = await cached("messages", readMessages);
  if (MSG_VIEWERS.includes(role) && !p.mine) return all.slice(0, 1000);
  const uid = String(p._uid || p.userId || "").toLowerCase().trim();
  if (!uid) return [];
  return all.filter(m => String(m["To ID"] || "").toLowerCase().trim() === uid).slice(0, 200);
}
async function msgRowFor(p) {
  const row = Number(p.row); if (!row || row < 2) throw new Error("Invalid message");
  const r = (await readRange(S.MSG, `A${row}:K${row}`, "FORMATTED_VALUE"))[0] || [];
  const uid = String(p._uid || "").toLowerCase().trim();
  if (!uid || String(r[4] || "").toLowerCase().trim() !== uid) throw new Error("Ye message aapke liye nahi hai");
  return { row, r };
}
async function handleReplyMessage(p) {
  const reply = String(p.reply || "").trim().slice(0, 1000);
  if (!reply) throw new Error("Reply likho");
  const { row, r } = await msgRowFor(p);
  const now = toISTISO(new Date());
  await batchWrite(S.MSG, [{ row, col: 8, value: "Replied" }, { row, col: 9, value: reply }, { row, col: 10, value: now }].concat(r[10] ? [] : [{ row, col: 11, value: now }]));
  invalidate("messages");
  return { row, reply, repliedAt: now };
}
async function handleMarkMessageSeen(p) {
  const { row, r } = await msgRowFor(p);
  if (!r[10]) { await batchWrite(S.MSG, [{ row, col: 11, value: toISTISO(new Date()) }]); cache.del("messages"); }
  return { row };
}

// =================== 🆕 COMPLAINTS (Staff → Admin/Hero). Staff sirf apne dekh sakta hai ===================
const COMPLAINT_HDR = ["Ticket ID", "Timestamp", "From", "From ID", "Role", "Type", "Message", "Status", "Admin Reply", "Resolved By", "Resolved At"];
const COMPLAINT_VIEWERS = ["Admin", "Hero"];
const COMPLAINT_TYPES = ["Shikayat", "Request", "Sujhav", "Maal / Stock", "Attendance", "Aur kuch"];
async function readComplaints() {
  const m = await sheetMeta();
  if (!m[S.COMPLAINT]) return [];
  const objs = rowsToObjects(await readRange(S.COMPLAINT, "A1:K", "FORMATTED_VALUE"));
  objs.forEach(o => { o.Timestamp = normalizeDateTime(o.Timestamp); o["Resolved At"] = normalizeDateTime(o["Resolved At"]); o.Status = o.Status || "Open"; });
  return objs.filter(o => o["Ticket ID"]).reverse();
}
async function handleSendComplaint(p) {
  const me = await staffOf(p);
  if (!me) throw new Error("Pehle login karo");
  const text = String(p.message || "").trim().slice(0, 1500);
  if (!text) throw new Error("Message likho");
  const type = COMPLAINT_TYPES.includes(p.type) ? p.type : "Aur kuch";
  await ensureSheet(S.COMPLAINT, COMPLAINT_HDR);
  const id = "TKT-" + Date.now();
  const row = await appendRow(S.COMPLAINT, [id, toISTISO(new Date()), me.Name, me.User, me.Permission, type, text, "Open", "", "", ""]);
  invalidate("complaints");
  return { id, row };
}
async function handleGetComplaints(p) {
  const role = await roleOf(p);
  const all = await cached("complaints", readComplaints);
  if (COMPLAINT_VIEWERS.includes(role) || role === "Viewer") return all.slice(0, 1500);
  const uid = String(p._uid || "").toLowerCase().trim();
  if (!uid) return [];
  // dusre staff ke messages kabhi nahi
  return all.filter(c => String(c["From ID"] || "").toLowerCase().trim() === uid).slice(0, 300);
}
async function handleUpdateComplaint(p) {
  await requireRole(p, COMPLAINT_VIEWERS, "Complaint resolve");
  const me = await staffOf(p);
  const row = Number(p.row); if (!row || row < 2) throw new Error("Invalid complaint");
  const r = (await readRange(S.COMPLAINT, `A${row}:K${row}`, "FORMATTED_VALUE"))[0] || [];
  if (!r[0]) throw new Error("Complaint nahi mili");
  const reply = String(p.reply === undefined ? "" : p.reply).trim().slice(0, 1500);
  const now = toISTISO(new Date());
  const cells = [];
  if (reply) cells.push({ row, col: 9, value: reply });
  if (p.status === "Resolved") cells.push({ row, col: 8, value: "Resolved" }, { row, col: 10, value: me.Name }, { row, col: 11, value: now });
  else if (p.status === "Open") cells.push({ row, col: 8, value: "Open" }, { row, col: 10, value: "" }, { row, col: 11, value: "" });
  if (!cells.length) throw new Error("Kuch badla nahi");
  await batchWrite(S.COMPLAINT, cells);
  invalidate("complaints");
  return { row, status: p.status || r[7], reply };
}


// =================== 🆕 EXPENSE REQUESTS (Supervisor → Admin/Hero → paise → receipt) ===================
// Flow: Pending (Supervisor ne maanga) → Approved (green) / Rejected → Paid (Admin ne paise bheje, receipt baaki)
//       → Completed (Supervisor ne receipt daali). Admin receipt galat lage to "Receipt dobara maango" → wapas Paid.
// "Expenses" sheet apne aap banti hai. Photos Google Drive mein (attendance wale Apps Script se).
const EXP_HDR = ["Exp ID", "Timestamp", "Requested By", "Requester ID", "Role", "Category", "Title", "Details", "Amount", "Proof URL",
  "Status", "Approved Amount", "Admin Note", "Approved By", "Approved At",
  "Paid Amount", "Payment Mode", "Payment Ref", "Payment Proof URL", "Paid By", "Paid At",
  "Actual Spent", "Receipt URL", "Receipt Note", "Receipt At", "Last Updated"];
const EXP_REQUESTERS = ["Supervisor"];
const EXP_APPROVERS = ["Admin", "Hero"];
const EXP_VIEW_ALL = ["Admin", "Hero", "Viewer"];
const EXP_CATEGORIES = ["Machine Repair", "Gas / Fuel", "Bijli / Plumber", "Saaman / Bartan", "Transport", "Safai", "Aur kuch"];
const EXP_MODES = ["UPI", "Bank Transfer", "Cash", "Other"];
function sheetTxt(v) { const t = String(v === undefined || v === null ? "" : v); return /^[=+\-@]/.test(t) ? "'" + t : t; }   // "=..." formula na bane
async function readExpenses() {
  const m = await sheetMeta();
  if (!m[S.EXPENSE]) return [];
  const objs = rowsToObjects(await readRange(S.EXPENSE, "A1:ZZ", "FORMATTED_VALUE"));
  objs.forEach(o => {
    ["Timestamp", "Approved At", "Paid At", "Receipt At", "Last Updated"].forEach(k => { o[k] = normalizeDateTime(o[k]); });
    ["Amount", "Approved Amount", "Paid Amount", "Actual Spent"].forEach(k => { o[k] = money(o[k]); });
    o.Status = o.Status || "Pending";
  });
  return objs.filter(o => o["Exp ID"]).reverse();
}
// 1-3 photos (base64) → Drive URLs (newline se jude). Koi bhi fail hui to error — adhoora proof save nahi hota.
async function uploadExpensePhotos(list, uid, tag) {
  const arr = (Array.isArray(list) ? list : (list ? [list] : [])).filter(x => typeof x === "string" && x.length > 50).slice(0, 3);
  const urls = [];
  for (let i = 0; i < arr.length; i++) {
    const u = await uploadPhotoToDrive(arr[i], uid, tag + "_" + (i + 1));
    if (!u) throw new Error("Photo upload nahi hui (" + (i + 1) + "/" + arr.length + ") — internet check karke dobara try karo.");
    urls.push(u);
  }
  return urls;
}
async function expRow(row, expId) {
  row = Number(row); if (!row || row < 2) throw new Error("Invalid expense");
  const r = await readRowByHeaders(S.EXPENSE, row, EXP_HDR);
  if (!r["Exp ID"]) throw new Error("Expense nahi mila — page refresh karo");
  if (expId && String(r["Exp ID"]) !== String(expId)) throw new Error("Sheet badal gayi hai — page refresh karke dobara try karo.");
  r.Status = String(r.Status || "Pending").trim();
  return r;
}
async function handleGetExpenses(p) {
  const me = await staffOf(p);
  if (!me) throw new Error("Login karo");
  const role = String(me.Permission || "").trim();
  const all = await cached("expenses", readExpenses);
  if (EXP_VIEW_ALL.includes(role)) return all.slice(0, 1500);
  const uid = String(me.User || "").toLowerCase().trim();
  return all.filter(e => String(e["Requester ID"] || "").toLowerCase().trim() === uid).slice(0, 300);
}
async function handleAddExpense(p) {
  const role = await requireRole(p, EXP_REQUESTERS, "Expense request");
  const me = await staffOf(p);
  const title = String(p.title || "").replace(/\s+/g, " ").trim().slice(0, 120);
  const details = String(p.details || "").trim().slice(0, 2000);
  const amount = round2(num(p.amount));
  const category = EXP_CATEGORIES.includes(p.category) ? p.category : "Aur kuch";
  if (!title) throw new Error("Kharcha kis cheez ka hai — short title likho");
  if (!details) throw new Error("Poori detail likho (kya hua, kahan, kyun)");
  if (!(amount > 0)) throw new Error("Amount 0 se zyada daalo");
  if (amount > 1000000) throw new Error("Amount bahut bada hai — check karo");
  const photos = Array.isArray(p.photos) ? p.photos : [];
  if (!photos.length) throw new Error("Proof ki photo zaroori hai (bill / estimate / kharab machine ki photo)");
  const urls = await uploadExpensePhotos(photos, me.User, "exp");
  await ensureSheet(S.EXPENSE, EXP_HDR);
  const now = toISTISO(new Date());
  const id = "EXP-" + Date.now() + "-" + Math.floor(Math.random() * 90 + 10);
  const row = await appendByHeaders(S.EXPENSE, {
    "Exp ID": id, "Timestamp": now, "Requested By": me.Name || me.User, "Requester ID": me.User, "Role": role,
    "Category": category, "Title": sheetTxt(title), "Details": sheetTxt(details), "Amount": amount, "Proof URL": urls.join("\n"),
    "Status": "Pending", "Last Updated": now,
  });
  invalidate("expenses");
  return { id, row, amount };
}
// Admin/Hero: approve (amount badal sakte hain) ya reject (wajah zaroori)
async function handleDecideExpense(p) {
  await requireRole(p, EXP_APPROVERS, "Expense approve/reject");
  const me = await staffOf(p);
  const decision = p.decision === "Rejected" ? "Rejected" : "Approved";
  return withLock("expense:" + Number(p.row), async () => {
    const r = await expRow(p.row, p.expId);
    if (r.Status !== "Pending") throw new Error("Ye request pehle hi " + r.Status + " ho chuki hai.");
    const note = String(p.note || "").trim().slice(0, 500);
    const now = toISTISO(new Date());
    const upd = { "Status": decision, "Admin Note": sheetTxt(note), "Approved By": me.Name, "Approved At": now, "Last Updated": now };
    if (decision === "Rejected") {
      if (!note) throw new Error("Reject ki wajah likho (Supervisor ko dikhegi)");
    } else {
      const amt = (p.approvedAmount === undefined || String(p.approvedAmount).trim() === "") ? num(r.Amount) : round2(num(p.approvedAmount));
      if (!(amt > 0)) throw new Error("Approve amount 0 se zyada daalo");
      upd["Approved Amount"] = amt;
    }
    await writeByHeaders(S.EXPENSE, Number(p.row), upd);
    invalidate("expenses");
    return { row: Number(p.row), status: decision };
  });
}
// Admin/Hero: paise bhej diye (UPI/Bank/Cash + UTR + screenshot optional) → ab Supervisor ki receipt baaki
async function handleMarkExpensePaid(p) {
  await requireRole(p, EXP_APPROVERS, "Payment mark");
  const me = await staffOf(p);
  return withLock("expense:" + Number(p.row), async () => {
    const r = await expRow(p.row, p.expId);
    if (r.Status !== "Approved") throw new Error(r.Status === "Pending" ? "Pehle approve karo." : "Ye request " + r.Status + " hai — payment mark nahi ho sakta.");
    const amt = (p.paidAmount === undefined || String(p.paidAmount).trim() === "") ? num(r["Approved Amount"] || r.Amount) : round2(num(p.paidAmount));
    if (!(amt > 0)) throw new Error("Bheja gaya amount 0 se zyada daalo");
    const mode = EXP_MODES.includes(p.mode) ? p.mode : "UPI";
    const ref = String(p.ref || "").trim().slice(0, 80);
    const urls = await uploadExpensePhotos(p.photos, me.User, "exppay");
    const now = toISTISO(new Date());
    await writeByHeaders(S.EXPENSE, Number(p.row), {
      "Status": "Paid", "Paid Amount": amt, "Payment Mode": mode, "Payment Ref": sheetTxt(ref), "Payment Proof URL": urls.join("\n"),
      "Paid By": me.Name, "Paid At": now, "Last Updated": now,
    });
    invalidate("expenses");
    return { row: Number(p.row), status: "Paid", paidAmount: amt };
  });
}
// Supervisor: paise milne ke baad asli bill / receipt upload → Completed
async function handleUploadExpenseReceipt(p) {
  await requireRole(p, EXP_REQUESTERS, "Receipt upload");
  const me = await staffOf(p);
  return withLock("expense:" + Number(p.row), async () => {
    const r = await expRow(p.row, p.expId);
    if (String(r["Requester ID"] || "").toLowerCase().trim() !== String(me.User).toLowerCase().trim()) throw new Error("Ye aapki request nahi hai.");
    if (r.Status !== "Paid") throw new Error(r.Status === "Completed" ? "Receipt pehle hi lag chuki hai." : "Abhi paise nahi bheje gaye — receipt baad mein lagao.");
    const photos = Array.isArray(p.photos) ? p.photos : [];
    if (!photos.length) throw new Error("Receipt / bill ki photo zaroori hai");
    const actual = String(p.actualSpent === undefined ? "" : p.actualSpent).trim() === "" ? "" : round2(num(p.actualSpent));
    if (actual !== "" && !(actual >= 0)) throw new Error("Asal kharcha sahi daalo");
    const urls = await uploadExpensePhotos(photos, me.User, "exprcpt");
    const now = toISTISO(new Date());
    await writeByHeaders(S.EXPENSE, Number(p.row), {
      "Status": "Completed", "Actual Spent": actual, "Receipt URL": urls.join("\n"),
      "Receipt Note": sheetTxt(String(p.note || "").trim().slice(0, 500)), "Receipt At": now, "Last Updated": now,
    });
    invalidate("expenses");
    return { row: Number(p.row), status: "Completed" };
  });
}
// Admin/Hero: receipt sahi nahi / dhundhli → wapas "Paid" (receipt baaki), wajah Admin Note mein
async function handleReopenExpenseReceipt(p) {
  await requireRole(p, EXP_APPROVERS, "Receipt wapas maangna");
  const me = await staffOf(p);
  return withLock("expense:" + Number(p.row), async () => {
    const r = await expRow(p.row, p.expId);
    if (r.Status !== "Completed") throw new Error("Sirf Completed request ki receipt dobara maangi ja sakti hai.");
    const note = String(p.note || "").trim().slice(0, 300);
    if (!note) throw new Error("Wajah likho (jaise: bill saaf nahi dikh raha)");
    const now = toISTISO(new Date());
    const prev = String(r["Admin Note"] || "").trim();
    await writeByHeaders(S.EXPENSE, Number(p.row), {
      "Status": "Paid", "Admin Note": sheetTxt(prev ? prev + "\n" : "") + "🔁 Receipt dobara (" + me.Name + "): " + note, "Last Updated": now,
    });
    invalidate("expenses");
    return { row: Number(p.row), status: "Paid" };
  });
}


// =================== 🆕 ATTENDANCE CORRECTION (Cashier request → Hero approve → IN/OUT update) ===================
// Cashier kisi bhi staff ki kisi bhi din (aaj ya pichhla) ki galat IN/OUT time ki request daalta hai.
// Hero approve kare to wahi time Attendance sheet mein likh jata hai (editAttendancePunch wala hi raasta —
// status Late/On Time dobara nikalta hai, report mein "✏️ modified" dikhta hai). Purana time + purani photo
// "Attendance Corrections" sheet mein hamesha ke liye record rehti hai.
const ATTFIX_HDR = ["Req ID", "Timestamp", "Requested By", "Requester ID", "Staff ID", "Staff Name", "Date", "Fix",
  "Old IN", "Old OUT", "New IN", "New OUT", "Old IN Photo", "Old OUT Photo", "Reason", "Status", "Hero Note", "Decided By", "Decided At"];
const ATTFIX_VIEW_ALL = ["Hero", "Viewer", "Admin", "SuperAdmin"];
const ATTFIX_NO_ATT = ["Admin", "SuperAdmin", "Hero", "Viewer"];   // inki attendance nahi lagti
function unq(v) { return String(v === undefined || v === null ? "" : v).trim().replace(/^'/, ""); }   // aage ka ' hatao
function hhmm(v) { const m = unq(v).match(/^(\d{1,2}):(\d{2})$/); if (!m) return ""; const h = +m[1], mi = +m[2]; return (h < 24 && mi < 60) ? pad2(h) + ":" + pad2(mi) : ""; }
function txtCell(v) { return v === "" || v === undefined || v === null ? "" : "'" + String(v); }   // sheet time/date na samjhe
function timeOf(iso) { const m = String(iso || "").match(/T(\d{2}:\d{2})/); return m ? m[1] : ""; }
async function readAttFix() {
  const m = await sheetMeta();
  if (!m[S.ATTFIX]) return [];
  const objs = rowsToObjects(await readRange(S.ATTFIX, "A1:ZZ", "FORMATTED_VALUE"));
  objs.forEach(o => { o.Timestamp = normalizeDateTime(o.Timestamp); o["Decided At"] = normalizeDateTime(o["Decided At"]); o.Status = o.Status || "Pending"; ["Date", "Old IN", "Old OUT", "New IN", "New OUT"].forEach(k => { o[k] = unq(o[k]); }); o.Date = normalizeDate(o.Date) || o.Date; });
  return objs.filter(o => o["Req ID"]).reverse();
}
async function handleGetAttFix(p) {
  const me = await staffOf(p);
  if (!me) throw new Error("Login karo");
  const role = String(me.Permission || "").trim();
  const all = await cached("attfix", readAttFix);
  if (ATTFIX_VIEW_ALL.includes(role)) return all.slice(0, 1500);
  const uid = String(me.User || "").toLowerCase().trim();
  return all.filter(r => String(r["Requester ID"] || "").toLowerCase().trim() === uid).slice(0, 300);
}
async function attRowFor(userId, dateISO) {
  cache.del("attendance");
  const att = await cached("attendance", readAttendance);
  return att.find(r => String(r["User ID"] || "").toLowerCase().trim() === String(userId).toLowerCase().trim() && normalizeDate(r.Date) === dateISO) || null;
}
async function handleAddAttFix(p) {
  await requireRole(p, ["Cashier"], "Attendance correction request");
  const me = await staffOf(p);
  const staff = await cached("staff", readStaff);
  const st = staff.find(s => String(s.User || "").toLowerCase().trim() === String(p.staffId || "").toLowerCase().trim());
  if (!st) throw new Error("Staff nahi mila — list se chuno");
  if (ATTFIX_NO_ATT.includes(String(st.Permission || "").trim())) throw new Error("Is ID ki attendance nahi lagti");
  const dateISO = normalizeDate(p.dateISO);
  if (!dateISO) throw new Error("Date chuno");
  const today = businessDateKey(new Date());
  if (dateISO > today) throw new Error("Aage ki date ki correction nahi ho sakti");
  if (dateISO < addDaysISO(today, -365)) throw new Error("1 saal se purani date ki correction nahi ho sakti");
  const inT = hhmm(p.inTime), outT = hhmm(p.outTime);
  if (p.inTime && !inT) throw new Error("IN time sahi nahi hai");
  if (p.outTime && !outT) throw new Error("OUT time sahi nahi hai");
  if (!inT && !outT) throw new Error("IN ya OUT — kam se kam ek sahi time daalo");
  const reason = String(p.reason || "").trim().slice(0, 500);
  if (!reason) throw new Error("Wajah likho (kya galat hua tha)");
  const cur = await attRowFor(st.User, dateISO);
  const oldIn = cur ? (cur["IN Time"] || "") : "", oldOut = cur ? (cur["OUT Time"] || "") : "";
  if (!inT && !oldIn) throw new Error("Is din ka IN punch hi nahi hai — IN time bhi daalo");
  if ((!inT || inT === timeOf(oldIn)) && (!outT || outT === timeOf(oldOut))) throw new Error("Naya time wahi hai jo pehle se laga hai — kuch badla nahi");
  return withLock("attfix", async () => {
    await ensureSheet(S.ATTFIX, ATTFIX_HDR);
    cache.del("attfix");
    const all = await cached("attfix", readAttFix);
    const dup = all.find(r => r.Status === "Pending" && normH(r["Staff ID"]) === normH(st.User) && r.Date === dateISO);
    if (dup) throw new Error(`${st.Name} ki ${dateISO} ki request pehle se Hero ke paas pending hai.`);
    const id = "ATF-" + Date.now() + "-" + Math.floor(Math.random() * 90 + 10);
    const row = await appendByHeaders(S.ATTFIX, {
      "Req ID": id, "Timestamp": toISTISO(new Date()), "Requested By": me.Name || me.User, "Requester ID": me.User,
      "Staff ID": st.User, "Staff Name": st.Name, "Date": txtCell(dateISO), "Fix": inT && outT ? "IN + OUT" : (inT ? "IN" : "OUT"),
      "Old IN": txtCell(oldIn), "Old OUT": txtCell(oldOut), "New IN": txtCell(inT), "New OUT": txtCell(outT),
      "Old IN Photo": cur ? (cur["IN Photo URL"] || "") : "", "Old OUT Photo": cur ? (cur["OUT Photo URL"] || "") : "",
      "Reason": sheetTxt(reason), "Status": "Pending",
    });
    invalidate("attfix");
    return { id, row };
  });
}
async function handleDecideAttFix(p) {
  await requireRole(p, ["Hero"], "Attendance correction approve");
  const hero = await staffOf(p);
  const decision = p.decision === "Rejected" ? "Rejected" : "Approved";
  return withLock("attfix:" + Number(p.row), async () => {
    const row = Number(p.row); if (!row || row < 2) throw new Error("Invalid request");
    const r = await readRowByHeaders(S.ATTFIX, row, ATTFIX_HDR);
    if (!r["Req ID"]) throw new Error("Request nahi mili — page refresh karo");
    if (p.reqId && String(r["Req ID"]) !== String(p.reqId)) throw new Error("Sheet badal gayi hai — page refresh karke dobara try karo.");
    const status = String(r.Status || "Pending").trim();
    if (status !== "Pending") throw new Error("Ye request pehle hi " + status + " ho chuki hai.");
    const note = String(p.note || "").trim().slice(0, 300);
    if (decision === "Rejected" && !note) throw new Error("Reject ki wajah likho (Cashier ko dikhegi)");
    const now = toISTISO(new Date());
    if (decision === "Approved") {
      const dateISO = normalizeDate(unq(r.Date));
      const inT = hhmm(r["New IN"]), outT = hhmm(r["New OUT"]);
      const staff = await cached("staff", readStaff);
      const st = staff.find(s => normH(s.User) === normH(r["Staff ID"]));
      if (!st) throw new Error("Ye staff ab Staff list mein nahi hai");
      if (!dateISO || (!inT && !outT)) throw new Error("Request mein date/time sahi nahi hai");
      await handleEditAttendancePunch({
        userId: st.User, name: st.Name, designation: st.Designation, shift: st["Shift Timing"], dateISO,
        inTime: inT || undefined, outTime: outT || undefined,
        editedBy: (hero ? hero.Name : "Hero") + " (Cashier req: " + (r["Requested By"] || "") + ")",
      });
    }
    await writeByHeaders(S.ATTFIX, row, { "Status": decision, "Hero Note": sheetTxt(note), "Decided By": hero ? hero.Name : "Hero", "Decided At": now });
    invalidate("attfix", "attendance", "dash");
    return { row, status: decision };
  });
}

// =================== 🆕 ADMIN ABSENT (poora din / double shift mein se 1 shift) ===================
// Admin / Hero / SuperAdmin kisi bhi staff ke kisi bhi din (jis din IN punch hua ho) par absent laga sakte hain:
//   "Full Day" → wo din Absent gina jayega (present nahi, 0 shift, 0 ghante)
//   "1 Shift"  → sirf DOUBLE shift wale din (IN→OUT ≥ 12 ghante, jaise 15-16h) — 2 mein se 1 shift kati,
//                din Present rahega par 1 shift aur aadhe ghante hi gine jayenge.
// Asli IN/OUT time, photo, Late/On Time kuch nahi badalta — sirf alag columns mein mark lagta hai
// ("Absent Mark", "Absent Reason", "Absent By", "Absent At"), isliye 3 AM wala auto-Leave job bhi isse nahi takrata.
// Galti hui to "clear" se mark hat jata hai.
const SHIFT_STD_HOURS = 8;            // ek normal shift
const DOUBLE_SHIFT_MIN_HOURS = 12;    // isse zyada = double shift (8h single, 15-16h double — beech ka point 12)
const ABSENT_HDR = ["Absent Mark", "Absent Reason", "Absent By", "Absent At"];
function attHours(inIso, outIso) {
  const a = parseIST(inIso), b0 = parseIST(outIso);
  if (isNaN(a) || isNaN(b0)) return 0;
  let b = b0; if (b <= a) b += 86400000;   // OUT aadhi raat ke baad (agle din)
  return Math.round((b - a) / 360000) / 10;
}
function shiftsWorked(hasIn, hasOut, hours) {
  if (!hasIn) return 0;
  if (!hasOut) return 1;
  return hours >= DOUBLE_SHIFT_MIN_HOURS ? 2 : 1;
}
async function handleMarkAbsent(p) {
  await requireRole(p, ["Admin", "Hero", "SuperAdmin"], "Absent lagana");
  const me = await staffOf(p);
  const mode = ["full", "shift", "clear"].includes(p.mode) ? p.mode : "";
  if (!mode) throw new Error("Chuno: Poora din absent / 1 shift absent / absent hatao");
  const dateISO = normalizeDate(p.dateISO);
  if (!dateISO) throw new Error("Date chuno");
  if (dateISO > businessDateKey(new Date())) throw new Error("Aage ki date par absent nahi lag sakta");
  const staff = await cached("staff", readStaff);
  const st = staff.find(s => normH(s.User) === normH(p.userId));
  if (!st) throw new Error("Staff nahi mila — list se chuno");
  if (ATTFIX_NO_ATT.includes(String(st.Permission || "").trim())) throw new Error("Is ID ki attendance nahi lagti");
  const reason = String(p.reason || "").trim().slice(0, 300);
  if (mode !== "clear" && !reason) throw new Error("Wajah likho (staff ko bhi dikhegi)");

  return withLock("att:" + normH(st.User) + ":" + dateISO, async () => {
    cache.del("attendance");
    const att = await cached("attendance", readAttendance);
    const r = att.find(x => normH(x["User ID"]) === normH(st.User) && normalizeDate(x.Date) === dateISO);
    if (!r || !r["IN Time"]) throw new Error(`${st.Name} ka ${dateISO} ko IN punch hi nahi hai — ye din pehle se Leave gina ja raha hai, absent lagane ki zaroorat nahi.`);
    // row sahi hai ya nahi — sheet se dobara pakka karo (galat insaan par kabhi na lage)
    const chk = await readRowByHeaders(S.ATTENDANCE, r._row, ["User ID", "Date"]);
    if (normH(chk["User ID"]) !== normH(st.User) || normalizeDate(chk.Date) !== dateISO) throw new Error("Sheet badal gayi hai — page refresh karke dobara try karo.");

    const cur = String(r["Absent Mark"] || "").trim();
    const hasOut = !!r["OUT Time"];
    const hours = hasOut ? attHours(r["IN Time"], r["OUT Time"]) : 0;
    const worked = shiftsWorked(true, hasOut, hours);
    const who = whoLabel(me ? me.Name : "", me ? me.Permission : "");
    const now = toISTISO(new Date());
    let upd;
    if (mode === "clear") {
      if (!cur) throw new Error("Is din koi absent laga hi nahi hai");
      upd = { "Absent Mark": "", "Absent Reason": sheetTxt("Hataya: " + (reason || "-") + " (pehle: " + cur + ", " + String(r["Absent Reason"] || "").replace(/^'/, "") + ")"), "Absent By": who, "Absent At": now };
    } else {
      const val = mode === "full" ? "Full Day" : "1 Shift";
      if (mode === "shift") {
        if (!hasOut) throw new Error("OUT punch abhi nahi hua — double shift ka pata OUT ke baad chalega. Abhi chaho to 'Poora din absent' lagao, ya pehle OUT time sahi karo.");
        if (worked < 2) throw new Error(`${st.Name} ne is din sirf ${hours}h kaam kiya — ye single shift hai (double = ${DOUBLE_SHIFT_MIN_HOURS}h+). Single shift mein 1 shift absent = poora din absent, wahi chuno.`);
      }
      if (cur === val) throw new Error("Ye absent pehle se laga hua hai");
      upd = { "Absent Mark": val, "Absent Reason": sheetTxt(reason), "Absent By": who, "Absent At": now };
    }
    await writeByHeaders(S.ATTENDANCE, r._row, upd);
    invalidate("attendance", "dash");
    const mark = upd["Absent Mark"];
    const credit = mark === "Full Day" ? 0 : (mark === "1 Shift" ? Math.max(0, worked - 1) : worked);
    return { row: r._row, userId: st.User, name: st.Name, dateISO, mark, hours, workedShifts: worked, creditShifts: credit };
  });
}

// =================== 🆕 NAYA ITEM REQUEST (Cashier / Supervisor → Hero approve) ===================
// List mein item nahi hai to staff "Item Requests" sheet mein request bhejta hai.
// Hero galti sudhaar ke approve karta hai → item Product Master mein banta hai,
// aur qty di ho to wahi Demand / Purchase / Stock entry bhi apne aap ban jaati hai.
const ITEMREQ_HDR = ["Req ID", "Timestamp", "Requested By", "Requester ID", "Role", "For", "Item Name", "Category", "Unit", "Stock Type",
  "Qty", "Rate", "Expiry Date", "Notes", "Status", "Final Item Name", "Final Category", "Final Unit", "Final Stock Type", "Final Rate",
  "Final Qty", "Hero Note", "Approved By", "Approved At", "Entry Done"];
const ITEMREQ_REQUESTERS = ["Cashier", "Supervisor"];
const ITEMREQ_VIEW_ALL = ["Hero", "Admin", "Viewer"];
const ITEMREQ_FOR = { demand: "Demand", purchase: "Purchase", stock: "Stock Entry" };
async function readItemRequests() {
  const m = await sheetMeta();
  if (!m[S.ITEMREQ]) return [];
  const objs = rowsToObjects(await readRange(S.ITEMREQ, "A1:Y", "FORMATTED_VALUE"));
  objs.forEach(o => { o.Timestamp = normalizeDateTime(o.Timestamp); o["Approved At"] = normalizeDateTime(o["Approved At"]); o.Status = o.Status || "Pending"; });
  return objs.filter(o => o["Req ID"]).reverse();
}
async function handleGetItemRequests(p) {
  const me = await staffOf(p);
  if (!me) throw new Error("Login karo");
  const role = String(me.Permission || "").trim();
  const all = await cached("itemreq", readItemRequests);
  if (ITEMREQ_VIEW_ALL.includes(role)) return all.slice(0, 1000);
  const uid = String(me.User || "").toLowerCase().trim();
  return all.filter(r => String(r["Requester ID"] || "").toLowerCase().trim() === uid).slice(0, 200);
}
async function handleAddItemRequest(p) {
  const role = await requireRole(p, ITEMREQ_REQUESTERS, "Naye item ki request");
  const me = await staffOf(p);
  const name = String(p.itemName || "").replace(/\s+/g, " ").trim().slice(0, 120);
  const category = String(p.category || "").replace(/\s+/g, " ").trim().slice(0, 80);
  if (!name) throw new Error("Item ka naam likho");
  if (!category) throw new Error("Category chuno");
  const forType = ITEMREQ_FOR[String(p.forType || "").toLowerCase()] || "Demand";
  const existing = await findProduct(name);
  if (existing) throw new Error(`"${existing["Item Name (Standardized)"]}" pehle se list mein hai — dropdown se chuno.`);
  const qty = String(p.qty === undefined ? "" : p.qty).trim() === "" ? "" : num(p.qty);
  if (qty !== "" && !(qty > 0)) throw new Error("Qty 0 se zyada honi chahiye (ya khali chhodo)");
  const rate = String(p.rate === undefined ? "" : p.rate).trim() === "" ? "" : money(p.rate);
  if (rate !== "" && !(rate >= 0)) throw new Error("Rate sahi nahi hai");
  const expiry = p.expiryDate ? (normalizeDate(p.expiryDate) || "") : "";
  const stockType = isDaily(p.stockType) ? "Daily Market" : "Stocked";
  return withLock("itemreq", async () => {
    await ensureSheet(S.ITEMREQ, ITEMREQ_HDR);
    cache.del("itemreq");
    const all = await cached("itemreq", readItemRequests);
    const dup = all.find(r => r.Status === "Pending" && normH(r["Item Name"]) === normH(name));
    if (dup) throw new Error(`"${name}" ki request pehle se Hero ke paas pending hai (${dup["Requested By"]}).`);
    const id = "IR-" + Date.now() + "-" + Math.floor(Math.random() * 90 + 10);
    const row = await appendByHeaders(S.ITEMREQ, {
      "Req ID": id, "Timestamp": toISTISO(new Date()), "Requested By": me.Name || me.User, "Requester ID": me.User, "Role": role, "For": forType,
      "Item Name": name, "Category": category, "Unit": String(p.unit || "").trim().slice(0, 30), "Stock Type": stockType,
      "Qty": qty, "Rate": rate, "Expiry Date": expiry, "Notes": String(p.notes || "").trim().slice(0, 300), "Status": "Pending",
    });
    cache.del("itemreq"); DATA_VER++;
    return { id, row, itemName: name, forType };
  });
}
async function itemReqRow(row) {
  row = Number(row); if (!row || row < 2) throw new Error("Invalid request");
  const r = await readRowByHeaders(S.ITEMREQ, row, ITEMREQ_HDR);
  if (!r["Req ID"]) throw new Error("Request nahi mili — page refresh karo");
  return r;
}
async function handleApproveItemRequest(p) {
  await requireRole(p, ["Hero"], "Item request approve");
  const hero = await staffOf(p);
  const f = p.fields || {};
  return withLock("itemreq:" + p.row, async () => {
    const r = await itemReqRow(p.row);
    if (p.reqId && String(r["Req ID"]) !== String(p.reqId)) throw new Error("Sheet badal gayi hai — page refresh karke dobara try karo.");
    if (String(r.Status || "Pending") !== "Pending") throw new Error("Ye request pehle hi " + r.Status + " ho chuki hai.");
    const name = String(f.name !== undefined ? f.name : r["Item Name"]).replace(/\s+/g, " ").trim();
    const category = String(f.category !== undefined ? f.category : r.Category).trim();
    const unit = String(f.unit !== undefined ? f.unit : r.Unit).trim();
    if (!name) throw new Error("Item ka naam likho");
    if (!category || !unit) throw new Error("Category aur Unit dono zaroori hain");
    const stockType = isDaily(f.stockType !== undefined ? f.stockType : r["Stock Type"]) ? "Daily Market" : "Stocked";
    const rateIn = f.rate !== undefined ? f.rate : r.Rate;
    const rate = String(rateIn === undefined || rateIn === null ? "" : rateIn).trim() === "" ? "" : money(rateIn);
    const expiry = f.expiry !== undefined ? (normalizeDate(f.expiry) || "") : (normalizeDate(r["Expiry Date"]) || "");
    const qtyIn = f.qty !== undefined ? f.qty : r.Qty;
    const qty = String(qtyIn === undefined || qtyIn === null ? "" : qtyIn).trim() === "" ? 0 : num(qtyIn);
    const by = hero ? hero.Name : "Hero";

    // 1) Item Product Master mein (pehle se ho to wahi use hoga)
    let product = await findProduct(name), created = false;
    if (!product) {
      const pf = { name, category, unit, stockType, rateUnit: unit, baseUnit: unit, suq: 1 };
      if (rate !== "") pf.rate = rate;
      if (expiry && stockType !== "Daily Market") pf.expiry = expiry;
      if (f.vendor) pf.vendor = String(f.vendor).trim();
      product = await heroCreateProduct(pf, by);
      created = true;
    }
    const finalName = product ? product["Item Name (Standardized)"] : name;

    // 2) Qty di hai to wahi entry bhi (requester ke naam se)
    let entry = null, entryError = "";
    const makeEntry = f.makeEntry === undefined ? qty > 0 : (f.makeEntry === true || f.makeEntry === "true");
    if (makeEntry && qty > 0) {
      const reqBy = String(r["Requested By"] || "");
      try {
        if (r.For === "Demand") {
          entry = await handleAddDemand({ _uid: p._uid, itemName: finalName, qty, unit, raisedBy: reqBy, notes: ("Naya item (" + r["Req ID"] + ") " + String(r.Notes || "")).trim() });
        } else {
          entry = await addStockEntry(r.For === "Stock Entry" ? "wh" : "mp", { _uid: p._uid, itemName: finalName, qty, unit, rate: rate === "" ? "" : rate, rateUnit: unit, expiryDate: expiry, enteredBy: reqBy + " (Hero approved)" });
        }
      } catch (e) { entryError = e.message; }
    }
    await writeByHeaders(S.ITEMREQ, Number(p.row), {
      "Status": "Approved", "Final Item Name": finalName, "Final Category": category, "Final Unit": unit, "Final Stock Type": stockType,
      "Final Rate": rate, "Final Qty": qty || "", "Hero Note": String(f.note || "").trim().slice(0, 300), "Approved By": by,
      "Approved At": toISTISO(new Date()), "Entry Done": entry ? "Yes" : (entryError ? "Failed: " + entryError.slice(0, 150) : "No"),
    });
    cache.del("itemreq"); invalidate("products", "demands", "dash"); DATA_VER++;
    return { itemName: finalName, created, product: entry && entry.product ? entry.product : product, entry: !!entry, entryError, forType: r.For };
  });
}
async function handleRejectItemRequest(p) {
  await requireRole(p, ["Hero"], "Item request reject");
  const hero = await staffOf(p);
  return withLock("itemreq:" + p.row, async () => {
    const r = await itemReqRow(p.row);
    if (p.reqId && String(r["Req ID"]) !== String(p.reqId)) throw new Error("Sheet badal gayi hai — page refresh karke dobara try karo.");
    if (String(r.Status || "Pending") !== "Pending") throw new Error("Ye request pehle hi " + r.Status + " ho chuki hai.");
    const note = String(p.note || "").trim();
    if (!note) throw new Error("Reject ki wajah likho (staff ko dikhegi)");
    await writeByHeaders(S.ITEMREQ, Number(p.row), { "Status": "Rejected", "Hero Note": note.slice(0, 300), "Approved By": hero ? hero.Name : "Hero", "Approved At": toISTISO(new Date()) });
    cache.del("itemreq"); DATA_VER++;
    return { rejected: true };
  });
}

// =================== 🆕 PETPOOJA SALES (POS + Zomato + Swiggy — sab orders) ===================
// Petpooja ka "generic_get_orders" API: ek din ke saare bills (Dine-in, Takeaway, Delivery, Zomato, Swiggy).
// Credentials Petpooja support deta hai (app_key, app_secret, access_token, restID) — Render env mein daalo:
//   PP_APP_KEY, PP_APP_SECRET, PP_ACCESS_TOKEN, PP_REST_ID   (zaroori)
//   PP_COOKIE (agar Petpooja ne diya ho), PP_SYNC_KEY (cron/webhook ka password), PP_POLL_MS (default 120000)
// Note: Petpooja GET-with-body ko ab 403 deta hai — isliye POST bhejte hain (same JSON body).
// Note: date D maangne par D aur D-1 dono ke bills aate hain — hum order ki apni date se filter karte hain.
const PP = {
  URL: process.env.PP_API_URL || "https://api.petpooja.com/V1/thirdparty/generic_get_orders/",
  APP_KEY: (process.env.PP_APP_KEY || "").trim(),
  APP_SECRET: (process.env.PP_APP_SECRET || "").trim(),
  ACCESS_TOKEN: (process.env.PP_ACCESS_TOKEN || "").trim(),
  REST_ID: (process.env.PP_REST_ID || "").trim(),
  COOKIE: (process.env.PP_COOKIE || "").trim(),
  SYNC_KEY: (process.env.PP_SYNC_KEY || "").trim(),
  POLL_MS: Math.max(60000, Number(process.env.PP_POLL_MS) || 120000),
};
const PP_STATE = { lastSyncAt: "", lastSyncDate: "", lastError: "", lastErrorAt: "", lastOkAt: "", webhookHits: 0, lastWebhookAt: "", webhookSamples: [] };
const PP_SALES_ROLES = ["Admin", "Hero", "Viewer"];
function ppConfigured() { return !!(PP.APP_KEY && PP.APP_SECRET && PP.ACCESS_TOKEN && PP.REST_ID); }
function istTodayISO(offsetDays) { const d = new Date(Date.now() + 5.5 * 3600000 + (offsetDays || 0) * 86400000); return d.toISOString().slice(0, 10); }
function istHour() { return new Date(Date.now() + 5.5 * 3600000).getUTCHours(); }
function addDaysISO(iso, n) { const d = new Date(iso + "T00:00:00Z"); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); }

// --- 1) Petpooja API call (retry + timeout) ---
async function ppCall(dateISO) {
  if (!ppConfigured()) throw new Error("Petpooja connect nahi hai — Render env mein PP_APP_KEY, PP_APP_SECRET, PP_ACCESS_TOKEN, PP_REST_ID daalo.");
  const body = JSON.stringify({ app_key: PP.APP_KEY, app_secret: PP.APP_SECRET, access_token: PP.ACCESS_TOKEN, restID: PP.REST_ID, order_date: dateISO, refId: "" });
  const headers = { "Content-Type": "application/json" };
  if (PP.COOKIE) headers.Cookie = PP.COOKIE;
  let lastErr = null;
  for (let attempt = 0; attempt < 3; attempt++) {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), 30000);
    try {
      const r = await fetch(PP.URL, { method: "POST", headers, body, signal: controller.signal });
      const txt = await r.text();
      let j;
      try { j = JSON.parse(txt); } catch (e) { throw Object.assign(new Error(`Petpooja ne JSON nahi diya (HTTP ${r.status}): ${txt.replace(/<[^>]+>/g, " ").replace(/\s+/g, " ").slice(0, 140)}`), { retry: r.status >= 500 || r.status === 429 }); }
      const okFlag = String(j.success) === "1" || j.success === true;
      if (!okFlag) {
        const msg = String(j.message || j.msg || j.error || ("code " + j.code));
        // order hi nahi hain → khali din, error nahi
        if (/no\s*(record|order|data)|not\s*found/i.test(msg)) return [];
        const fatal = /token|invalid|mapp|not\s*enabled|auth|unauthori|restaurant|app.?key|secret/i.test(msg);
        throw Object.assign(new Error("Petpooja: " + msg), { retry: !fatal });
      }
      return Array.isArray(j.order_json) ? j.order_json : (Array.isArray(j.orders) ? j.orders : []);
    } catch (e) {
      lastErr = e.name === "AbortError" ? Object.assign(new Error("Petpooja ne 30 sec mein jawab nahi diya"), { retry: true }) : e;
      if (lastErr.retry === false) break;
      if (attempt < 2) await new Promise(res => setTimeout(res, 800 * Math.pow(2, attempt)));
    } finally { clearTimeout(timer); }
  }
  throw lastErr;
}

// --- 2) Raw order → saaf object (field naam alag ho to bhi chale) ---
function ppPick(o, keys) {
  if (!o || typeof o !== "object") return undefined;
  for (const k of keys) { const v = o[k]; if (v !== undefined && v !== null && v !== "") return v; }
  const low = {}; Object.keys(o).forEach(k => { low[k.toLowerCase()] = o[k]; });
  for (const k of keys) { const v = low[k.toLowerCase()]; if (v !== undefined && v !== null && v !== "") return v; }
  return undefined;
}
function ppArr(v) { if (Array.isArray(v)) return v; if (v && typeof v === "object") return Object.values(v); return []; }
function ppChannel(O, raw) {
  const txt = [ppPick(O, ["order_from", "online_order_from", "sub_order_type", "order_source", "source", "platform", "aggregator", "channel"]),
    ppPick(raw, ["order_from", "source"]), ppPick(O, ["order_type"])].filter(Boolean).join(" ").toLowerCase();
  if (/zomato/.test(txt)) return "Zomato";
  if (/swiggy/.test(txt)) return "Swiggy";
  if (/magic\s*pin/.test(txt)) return "Magicpin";
  if (/ondc/.test(txt)) return "ONDC";
  if (/dine|table/.test(txt)) return "Dine In";
  if (/pick|take\s*away|parcel|counter/.test(txt)) return "Takeaway";
  if (/deliver|home/.test(txt)) return "Delivery";
  return String(ppPick(O, ["order_type"]) || "Other").trim() || "Other";
}
function ppPayment(O) {
  const p = String(ppPick(O, ["payment_type", "payment_mode", "payment_method", "payment"]) || "").trim();
  const l = p.toLowerCase();
  if (!l) return "Other";
  if (/part/.test(l)) return "Part Payment";
  if (/cash/.test(l)) return "Cash";
  if (/card|credit card|debit/.test(l)) return "Card";
  if (/upi|gpay|google|phonepe|paytm|bhim|qr/.test(l)) return "UPI";
  if (/due|credit|udhar/.test(l)) return "Due";
  if (/online|zomato|swiggy|prepaid|wallet/.test(l)) return "Online";
  return p;
}
function ppNormalize(raw, fallbackDate) {
  const O = raw.Order || raw.order || raw;
  const created = String(ppPick(O, ["created_on", "order_time", "created_at", "date_time", "createdOn"]) || "");
  const date = normalizeDate(ppPick(O, ["order_date", "date", "bill_date"])) || normalizeDate(created.slice(0, 10)) || fallbackDate || "";
  const tm = created.match(/(\d{1,2}):(\d{2})/);
  const items = ppArr(raw.OrderItem || raw.OrderItems || raw.order_items || raw.items || O.OrderItem).map(it => {
    const qty = num(ppPick(it, ["quantity", "qty"])) || 0;
    const price = num(ppPick(it, ["price", "rate", "unit_price"]));
    const total = num(ppPick(it, ["total", "amount", "item_total"])) || round2(price * qty);
    return {
      name: String(ppPick(it, ["name", "item_name", "itemname"]) || "Item").trim(),
      category: String(ppPick(it, ["category_name", "category", "categoryname"]) || "").trim(),
      qty, price, total, tax: num(ppPick(it, ["total_tax", "tax"])), discount: num(ppPick(it, ["total_discount", "discount"])),
      variation: String(ppPick(it, ["variation_name", "variation"]) || "").trim(),
    };
  });
  const itemsSum = round2(items.reduce((s, i) => s + i.total, 0));
  const statusTxt = String(ppPick(O, ["status", "order_status", "bill_status"]) || "Success");
  const cust = raw.Customer || raw.customer || {};
  return {
    id: String(ppPick(O, ["orderID", "order_id", "orderId", "id"]) || ""),
    invoice: String(ppPick(O, ["customer_invoice_id", "invoice_no", "bill_no", "billNo"]) || ""),
    date, time: tm ? pad2(tm[1]) + ":" + tm[2] : "", hour: tm ? Number(tm[1]) : -1,
    channel: ppChannel(O, raw), orderType: String(ppPick(O, ["order_type"]) || "").trim(),
    payment: ppPayment(O), paymentRaw: String(ppPick(O, ["payment_type", "payment_mode"]) || ""),
    status: statusTxt, cancelled: /cancel|void|reject|delete|refund/i.test(statusTxt),
    total: num(ppPick(O, ["total", "grand_total", "net_amount", "order_total", "bill_amount"])) || itemsSum,
    core: num(ppPick(O, ["core_total", "sub_total", "subtotal", "item_total"])) || itemsSum,
    tax: num(ppPick(O, ["tax_total", "total_tax", "tax"])),
    discount: num(ppPick(O, ["discount_total", "total_discount", "discount"])),
    delivery: num(ppPick(O, ["delivery_charges", "delivery_charge"])),
    packing: num(ppPick(O, ["packaging_charge", "container_charges", "packing_charges"])),
    service: num(ppPick(O, ["service_charge"])),
    roundOff: num(ppPick(O, ["round_off", "roundoff"])),
    table: String(ppPick(O, ["table_no", "table"]) || ""),
    biller: String(ppPick(O, ["biller", "biller_name", "assignee"]) || ""),
    customer: String(ppPick(cust, ["name", "customer_name"]) || ""),
    items,
  };
}

// --- 3) Ek din ke orders (memory cache: aaj 60 sec, kal 10 min, purane 6 ghante) ---
const PP_MEM = new Map();     // date → { t, orders }
const PP_INFLIGHT = new Map();
function ppTTL(d) { const t = istTodayISO(); if (d >= t) return 55000; if (d === istTodayISO(-1)) return 10 * 60000; return 6 * 3600000; }
function ppStore(d, list) { PP_MEM.set(d, { t: Date.now(), orders: list }); if (PP_MEM.size > 120) PP_MEM.delete(PP_MEM.keys().next().value); }
async function ppOrdersForDate(d, force) {
  const hit = PP_MEM.get(d);
  if (!force && hit && Date.now() - hit.t < ppTTL(d)) return hit.orders;
  if (PP_INFLIGHT.has(d)) return PP_INFLIGHT.get(d);
  const job = (async () => {
    try {
      const raw = await ppCall(d);
      const all = raw.map(r => ppNormalize(r, d));
      const byDate = {};
      all.forEach(o => { const k = o.date || d; (byDate[k] = byDate[k] || []).push(o); });
      // dedupe (Petpooja ka orderID roz 1 se shuru ho sakta hai — isliye date+id)
      const dedupe = (arr) => { const seen = new Map(); arr.forEach((o, i) => seen.set(o.id ? o.date + ":" + o.id : "i" + i, o)); return [...seen.values()]; };
      const mine = dedupe(byDate[d] || []);
      ppStore(d, mine);
      // D-1 bhi saath aaya — agar uska cache purana/khaali hai to bhar do (ek call bachti hai)
      const prev = addDaysISO(d, -1);
      if (byDate[prev] && byDate[prev].length) { const ph = PP_MEM.get(prev); if (!ph || Date.now() - ph.t > ppTTL(prev) || ph.orders.length < byDate[prev].length) ppStore(prev, dedupe(byDate[prev])); }
      PP_STATE.lastOkAt = toISTISO(new Date());
      return mine;
    } catch (e) {
      PP_STATE.lastError = e.message; PP_STATE.lastErrorAt = toISTISO(new Date());
      if (hit) return hit.orders; // purana data dikhao, khali screen nahi
      throw e;
    } finally { PP_INFLIGHT.delete(d); }
  })();
  PP_INFLIGHT.set(d, job);
  return job;
}

// --- 4) Hisaab: channel / payment / hour / item / category / din ---
function ppSummarize(orders, from, to) {
  const valid = orders.filter(o => !o.cancelled), cancelled = orders.filter(o => o.cancelled);
  const add = (map, k, amt) => { if (!map[k]) map[k] = { orders: 0, amount: 0 }; map[k].orders++; map[k].amount = round2(map[k].amount + amt); };
  const byChannel = {}, byPayment = {}, byBiller = {}, byDay = {}, items = {}, cats = {};
  const byHour = Array.from({ length: 24 }, (_, h) => ({ hour: h, orders: 0, amount: 0 }));
  let net = 0, core = 0, tax = 0, disc = 0, delivery = 0, packing = 0, service = 0;
  valid.forEach(o => {
    net += o.total; core += o.core; tax += o.tax; disc += o.discount; delivery += o.delivery; packing += o.packing; service += o.service;
    add(byChannel, o.channel, o.total); add(byPayment, o.payment, o.total); if (o.biller) add(byBiller, o.biller, o.total); add(byDay, o.date, o.total);
    if (o.hour >= 0 && o.hour < 24) { byHour[o.hour].orders++; byHour[o.hour].amount = round2(byHour[o.hour].amount + o.total); }
    o.items.forEach(it => {
      const k = normH(it.name + (it.variation ? " (" + it.variation + ")" : ""));
      if (!items[k]) items[k] = { name: it.name + (it.variation ? " (" + it.variation + ")" : ""), category: it.category, qty: 0, amount: 0, orders: 0, zomato: 0, swiggy: 0 };
      items[k].qty = round3(items[k].qty + it.qty); items[k].amount = round2(items[k].amount + it.total); items[k].orders++;
      if (o.channel === "Zomato") items[k].zomato = round3(items[k].zomato + it.qty);
      if (o.channel === "Swiggy") items[k].swiggy = round3(items[k].swiggy + it.qty);
      const c = it.category || "Other";
      if (!cats[c]) cats[c] = { name: c, qty: 0, amount: 0 };
      cats[c].qty = round3(cats[c].qty + it.qty); cats[c].amount = round2(cats[c].amount + it.total);
    });
  });
  // range ke saare din (0 wale bhi) — trend chart ke liye
  if (from && to) for (let d = from, n = 0; d <= to && n < 400; d = addDaysISO(d, 1), n++) if (!byDay[d]) byDay[d] = { orders: 0, amount: 0 };
  const sortObj = (m) => Object.keys(m).map(k => Object.assign({ name: k }, m[k])).sort((a, b) => b.amount - a.amount);
  return {
    orders: valid.length, netSales: round2(net), itemTotal: round2(core), tax: round2(tax), discount: round2(disc),
    deliveryCharges: round2(delivery), packingCharges: round2(packing), serviceCharges: round2(service),
    avgBill: valid.length ? round2(net / valid.length) : 0,
    cancelledOrders: cancelled.length, cancelledAmount: round2(cancelled.reduce((s, o) => s + o.total, 0)),
    byChannel: sortObj(byChannel), byPayment: sortObj(byPayment), byBiller: sortObj(byBiller), byHour,
    byDay: Object.keys(byDay).sort().map(k => Object.assign({ date: k }, byDay[k])),
    topItems: Object.values(items).sort((a, b) => b.amount - a.amount),
    byCategory: Object.values(cats).sort((a, b) => b.amount - a.amount),
  };
}

// --- 5) App ke liye: range ka poora data ---
async function handleGetPetpoojaSales(p) {
  await requireRole(p, PP_SALES_ROLES, "Petpooja sales dekhna");
  if (!ppConfigured()) return { configured: false };
  const today = istTodayISO();
  let from = normalizeDate(p.from) || today, to = normalizeDate(p.to) || from;
  if (from > to) { const t = from; from = to; to = t; }
  if (to > today) to = today;
  const days = []; for (let d = from; d <= to && days.length < 62; d = addDaysISO(d, 1)) days.push(d);
  const force = p.force === true || p.force === "true";
  // naye se purane — taaki "D maango, D-1 free" wala fayda mile
  const results = {}; const errors = [];
  const queue = days.slice().reverse();
  const worker = async () => {
    while (queue.length) {
      const d = queue.shift();
      try { results[d] = await ppOrdersForDate(d, force && d === today); }
      catch (e) { errors.push({ date: d, error: e.message }); results[d] = []; }
    }
  };
  await Promise.all([worker(), worker(), worker()]);
  const all = days.reduce((a, d) => a.concat(results[d] || []), []);
  const summary = ppSummarize(all, from, to);
  const orders = all.slice().sort((a, b) => (b.date + b.time).localeCompare(a.date + a.time)).slice(0, Number(p.limit) || 400)
    .map(o => ({ id: o.id, invoice: o.invoice, date: o.date, time: o.time, channel: o.channel, orderType: o.orderType, payment: o.payment, status: o.status, cancelled: o.cancelled, total: o.total, tax: o.tax, discount: o.discount, table: o.table, biller: o.biller, customer: o.customer, items: o.items.map(i => ({ name: i.name + (i.variation ? " (" + i.variation + ")" : ""), qty: i.qty, total: i.total })) }));
  return { configured: true, from, to, today, fetchedAt: toISTISO(new Date()), summary, orders, totalOrderRows: all.length, errors, status: PP_STATE };
}

// Hero ke liye debug: Petpooja asal mein kya bhej raha hai (field names verify karne ke liye)
async function handleGetPetpoojaRaw(p) {
  await requireRole(p, ["Hero"], "Petpooja raw data");
  const d = normalizeDate(p.date) || istTodayISO();
  const raw = await ppCall(d);
  return { date: d, count: raw.length, sample: raw.slice(0, Math.min(3, Number(p.n) || 2)), normalized: raw.slice(0, 2).map(r => ppNormalize(r, d)), webhookSamples: PP_STATE.webhookSamples.slice(0, 3) };
}

// --- 6) Google Sheet mein pakka record: din ka summary (har sync) + orders (din band hone ke baad ek baar) ---
const PPDAY_HDR = ["Date", "Orders", "Net Sales", "Item Total", "Tax", "Discount", "Cancelled Orders", "Cancelled Amount", "Avg Bill",
  "Dine In", "Takeaway", "Delivery", "Zomato", "Swiggy", "Zomato Orders", "Swiggy Orders", "Other Channels",
  "Cash", "Card", "UPI", "Online", "Other Payment", "Top Items", "Last Synced", "Orders Saved"];
const PPORD_HDR = ["Date", "Time", "Order ID", "Invoice", "Channel", "Order Type", "Payment", "Status", "Item Total", "Tax", "Discount", "Total", "Items", "Table", "Biller", "Customer"];
function ppDayRow(d, s) {
  const ch = (n) => { const x = s.byChannel.find(c => c.name === n); return x ? x : { orders: 0, amount: 0 }; };
  const pay = (n) => { const x = s.byPayment.find(c => c.name === n); return x ? x.amount : 0; };
  const known = ["Dine In", "Takeaway", "Delivery", "Zomato", "Swiggy"], knownPay = ["Cash", "Card", "UPI", "Online"];
  return {
    "Date": d, "Orders": s.orders, "Net Sales": s.netSales, "Item Total": s.itemTotal, "Tax": s.tax, "Discount": s.discount,
    "Cancelled Orders": s.cancelledOrders, "Cancelled Amount": s.cancelledAmount, "Avg Bill": s.avgBill,
    "Dine In": ch("Dine In").amount, "Takeaway": ch("Takeaway").amount, "Delivery": ch("Delivery").amount,
    "Zomato": ch("Zomato").amount, "Swiggy": ch("Swiggy").amount, "Zomato Orders": ch("Zomato").orders, "Swiggy Orders": ch("Swiggy").orders,
    "Other Channels": round2(s.byChannel.filter(c => !known.includes(c.name)).reduce((a, c) => a + c.amount, 0)),
    "Cash": pay("Cash"), "Card": pay("Card"), "UPI": pay("UPI"), "Online": pay("Online"),
    "Other Payment": round2(s.byPayment.filter(c => !knownPay.includes(c.name)).reduce((a, c) => a + c.amount, 0)),
    "Top Items": s.topItems.slice(0, 10).map(i => `${i.name} x${i.qty}`).join(", "),
    "Last Synced": toISTISO(new Date()),
  };
}
async function ppSyncDay(d, finalize) {
  return withLock("ppsync:" + d, async () => {
    const orders = await ppOrdersForDate(d, true);
    const s = ppSummarize(orders, d, d);
    await ensureSheet(S.PPDAY, PPDAY_HDR);
    const rows = await readRange(S.PPDAY, "A1:A", "FORMATTED_VALUE");
    let rowNum = 0;
    for (let i = 1; i < rows.length; i++) if (normalizeDate(rows[i][0]) === d) { rowNum = i + 1; break; }
    const obj = ppDayRow(d, s);
    if (rowNum) await writeByHeaders(S.PPDAY, rowNum, obj); else rowNum = await appendByHeaders(S.PPDAY, obj);
    let saved = 0;
    if (finalize && orders.length) {
      const cur = await readRowByHeaders(S.PPDAY, rowNum, ["Orders Saved"]);
      if (String(cur["Orders Saved"] || "") !== "Yes") {
        await ensureSheet(S.PPORD, PPORD_HDR);
        const list = orders.slice().sort((a, b) => a.time.localeCompare(b.time));
        await appendRows(S.PPORD, list.map(o => [o.date, o.time, o.id, o.invoice, o.channel, o.orderType, o.payment, o.status, o.core, o.tax, o.discount, o.total,
          o.items.map(i => `${i.qty}x ${i.name}${i.variation ? " (" + i.variation + ")" : ""}`).join("; ").slice(0, 4000), o.table, o.biller, o.customer]));
        await writeByHeaders(S.PPDAY, rowNum, { "Orders Saved": "Yes" });
        saved = list.length;
      }
    }
    PP_STATE.lastSyncAt = toISTISO(new Date()); PP_STATE.lastSyncDate = d;
    return { date: d, orders: s.orders, netSales: s.netSales, savedOrders: saved };
  });
}
// Background: har 2 min aaj ka sync; subah 4 baje ke baad pichhle 3 din "final" karke orders sheet mein
let PP_FINAL_DONE = "";
async function ppBackgroundTick() {
  if (!ppConfigured()) return { skipped: "not configured" };
  const out = [];
  const today = istTodayISO(), h = istHour();
  try { out.push(await ppSyncDay(today, false)); } catch (e) { PP_STATE.lastError = e.message; PP_STATE.lastErrorAt = toISTISO(new Date()); }
  if (h < 4) { try { out.push(await ppSyncDay(istTodayISO(-1), false)); } catch (e) {} }   // raat 12-4: late bills kal mein judte hain
  if (h >= 4 && PP_FINAL_DONE !== today) {
    for (let i = 3; i >= 1; i--) { try { out.push(await ppSyncDay(istTodayISO(-i), true)); } catch (e) { console.error("PP finalize:", e.message); } }
    PP_FINAL_DONE = today;
  }
  return out;
}
let PP_TICK_RUNNING = false;
function ppTickSafe() {
  if (PP_TICK_RUNNING) return Promise.resolve({ skipped: "already running" });
  PP_TICK_RUNNING = true;
  return ppBackgroundTick().catch(e => ({ error: e.message })).finally(() => { PP_TICK_RUNNING = false; });
}
// Cron (cron-job.org) ya Petpooja webhook ke liye — Render free plan so jata hai, isliye bahar se jagao
async function handlePpSync(p) {
  if (!PP.SYNC_KEY || String(p.key || "") !== PP.SYNC_KEY) {
    await requireRole(p, ["Admin", "Hero"], "Petpooja sync");
  }
  if (p.date) return ppSyncDay(normalizeDate(p.date), p.finalize === true || p.finalize === "true");
  return ppTickSafe();
}
// Petpooja "push/webhook" (agar Petpooja enable kare): har naye bill par turant aaj ka data refresh
let PP_WEBHOOK_TIMER = null;
app.post("/petpooja/webhook", (req, res) => {
  const key = String(req.query.key || req.headers["x-pp-key"] || "");
  if (PP.SYNC_KEY && key !== PP.SYNC_KEY) return res.status(401).json({ success: "0", message: "bad key" });
  PP_STATE.webhookHits++; PP_STATE.lastWebhookAt = toISTISO(new Date());
  try { PP_STATE.webhookSamples.unshift(JSON.stringify(req.body).slice(0, 3000)); PP_STATE.webhookSamples.length = Math.min(PP_STATE.webhookSamples.length, 5); } catch (e) {}
  PP_MEM.delete(istTodayISO());
  clearTimeout(PP_WEBHOOK_TIMER);
  PP_WEBHOOK_TIMER = setTimeout(() => { ppSyncDay(istTodayISO(), false).catch(e => console.error("PP webhook sync:", e.message)); }, 8000);
  res.json({ success: "1", message: "received" });
});

// =================== ACTION DISPATCHER ===================
async function dispatchAction(action, payload) {
  let data;
  if (action === "login") data = await handleLogin(payload);
  else if (action === "bootstrap") data = await handleBootstrap(payload);
  else if (action === "poll") data = await buildPoll();
  else if (action === "getProducts") data = await cached("products", readProducts);
  else if (action === "getCategories") data = [...new Set((await cached("products", readProducts)).map(p => p.Category).filter(Boolean))].sort();
  else if (action === "getStaff") {
    data = await cached("staff", readStaff);
    if (!["Hero", "SuperAdmin"].includes(await roleOf(payload))) data = data.map(stripPw);   // passwords sirf Staff Admin wale dekhein
  }
  else if (action === "getVendors") data = await cached("vendors", readVendors);
  else if (action === "getDemands") data = await cached("demands", readDemands);
  else if (action === "getDashboardStats") data = await buildDashboardStats();
  else if (action === "getRateHistory") data = await cached("ratehist", readRateHistory);
  else if (action === "getMessages") data = await handleGetMessages(payload);
  else if (action === "getComplaints") data = await handleGetComplaints(payload);
  else if (action === "sendComplaint") data = await handleSendComplaint(payload);
  else if (action === "updateComplaint") data = await handleUpdateComplaint(payload);
  else if (action === "sendMessage") data = await handleSendMessage(payload);
  else if (action === "replyMessage") data = await handleReplyMessage(payload);
  else if (action === "markMessageSeen") data = await handleMarkMessageSeen(payload);
  else if (action === "getExpenses") data = await handleGetExpenses(payload);
  else if (action === "getAttFix") data = await handleGetAttFix(payload);
  else if (action === "addAttFix") data = await handleAddAttFix(payload);
  else if (action === "decideAttFix") data = await handleDecideAttFix(payload);
  else if (action === "markAbsent") data = await handleMarkAbsent(payload);
  else if (action === "addExpense") data = await handleAddExpense(payload);
  else if (action === "decideExpense") data = await handleDecideExpense(payload);
  else if (action === "markExpensePaid") data = await handleMarkExpensePaid(payload);
  else if (action === "uploadExpenseReceipt") data = await handleUploadExpenseReceipt(payload);
  else if (action === "reopenExpenseReceipt") data = await handleReopenExpenseReceipt(payload);
  else if (action === "getLowStockAlerts") {
    const products = await cached("products", readProducts);
    data = products.filter(p => {
      if (isDaily(p["Stock Type"])) return false;
      const min = num(p.Min), max = num(p.Max), cur = num(p["Current Stock"]);
      return (min > 0 && cur <= min) || (max > 0 && cur >= max);
    }).map(p => ({
      "Item Name": p["Item Name (Standardized)"], Category: p.Category, Unit: p.Unit,
      "Current Stock": p["Current Stock"], "Min Stock": p.Min, "Max Stock": p.Max,
      "Status": (num(p.Min) > 0 && num(p["Current Stock"]) <= num(p.Min)) ? "LOW" : "OVERSTOCK",
    }));
  }
  else if (action === "getWarehouseEntries") data = await cached("whlog", readWarehouseEntries);
  else if (action === "getCylinderEntries") data = await cached("cyl", readCylinderEntries);
  else if (action === "getCylinderPrice") data = Number(await getSetting("CylinderPrice", "2900")) || 2900;
  else if (action === "getPOBatches") data = await cached("po_batches", readPOBatches);
  else if (action === "getPurchaseOrders") data = await cached("po", readPO);
  else if (action === "getManualPurchases") data = await cached("mpo", readManualPurchases);
  else if (action === "getAttendance") {
    let att = await cached("attendance", readAttendance);
    if (payload.userId) att = att.filter(r => String(r["User ID"]).toLowerCase().trim() === String(payload.userId).toLowerCase().trim());
    data = att;
  }
  else if (action === "heroSaveProduct") data = await handleHeroSaveProduct(payload);
  else if (action === "addProduct") data = await handleAddProduct(payload);
  else if (action === "addWarehouseEntry") data = await addStockEntry("wh", payload);
  else if (action === "editWarehouseEntry") data = await editStockEntry("wh", payload, false);
  else if (action === "deleteWarehouseEntry") data = await editStockEntry("wh", payload, true);
  else if (action === "addManualPurchase") data = await addStockEntry("mp", payload);
  else if (action === "editManualPurchase") data = await editStockEntry("mp", payload, false);
  else if (action === "deleteManualPurchase") data = await editStockEntry("mp", payload, true);
  else if (action === "addDemand") data = await handleAddDemand(payload);
  else if (action === "approveDemands") data = await handleApproveDemands(payload);
  else if (action === "approveDemand") data = await handleApproveDemands({ ...payload, items: [{ row: payload.row, approvedQty: payload.approvedQty, feedback: payload.feedback, unit: payload.unit, rate: payload.rate, amount: payload.amount, marketQty: payload.marketQty, marketRate: payload.marketRate, marketAmount: payload.marketAmount }] });
  else if (action === "rejectDemands") data = await handleRejectDemands(payload);
  else if (action === "rejectDemand") data = await handleRejectDemands({ ...payload, rows: [payload.row] });
  else if (action === "editDemand") data = await handleEditDemand(payload);
  else if (action === "deleteDemand") data = await handleDeleteDemand(payload);
  else if (action === "saveDemandFeedback") data = await handleSaveDemandFeedback(payload);
  else if (action === "addPurchaseOrder") data = await handleAddPurchaseOrder(payload);
  else if (action === "updatePOItem") data = await handleUpdatePOItem(payload);
  else if (action === "cancelPO") data = await handleCancelPO(payload);
  else if (action === "clearPOBatch") data = await handleClearPOBatch(payload);
  else if (action === "generatePOBatch") data = await handleGeneratePOBatch(payload);
  else if (action === "autoTagVendors") data = await handleAutoTagVendors();
  else if (action === "addVendor") data = await handleAddVendor(payload);
  else if (action === "setProductVendor") data = await handleSetProductVendor(payload);
  else if (action === "markAttendance") data = await handleMarkAttendance(payload);
  else if (action === "editAttendancePunch") data = await handleEditAttendancePunch(payload);
  else if (action === "addCylinderEntry") data = await handleAddCylinderEntry(payload);
  else if (action === "updateCylinderPrice") { const price = Number(payload.price) || 0; if (price <= 0) throw new Error("Invalid price"); await setSetting("CylinderPrice", price); invalidate("cyl"); data = { price }; }
  else if (action === "addStaff") data = await handleAddStaff(payload);
  else if (action === "updateStaff") data = await handleUpdateStaff(payload);
  else if (action === "deleteStaff") data = await handleDeleteStaff(payload);
  else if (action === "runAutoPO") data = await runAutoPOForAll();
  else if (action === "checkAutoPOForItem") data = await checkAndCreateAutoPO(payload.itemName);
  else if (action === "heroAddUnit") data = await handleHeroAddUnit(payload);
  else if (action === "getItemRequests") data = await handleGetItemRequests(payload);
  else if (action === "addItemRequest") data = await handleAddItemRequest(payload);
  else if (action === "approveItemRequest") data = await handleApproveItemRequest(payload);
  else if (action === "rejectItemRequest") data = await handleRejectItemRequest(payload);
  else if (action === "getPetpoojaSales") data = await handleGetPetpoojaSales(payload);
  else if (action === "getPetpoojaRaw") data = await handleGetPetpoojaRaw(payload);
  else if (action === "ppSync") data = await handlePpSync(payload);
  else if (action === "uploadPhoto") data = { url: await uploadPhotoToDrive(payload.photoBase64, payload.userId || "photo", payload.name || "photo") };
  else data = { note: "Action not implemented yet: " + action };
  return data;
}

// =================== ROUTER ===================
app.all("/", async (req, res) => {
  const payload = { ...req.query, ...req.body };
  const action = payload.action;
  if (!action) return res.json({ ok: true, service: "Peetambra Bridge Running" });
  try {
    // 🔐 Login ke alawa har request par token zaroori; user token se hi maana jata hai
    const cronOk = action === "ppSync" && PP.SYNC_KEY && String(payload.key || "") === PP.SYNC_KEY;
    delete payload._uid;
    if (action !== "login" && !cronOk) {
      const me = await verifyToken(payload._token);
      payload._uid = String(me.User).trim();
      const role = String(me.Permission || "").trim();
      // khud ki attendance sirf khud ke naam par (offline queue / shared phone mein bhi sahi insaan)
      if (action === "markAttendance") { payload.userId = me.User; payload.name = me.Name; payload.designation = me.Designation; payload.shift = me["Shift Timing"]; }
      if (action === "bootstrap") { payload.userId = me.User; payload.showPasswords = ["Hero", "SuperAdmin"].includes(role); }
      // "kisne kiya" wale naam app ki jagah asli login se
      ["raisedBy", "enteredBy", "by", "editedBy"].forEach(k => { if (payload[k] !== undefined) payload[k] = me.Name; });
      if (payload.approvedBy !== undefined) payload.approvedBy = me.Name;
      // 🔐 kaun kya badal sakta hai (app ke buttons jaisa hi — ab server par bhi pakka)
      const readAct = /^get/.test(action) || action === "poll" || action === "bootstrap";
      if (!readAct && role === "Viewer") throw new Error("👁️ Ye View-only ID hai — kuch bhi edit / save / delete nahi kar sakte.");
      const allow = WRITE_ROLES[action];
      if (allow && !allow.includes(role)) throw new Error(`Ye kaam (${action}) sirf ${allow.join(" / ")} kar sakta hai.`);
    }
    delete payload._token;
    const isRead = /^get/.test(action) || action === "poll" || action === "login" || action === "bootstrap";
    // 👁️ Viewer (demo) ID: sirf dekhna — koi bhi edit/save/delete/upload server par hi block
    if (!isRead && (await roleOf(payload)) === "Viewer") throw new Error("👁️ Ye View-only ID hai — kuch bhi edit / save / delete nahi kar sakte.");
    const rid = (!isRead && payload._rid) ? (action + ":" + String(payload._rid)) : "";
    let data;
    if (rid) {
      let entry = ridStore.get(rid);
      if (!entry) {
        entry = { t: Date.now(), promise: dispatchAction(action, payload) };
        ridStore.set(rid, entry);
        entry.promise.catch(() => { if (ridStore.get(rid) === entry) ridStore.delete(rid); });
      } else console.log("Duplicate request blocked:", action, payload._rid);
      data = await entry.promise;
    } else data = await dispatchAction(action, payload);
    res.json({ ok: true, data });
  } catch (e) {
    console.error("Router error on", action, ":", e.message);
    res.json(e.auth ? { ok: false, error: e.message, auth: true } : { ok: false, error: e.message });
  }
});

app.get("/", (req, res) => res.json({ ok: true, service: "Peetambra Bridge Running" }));

const PORT = process.env.PORT || 10000;
app.listen(PORT, () => {
  console.log("🚀 Bridge running on port " + PORT);
  // Server start hote hi Product Master + Demand headers ready
  cached("products", readProducts).then(() => console.log("Product columns:", JSON.stringify(PCOL))).catch(e => console.error("Warmup:", e.message));
  ensureDemandHeaders();
  // 🆕 Petpooja: start par ek baar + har PP_POLL_MS (default 2 min) aaj ka sales sheet mein
  if (ppConfigured()) {
    console.log("Petpooja sync ON — restID " + PP.REST_ID + ", har " + Math.round(PP.POLL_MS / 1000) + " sec");
    setTimeout(ppTickSafe, 15000);
    setInterval(ppTickSafe, PP.POLL_MS).unref();
  } else console.log("Petpooja sync OFF — PP_APP_KEY / PP_APP_SECRET / PP_ACCESS_TOKEN / PP_REST_ID env set nahi hain");
});
