/**
 * Booking map → JSON for the room board.
 * Deploy: Extensions → Apps Script (from the booking-map sheet) → paste this → Deploy → New deployment
 *         → Web app, Execute as: Me, Who has access: Anyone → copy the /exec URL into SCRIPT_URL in index.html.
 */
const SHEET_ID = "1Ea1bH17heMyT8LHmT19-tthqGgQY5WcYphvMxoUC-jE";   // your synced copy of the booking map
const RANGE = "A8:M400";                 // header row (room letters) + one row per date

function doGet(e) {
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    if (e && e.parameter && e.parameter.wa) return json({ whatsapp: whatsappFor_(ss, String(e.parameter.wa)) });
    // the booking map only changes when the hourly copy runs, so it is kept for 5 minutes; activities are always read fresh
    return json({ sheets: sheetsCached_(ss), activities: readActivities_(ss), sync: readSync_(ss), settings: readSettings_(ss), arrivalMsgs: readArrivalMsgs_(ss), arrivalInfo: readArrivalInfo_(ss), balances: readBalances_(ss), log: readActivityLog_(ss), generatedAt: new Date().toISOString() });
  } catch (e) {
    return json({ error: String(e) });
  }
}

const CACHE_SECONDS = 300, CHUNK = 45000;   // the script cache holds at most 100 KB per entry
function sheetsCached_(ss) {
  const cache = CacheService.getScriptCache();
  try {
    const n = Number(cache.get("sheets:n")) || 0;
    if (n) {
      const keys = Array.from({ length: n }, (_, i) => "sheets:" + i), got = cache.getAll(keys);
      if (keys.every(k => got[k] != null)) return JSON.parse(keys.map(k => got[k]).join(""));
    }
  } catch (e) {}
  const sheets = readSheets_(ss);
  try {
    const s = JSON.stringify(sheets), parts = {};
    for (let i = 0; i * CHUNK < s.length; i++) parts["sheets:" + i] = s.slice(i * CHUNK, (i + 1) * CHUNK);
    cache.putAll(parts, CACHE_SECONDS);
    cache.put("sheets:n", String(Object.keys(parts).length), CACHE_SECONDS);
  } catch (e) {}
  return sheets;
}

function readSheets_(ss) {
  {
    const cutoff = new Date(Date.now() - 45 * 864e5);
    // Tabs named like "2026 2/2" (Jul–Dec, runs into Jan) and "2027 1/2" (Jan–Jun), oldest first.
    const tabs = ss.getSheets()
      .map(sh => ({ sh, m: sh.getName().trim().match(/^(20\d\d)\s+([12])\s*\/\s*2$/) }))
      .filter(t => t.m)
      .map(t => {
        const y = Number(t.m[1]), half = Number(t.m[2]);
        return { sh: t.sh, order: y * 2 + half, ends: half === 1 ? new Date(y, 6, 15) : new Date(y + 1, 0, 31) };
      })
      .filter(t => t.ends >= cutoff)
      .sort((a, b) => a.order - b.order);

    const sheets = tabs.map(({ sh }) => {
      const rng = sh.getRange(RANGE);
      const vals = rng.getDisplayValues();
      const bgs = rng.getBackgrounds();
      return {
        properties: { title: sh.getName(), sheetId: sh.getSheetId() },
        data: [{
          startRow: 7,
          rowData: vals.map((row, i) => ({
            values: row.map((v, j) => {
              const cell = {};
              if (v !== "") cell.formattedValue = v;
              const h = (bgs[i][j] || "").toLowerCase();
              if (h && h !== "#ffffff" && h !== "white") cell.userEnteredFormat = { backgroundColor: hexToRgb(h) };
              return cell;
            })
          }))
        }]
      };
    });
    return sheets;
  }
}

/* ---------- Activities checklist (the board's "Activities" section) ----------
 * Kept in an "Activities" tab of this spreadsheet: one row per guest stay and activity.
 * The board POSTs {key, code, done, guest} whenever a box is ticked or unticked.
 */
const ACT_TAB = "Activities";
const ACT_HEAD = ["Stay key", "Guest", "Activity", "Done", "Updated"];
const ACT_CODES = { SIB: "Sauna & ice bath", S: "Surfing", Y: "Yoga", M: "Massage", L: "Laundry" };

function actSheet_(ss) {
  let sh = ss.getSheetByName(ACT_TAB);
  if (!sh) { sh = ss.insertSheet(ACT_TAB); sh.getRange(1, 1, 1, ACT_HEAD.length).setValues([ACT_HEAD]); sh.setFrozenRows(1); }
  return sh;
}
function readActivities_(ss) {
  const sh = ss.getSheetByName(ACT_TAB);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, ACT_HEAD.length).getValues()
    .filter(r => r[0] && r[2])
    .map(r => ({ key: String(r[0]), code: codeOf_(r[2]), done: Number(r[3]) || 0 }));
}
function codeOf_(label) { const l = String(label); for (const k in ACT_CODES) if (k === l || ACT_CODES[k] === l) return k; return l; }

/* Every change is also written to an "Activity log" tab: when, who, guest, activity, +1/-1, total.
 * The board sends {id, key, code, delta, done, guest, by}. "delta" (+1 / -1) is applied to the saved count,
 * so two phones logging at the same moment both count. "id" makes a retried request count only once.
 * Older boards send only "done" (the new total); that still works.
 */
const LOG_TAB = "Activity log";
const LOG_HEAD = ["When", "Logged by", "Guest", "Activity", "Change", "Total after", "Stay key", "Entry id"];
// the last entries of the Activity log, for "who logged what" on the board
function readActivityLog_(ss) {
  const sh = ss.getSheetByName(LOG_TAB);
  if (!sh || sh.getLastRow() < 2) return [];
  const n = Math.min(500, sh.getLastRow() - 1);
  return sh.getRange(sh.getLastRow() - n + 1, 1, n, LOG_HEAD.length).getValues()
    .filter(r => r[0] && r[6])
    .map(r => ({ at: r[0] instanceof Date ? r[0].toISOString() : String(r[0]), by: String(r[1] || ""), guest: String(r[2] || ""),
      code: codeOf_(r[3]), delta: Number(r[4]) || 0, total: Number(r[5]) || 0, key: String(r[6]), id: String(r[7] || "") }));
}

function logSheet_(ss) {
  let sh = ss.getSheetByName(LOG_TAB);
  if (!sh) { sh = ss.insertSheet(LOG_TAB); sh.getRange(1, 1, 1, LOG_HEAD.length).setValues([LOG_HEAD]); sh.setFrozenRows(1); }
  return sh;
}
function alreadyLogged_(lg, id) {
  if (!id) return false;
  const last = lg.getLastRow();
  if (last < 2) return false;
  const n = Math.min(1000, last - 1);
  return lg.getRange(last - n + 1, 8, n, 1).getValues().some(r => String(r[0]) === id);
}

/* ---------- "Sync Bookinglayer" button ----------
 * The board POSTs {type: "sync", by}. A request is added to the "Sync requests" tab (only one waits at a time).
 * Claude's hourly scheduled task picks up a Waiting request, sets it to Running, syncs Bookinglayer,
 * then writes Done, the finish time and a one-line result.
 */
const SYNC_TAB = "Sync requests";
const SYNC_HEAD = ["Requested at", "Requested by", "Status", "Finished at", "Result"];

function syncSheet_(ss) {
  let sh = ss.getSheetByName(SYNC_TAB);
  if (!sh) { sh = ss.insertSheet(SYNC_TAB); sh.getRange(1, 1, 1, SYNC_HEAD.length).setValues([SYNC_HEAD]); sh.setFrozenRows(1); }
  return sh;
}
function readSync_(ss) {
  const sh = ss.getSheetByName(SYNC_TAB);
  if (!sh || sh.getLastRow() < 2) return [];
  const n = Math.min(5, sh.getLastRow() - 1);
  const iso = v => v instanceof Date ? v.toISOString() : String(v || "");
  return sh.getRange(sh.getLastRow() - n + 1, 1, n, SYNC_HEAD.length).getValues().reverse()
    .map(r => ({ at: iso(r[0]), by: String(r[1] || ""), status: String(r[2] || ""), done: iso(r[3]), result: String(r[4] || "") }));
}
function requestSync_(ss, by) {
  const sh = syncSheet_(ss);
  const open = readSync_(ss).find(r => r.status === "Waiting" || r.status === "Running");
  if (!open) sh.appendRow([new Date(), by || "", "Waiting", "", ""]);
  return json({ ok: true, already: !!open, sync: readSync_(ss) });
}

/* ---------- Board settings ----------
 * A "Settings" tab: Setting | Value | Updated | Updated by. For now only "yogaTeachers", the number added to
 * "Guests in house tonight" (− / + on that tile). The board POSTs {type: "settings", key, value, by}.
 */
const SET_TAB = "Settings";
const SET_HEAD = ["Setting", "Value", "Updated", "Updated by"];
const SET_ALLOWED = { yogaTeachers: { min: 0, max: 20, fallback: 2 } };

function readSettings_(ss) {
  const out = {};
  for (const k in SET_ALLOWED) out[k] = SET_ALLOWED[k].fallback;
  const sh = ss.getSheetByName(SET_TAB);
  if (!sh || sh.getLastRow() < 2) return out;
  for (const r of sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues()) {
    const k = String(r[0] || "").trim(), d = SET_ALLOWED[k], n = Number(r[1]);
    if (d && r[1] !== "" && isFinite(n)) out[k] = Math.max(d.min, Math.min(d.max, Math.round(n)));
  }
  return out;
}
function saveSetting_(ss, b) {
  const k = String(b.key || ""), d = SET_ALLOWED[k], n = Number(b.value);
  if (!d || !isFinite(n)) return json({ error: "bad setting" });
  const value = Math.max(d.min, Math.min(d.max, Math.round(n)));
  let sh = ss.getSheetByName(SET_TAB);
  if (!sh) { sh = ss.insertSheet(SET_TAB); sh.getRange(1, 1, 1, SET_HEAD.length).setValues([SET_HEAD]); sh.setFrozenRows(1); }
  const n0 = Math.max(0, sh.getLastRow() - 1);
  const keys = n0 ? sh.getRange(2, 1, n0, 1).getValues().map(r => String(r[0]).trim()) : [];
  const i = keys.indexOf(k), row = [k, value, new Date(), String(b.by || "").slice(0, 60)];
  if (i >= 0) sh.getRange(i + 2, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
  return json({ ok: true, settings: readSettings_(ss) });
}

/* ---------- Messages for tomorrow's arrivals ----------
 * The board writes a row each time a pre-arrival WhatsApp message is opened ("Opened") or marked "Not sent":
 * When | Booking | Guest | Message | By | Status. The board shows the latest row per booking.
 */
const AM_TAB = "Arrival messages";
const AM_HEAD = ["When", "Booking", "Guest", "Message", "By", "Status"];
const AM_KINDS = { airport: "Airport pick-up", gl: "GL pick-up", notime: "Pick-up, no time yet", none: "No transfer" };

function readArrivalMsgs_(ss) {
  const sh = ss.getSheetByName(AM_TAB);
  if (!sh || sh.getLastRow() < 2) return [];
  const n = Math.min(300, sh.getLastRow() - 1), inv = {};
  for (const k in AM_KINDS) inv[AM_KINDS[k]] = k;
  return sh.getRange(sh.getLastRow() - n + 1, 1, n, AM_HEAD.length).getValues().map(r => ({
    at: r[0] instanceof Date ? r[0].toISOString() : String(r[0] || ""), bk: String(r[1] || ""),
    kind: inv[String(r[3])] || String(r[3] || ""), by: String(r[4] || ""), status: String(r[5] || "")
  })).filter(x => x.bk);
}
function saveArrivalMsg_(ss, b) {
  const bk = String(b.bk || "").trim(), status = b.status === "Not sent" ? "Not sent" : "Opened";
  if (!/^\d{3,5}$/.test(bk)) return json({ error: "bad booking" });
  let sh = ss.getSheetByName(AM_TAB);
  if (!sh) { sh = ss.insertSheet(AM_TAB); sh.getRange(1, 1, 1, AM_HEAD.length).setValues([AM_HEAD]); sh.setFrozenRows(1); }
  sh.appendRow([new Date(), "'" + bk, String(b.guest || "").slice(0, 80), AM_KINDS[b.kind] || "", String(b.by || "").slice(0, 60), status]);
  return json({ ok: true, arrivalMsgs: readArrivalMsgs_(ss) });
}

/* ---------- Arrival info from Bookinglayer ----------
 * Filled by the nightly task: Booking # | Arrival date | Guest | Pick-up in Bookinglayer (Airport / GL / None) |
 * Flight | Arrival time | Transfer comments | Checked. The board's arrival messages use it before the sheet's notes.
 */
const AI_TAB = "Arrival info";
function readArrivalInfo_(ss) {
  const sh = ss.getSheetByName(AI_TAB), out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  for (const r of sh.getRange(2, 1, sh.getLastRow() - 1, 8).getDisplayValues()) {
    const raw = String(r[0] || "").trim().replace(/^\d{4}-/, "");
    if (!/^\d+$/.test(raw)) continue;
    out[raw.padStart(4, "0")] = { date: r[1], pick: r[3], flight: r[4], time: r[5], comments: String(r[6] || "").slice(0, 300), checked: r[7] };   // later rows win
  }
  return out;
}

/* ---------- Balances from Bookinglayer ----------
 * Filled by the nightly task: Booking # | Booker | Status | Total (EUR) | Due (EUR) | Items in Bookinglayer ("S:3; SIB:1") | Checked.
 */
const BAL_TAB = "Balances";
function readBalances_(ss) {
  const sh = ss.getSheetByName(BAL_TAB), out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  const num = v => { const n = Number(String(v).replace(/[^\d.\-]/g, "")); return String(v).trim() === "" || !isFinite(n) ? null : n; };
  for (const r of sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(7, Math.min(9, sh.getLastColumn()))).getDisplayValues()) {
    const raw = String(r[0] || "").trim().replace(/^\d{4}-/, "");
    if (!/^\d+$/.test(raw)) continue;
    const items = {};
    String(r[5] || "").split(/[;,]/).forEach(p => { const m = p.trim().match(/^([A-Z]{1,3})\s*[:x×]\s*(\d+)$/); if (m) items[m[1]] = (items[m[1]] || 0) + Number(m[2]); });
    const due = num(r[4]);
    // add-ons billed in Bookinglayer, "Surf lesson|2|56.00; Airport Pick Up|1|25.00"
    const addons = String(r[7] || "").split(";").map(p => p.split("|").map(x => x.trim())).filter(p => p.length === 3 && p[0])
      .map(p => ({ name: p[0], qty: Number(p[1]) || 1, amount: Number(p[2]) || 0 }));
    // the portal link signs the guest in, so it is only sent while there is something left to pay
    const portal = due !== null && due >= 1 && /^https:\/\/bookings\.surfnyogasiargao\.com\//.test(String(r[8] || "")) ? String(r[8]).trim() : "";
    out[raw.padStart(4, "0")] = { booker: r[1], status: r[2], total: num(r[3]), due: due, items: items, checked: r[6], addons: addons, portal: portal };   // later rows win
  }
  return out;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const b = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    if (b.type === "sync") return requestSync_(SpreadsheetApp.openById(SHEET_ID), String(b.by || "").slice(0, 60));
    if (b.type === "settings") return saveSetting_(SpreadsheetApp.openById(SHEET_ID), b);
    if (b.type === "arrivalmsg") return saveArrivalMsg_(SpreadsheetApp.openById(SHEET_ID), b);
    const key = String(b.key || "").slice(0, 120), code = String(b.code || "");
    const id = String(b.id || "").slice(0, 120), by = String(b.by || "").slice(0, 60);
    if (!key || !ACT_CODES[code]) return json({ error: "bad request" });
    const ss = SpreadsheetApp.openById(SHEET_ID), sh = actSheet_(ss), lg = logSheet_(ss);
    if (alreadyLogged_(lg, id)) return json({ ok: true, repeated: true, activities: readActivities_(ss) });
    const n = Math.max(0, sh.getLastRow() - 1);
    const rows = n ? sh.getRange(2, 1, n, 4).getValues() : [];
    const i = rows.findIndex(r => String(r[0]) === key && codeOf_(r[2]) === code);
    const before = i >= 0 ? (Number(rows[i][3]) || 0) : 0;
    const hasDelta = b.delta !== undefined && b.delta !== null && b.delta !== "";
    const done = Math.max(0, Math.min(50, hasDelta ? before + Math.round(Number(b.delta) || 0) : Math.round(Number(b.done) || 0)));
    const guest = String(b.guest || (i >= 0 ? sh.getRange(i + 2, 2).getValue() : "") || "").slice(0, 80);
    const row = [key, guest, ACT_CODES[code], done, new Date()];
    if (i >= 0) sh.getRange(i + 2, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
    if (done !== before) lg.appendRow([new Date(), by, guest, ACT_CODES[code], done - before, done, key, id]);
    return json({ ok: true, activities: readActivities_(ss) });
  } catch (err) {
    return json({ error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function hexToRgb(h) {
  const n = parseInt(h.replace("#", "").slice(0, 6), 16);
  return { red: ((n >> 16) & 255) / 255, green: ((n >> 8) & 255) / 255, blue: (n & 255) / 255 };
}
function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- WhatsApp buttons for arriving guests ----------
 * GET ?wa=0242,0250 returns {whatsapp: {"0242": "4917...", ...}}: the booker's phone digits from the
 * "Guest phones" tab, ONLY for bookings whose name cell "(0242)" is on a date from today to 6 days ahead
 * (Asia/Manila). Every other booking number gets nothing, so the public board can't list all guests' phones.
 */
const MON3 = ["jan","feb","mar","apr","may","jun","jul","aug","sep","oct","nov","dec"];
function arrivingSoon_(sheets) {
  const t = Utilities.formatDate(new Date(), "Asia/Manila", "yyyy-MM-dd").split("-").map(Number);
  const today = Math.round(Date.UTC(t[0], t[1] - 1, t[2]) / 864e5), out = {};
  for (const sh of sheets || []) {
    let year = Number(((sh.properties && sh.properties.title) || "").match(/20\d\d/)) || t[0], last = -1;
    for (const block of sh.data || []) for (const row of block.rowData || []) {
      const v = (row.values || []).map(c => String((c && c.formattedValue) || ""));
      const m = (v[0] || "").trim().match(/^([A-Za-zé]{3})[a-zé]*\.?\s+(\d{1,2})$/);
      if (!m) continue;
      const mi = MON3.indexOf(m[1].toLowerCase().replace("é", "e"));
      if (mi < 0) continue;
      if (last >= 0 && mi < last) year++;
      last = mi;
      const day = Math.round(Date.UTC(year, mi, Number(m[2])) / 864e5);
      if (day < today || day > today + 6) continue;
      for (const cell of v) for (const b of cell.matchAll(/\((\d{3,5})\)/g)) out[b[1]] = true;
    }
  }
  return out;
}
function whatsappFor_(ss, list) {
  const want = list.split(",").map(x => x.trim()).filter(x => /^\d{3,5}$/.test(x)).slice(0, 30);
  if (!want.length) return {};
  const soon = arrivingSoon_(sheetsCached_(ss)), sh = ss.getSheetByName("Guest phones"), out = {};
  // guests with a balance to pay also get their number (for the payment message)
  const bal = readBalances_(ss);
  for (const k in bal) if (bal[k].due !== null && bal[k].due >= 1) soon[k] = true;
  if (!sh || sh.getLastRow() < 1) return out;
  for (const r of sh.getRange(1, 1, sh.getLastRow(), 4).getDisplayValues()) {
    // col A is "298", col B is "2026-0298": use B when present, and pad to 4 digits like "(0298)" on the map
    const raw = String(r[1] || r[0] || "").trim().replace(/^\d{4}-/, ""), bk = /^\d+$/.test(raw) ? raw.padStart(4, "0") : raw, digits = String(r[3] || "").replace(/[^\d]/g, "");
    if (want.includes(bk) && soon[bk] && digits.length >= 7) out[bk] = digits;
  }
  return out;
}
