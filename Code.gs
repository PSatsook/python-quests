/**
 * Python Quest: scoreboard backend (Google Apps Script)
 * วิธีติดตั้งดูใน README.md
 *
 * ชีตที่ใช้:
 *   Progress  หนึ่งแถวต่อนักศึกษา (คะแนนแต่ละเกาะ, ดาว, ความคืบหน้า)
 *   Roster    รายชื่อรหัสนิสิตที่อนุญาต ถ้าเว้นว่าง ใครก็ลงทะเบียนได้
 */

const CHAPTERS = {"ch2": {"num": 2, "slides": 12, "quizMax": 160}, "ch3": {"num": 3, "slides": 11, "quizMax": 170}, "ch4": {"num": 4, "slides": 12, "quizMax": 175}, "ch5": {"num": 5, "slides": 11, "quizMax": 170}, "ch6": {"num": 6, "slides": 12, "quizMax": 170}, "ch7": {"num": 7, "slides": 12, "quizMax": 165}, "ch8": {"num": 8, "slides": 13, "quizMax": 175}, "ch9": {"num": 9, "slides": 13, "quizMax": 170}};
const PROGRESS = "Progress";
const ROSTER = "Roster";
const CH_IDS = Object.keys(CHAPTERS);
const HEAD = ["student_id", "nickname", "pin_hash", "total"].concat(CH_IDS).concat(["stars", "save_json", "created", "updated"]);
const COL = {};
HEAD.forEach(function (h, i) { COL[h] = i + 1; });

/** รันครั้งแรกครั้งเดียวจากเมนู Run เพื่อสร้างชีตและอนุญาตสิทธิ์ */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const p = ss.getSheetByName(PROGRESS) || ss.insertSheet(PROGRESS);
  if (p.getLastRow() === 0) p.appendRow(HEAD);
  p.setFrozenRows(1);
  p.getRange("A:A").setNumberFormat("@");
  const r = ss.getSheetByName(ROSTER) || ss.insertSheet(ROSTER);
  if (r.getLastRow() === 0) r.appendRow(["student_id", "name (optional)"]);
  r.setFrozenRows(1);
  r.getRange("A:A").setNumberFormat("@");
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty("SALT")) props.setProperty("SALT", Utilities.getUuid());
}

function doGet() {
  return out({ ok: true, app: "python-quest" });
}

function doPost(e) {
  let req;
  try {
    req = JSON.parse(e.postData.contents);
  } catch (err) {
    return out({ ok: false, error: "bad_request" });
  }
  try {
    if (req.action === "register") return out(register(req));
    if (req.action === "login") return out(login(req));
    if (req.action === "save") return out(saveProgress(req));
    if (req.action === "board") return out(board(req));
    if (req.action === "ping") return out({ ok: true });
    return out({ ok: false, error: "unknown_action" });
  } catch (err) {
    return out({ ok: false, error: "server", detail: String(err) });
  }
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- validation ---------- */
function cleanId(id) {
  id = String(id == null ? "" : id).trim();
  return /^[A-Za-z0-9]{4,15}$/.test(id) ? id : null;
}
function cleanPin(pin) {
  pin = String(pin == null ? "" : pin).trim();
  return /^\d{4}$/.test(pin) ? pin : null;
}
function cleanNick(nick) {
  nick = String(nick == null ? "" : nick).replace(/[\u0000-\u001f<>]/g, "").trim();
  return nick.length >= 1 && nick.length <= 20 ? nick : null;
}
function hashPin(id, pin) {
  const salt = PropertiesService.getScriptProperties().getProperty("SALT") || "";
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + "|" + id + "|" + pin, Utilities.Charset.UTF_8);
  return bytes.map(function (b) { return ("0" + ((b + 256) % 256).toString(16)).slice(-2); }).join("");
}

/* ---------- sheet helpers ---------- */
function progressSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(PROGRESS)) setup();
  return ss.getSheetByName(PROGRESS);
}
function findRow(sheet, id) {
  const n = sheet.getLastRow();
  if (n < 2) return -1;
  const ids = sheet.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]).trim() === id) return i + 2;
  return -1;
}
function rosterAllows(id) {
  const r = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ROSTER);
  if (!r || r.getLastRow() < 2) return true;
  const ids = r.getRange(2, 1, r.getLastRow() - 1, 1).getValues()
    .map(function (x) { return String(x[0]).trim(); })
    .filter(function (x) { return x !== ""; });
  return ids.length === 0 || ids.indexOf(id) >= 0;
}
function withLock(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false, error: "busy" };
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ---------- scores (same rules as the game) ---------- */
function freshSave() {
  return { xp: 0, done: {}, front: {}, mx: {}, mxp: {}, best: {} };
}
function mergeSave(a, b) {
  a = a || freshSave(); b = b || freshSave();
  const m = { xp: Math.max(Number(a.xp) || 0, Number(b.xp) || 0), done: {}, front: {}, mx: {}, mxp: {}, best: {} };
  [a, b].forEach(function (s) {
    Object.keys(s.done || {}).forEach(function (k) { m.done[k] = { stars: Math.max(Number((s.done[k] || {}).stars) || 0, (m.done[k] || {}).stars || 0) }; });
    Object.keys(s.front || {}).forEach(function (k) { m.front[k] = Math.max(Number(s.front[k]) || 0, m.front[k] || 0); });
    Object.keys(s.mx || {}).forEach(function (k) { if (s.mx[k]) m.mx[k] = true; });
    Object.keys(s.mxp || {}).forEach(function (k) { m.mxp[k] = Math.max(Number(s.mxp[k]) || 0, m.mxp[k] || 0); });
    Object.keys(s.best || {}).forEach(function (k) { m.best[k] = Math.max(Number(s.best[k]) || 0, m.best[k] || 0); });
  });
  return m;
}
function scoresOf(s) {
  const per = {};
  let total = 0;
  CH_IDS.forEach(function (ch) {
    const c = CHAPTERS[ch];
    let missions = 0;
    for (let i = 0; i < c.slides; i++) missions += Math.max(0, Math.min(10, Number((s.mxp || {})[ch + ":" + i]) || 0));
    const quiz = Math.max(0, Math.min(c.quizMax, Number((s.best || {})[ch]) || 0));
    per[ch] = missions + quiz;
    total += per[ch];
  });
  const stars = CH_IDS.map(function (ch) { return Math.max(0, Math.min(3, Number(((s.done || {})[ch] || {}).stars) || 0)); });
  return { per: per, total: total, stars: stars };
}

/* ---------- actions ---------- */
function register(req) {
  const id = cleanId(req.id), pin = cleanPin(req.pin), nick = cleanNick(req.nickname);
  if (!id) return { ok: false, error: "bad_id" };
  if (!pin) return { ok: false, error: "bad_pin" };
  if (!nick) return { ok: false, error: "bad_nick" };
  if (!rosterAllows(id)) return { ok: false, error: "not_in_roster" };
  return withLock(function () {
    const sheet = progressSheet();
    if (findRow(sheet, id) > 0) return { ok: false, error: "exists" };
    const now = new Date();
    const row = [id, nick, hashPin(id, pin), 0].concat(CH_IDS.map(function () { return 0; }))
      .concat([CH_IDS.map(function () { return 0; }).join(","), JSON.stringify(freshSave()), now, now]);
    sheet.appendRow(row);
    return { ok: true, nickname: nick };
  });
}

function login(req) {
  const id = cleanId(req.id), pin = cleanPin(req.pin);
  if (!id || !pin) return { ok: false, error: "bad_login" };
  return withLock(function () {
    const sheet = progressSheet();
    const r = findRow(sheet, id);
    if (r < 0) return { ok: false, error: "not_found" };
    const vals = sheet.getRange(r, 1, 1, HEAD.length).getValues()[0];
    const stored = String(vals[COL.pin_hash - 1] || "");
    if (stored === "") sheet.getRange(r, COL.pin_hash).setValue(hashPin(id, pin)); // teacher cleared the PIN: the next PIN becomes the new one
    else if (stored !== hashPin(id, pin)) return { ok: false, error: "bad_pin" };
    let save = freshSave();
    try { save = JSON.parse(vals[COL.save_json - 1] || "{}"); } catch (err) {}
    return { ok: true, nickname: String(vals[COL.nickname - 1]), save: save };
  });
}

function saveProgress(req) {
  const id = cleanId(req.id), pin = cleanPin(req.pin);
  if (!id || !pin) return { ok: false, error: "bad_login" };
  if (!req.save || typeof req.save !== "object") return { ok: false, error: "bad_save" };
  if (JSON.stringify(req.save).length > 40000) return { ok: false, error: "too_large" };
  return withLock(function () {
    const sheet = progressSheet();
    const r = findRow(sheet, id);
    if (r < 0) return { ok: false, error: "not_found" };
    const vals = sheet.getRange(r, 1, 1, HEAD.length).getValues()[0];
    if (String(vals[COL.pin_hash - 1] || "") !== hashPin(id, pin)) return { ok: false, error: "bad_pin" };
    let stored = freshSave();
    try { stored = JSON.parse(vals[COL.save_json - 1] || "{}"); } catch (err) {}
    const merged = mergeSave(stored, req.save);
    const sc = scoresOf(merged);
    const row = vals.slice();
    row[COL.total - 1] = sc.total;
    CH_IDS.forEach(function (ch) { row[COL[ch] - 1] = sc.per[ch]; });
    row[COL.stars - 1] = sc.stars.join(",");
    row[COL.save_json - 1] = JSON.stringify(merged);
    row[COL.updated - 1] = new Date();
    sheet.getRange(r, 1, 1, HEAD.length).setValues([row]);
    return { ok: true, save: merged, scores: sc };
  });
}

function board(req) {
  const me = cleanId(req.id);
  const sheet = progressSheet();
  const n = sheet.getLastRow();
  const rows = n < 2 ? [] : sheet.getRange(2, 1, n - 1, HEAD.length).getValues();
  const people = rows.filter(function (v) { return String(v[0]).trim() !== ""; }).map(function (v) {
    const stars = String(v[COL.stars - 1] || "").split(",").map(Number);
    const per = {};
    CH_IDS.forEach(function (ch, i) { per[ch] = { score: Number(v[COL[ch] - 1]) || 0, stars: stars[i] || 0 }; });
    return { id: String(v[0]).trim(), nick: String(v[COL.nickname - 1]), total: Number(v[COL.total - 1]) || 0, per: per, updated: new Date(v[COL.updated - 1]).getTime() || 0 };
  });
  function rank(list, scoreOf, starsOf) {
    const sorted = list.filter(function (p) { return scoreOf(p) > 0; })
      .sort(function (a, b) { return scoreOf(b) - scoreOf(a) || a.updated - b.updated; });
    let lastScore = null, lastRank = 0;
    return sorted.map(function (p, i) {
      const s = scoreOf(p);
      if (s !== lastScore) { lastRank = i + 1; lastScore = s; }
      return { rank: lastRank, nick: p.nick, score: s, stars: starsOf(p), me: p.id === me };
    }).filter(function (e, i) { return i < 100 || e.me; });
  }
  const chapters = {};
  CH_IDS.forEach(function (ch) {
    chapters[ch] = rank(people, function (p) { return p.per[ch].score; }, function (p) { return p.per[ch].stars; });
  });
  const total = rank(people, function (p) { return p.total; }, function (p) {
    return CH_IDS.reduce(function (a, ch) { return a + p.per[ch].stars; }, 0);
  });
  return { ok: true, chapters: chapters, total: total, players: people.length, at: new Date().getTime() };
}
