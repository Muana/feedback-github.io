const SHEET_NAME = "Responses";
const ADMIN_PIN = "CHANGE-THIS-PIN";
const CLASS_CODES = ["CLASS-A", "CLASS-B"];
const TEACHERS = {"T1": {name: "Teacher One", lab: false}, "T2": {name: "Teacher Two", lab: true}};
const MIN_RESPONSES = 5;
const MIN_ATTENDANCE = 75;
const NQ = 41;
const SECTIONS = {A: [1, 6], B: [7, 14], C: [15, 20], D: [21, 28], E: [29, 34], F: [35, 41]};

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    const head = ["Timestamp", "Class", "Session", "Semester", "TeacherID", "Week", "Attendance"];
    for (let i = 1; i <= NQ; i++) head.push("Q" + i);
    head.push("Remarks");
    sh.appendRow(head);
  }
  return sh;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const p = JSON.parse(e.postData.contents);
    const T = TEACHERS[p.teacher];
    if (CLASS_CODES.indexOf(p.cls) < 0 || !T) return out_({ok: false});
    if (!Array.isArray(p.r) || p.r.length !== NQ) return out_({ok: false});
    if (!(Number(p.att) >= MIN_ATTENDANCE && Number(p.att) <= 100)) return out_({ok: false});
    const r = [];
    for (let i = 0; i < NQ; i++) {
      const isLab = i + 1 >= SECTIONS.E[0] && i + 1 <= SECTIONS.E[1];
      if (isLab && !T.lab) { r.push(""); continue; }
      const n = Number(p.r[i]);
      if (!(n >= 1 && n <= 5)) return out_({ok: false});
      r.push(n);
    }
    const row = [new Date(), p.cls, String(p.session || ""), String(p.sem || ""), p.teacher, String(p.wk || ""), Number(p.att)].concat(r);
    row.push(String(p.rem || "").slice(0, 600));
    getSheet_().appendRow(row);
    return out_({ok: true});
  } finally { lock.releaseLock(); }
}

function doGet(e) {
  if (!e.parameter || e.parameter.action !== "results") return out_({error: "Not found"});
  if (e.parameter.pin !== ADMIN_PIN) return out_({error: "Wrong PIN"});
  const data = getSheet_().getDataRange().getValues().slice(1);
  const teachers = Object.keys(TEACHERS).map(function (id) {
    const rows = data.filter(function (r) { return r[4] === id; });
    const name = TEACHERS[id].name;
    if (rows.length < MIN_RESPONSES) return {teacher: name, n: rows.length, hidden: true};
    const items = [];
    for (let q = 0; q < NQ; q++) {
      const vals = rows.map(function (r) { return r[7 + q]; }).filter(function (v) { return v !== ""; }).map(Number);
      items.push(vals.length ? vals.reduce(function (a, b) { return a + b; }, 0) / vals.length : null);
    }
    const sec = {};
    let all = [];
    Object.keys(SECTIONS).forEach(function (k) {
      const part = items.slice(SECTIONS[k][0] - 1, SECTIONS[k][1]).filter(function (v) { return v !== null; });
      sec[k] = part.length ? part.reduce(function (a, b) { return a + b; }, 0) / part.length : null;
      all = all.concat(part);
    });
    const overall = all.reduce(function (a, b) { return a + b; }, 0) / all.length;
    const remarks = shuffle_(rows.map(function (r) { return r[7 + NQ]; }).filter(String));
    return {teacher: name, n: rows.length, hidden: false, items: items, sec: sec, overall: overall, remarks: remarks};
  });
  return out_({min: MIN_RESPONSES, teachers: teachers});
}

function shuffle_(a) {
  for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); const t = a[i]; a[i] = a[j]; a[j] = t; }
  return a;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
