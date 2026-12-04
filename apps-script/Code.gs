/**
 * Tribrs · Lagos creator lineup: client review page
 * Votes, star ratings and comments are saved to this Google Sheet.
 * Setup: see SETUP.md. Deploy as Web app, Execute as: Me, Who has access: Anyone.
 */
const CREATORS = {
  "kvnghenry001": "Henry",
  "tobibakre": "Tobi Bakre",
  "k8henshaw": "Kate Henshaw",
  "kaffydance": "Kaffy",
  "giddy_fia": "Giddyfia",
  "ggbdancecrew": "GGB Dance Crew",
  "hourglassbodyfitness": "Hourglass Body Fitness",
  "kemenfitness": "Kemen",
  "damii_dave": "Dami",
  "thefitfoodie_a": "Aramide",
  "dayopius": "Dayo Pius",
  "bjmiah": "BJMIAH (Jerry Balogun)",
  "mayorfit": "Mayorfit",
  "mela_curves": "Mela Curves",
  "dollyphillips": "Dolly Phillips",
  "bodybyjane": "Jane Amuta (Body by Jane)",
  "bukkymajor_": "Bukkymajor",
  "bodybymaryu": "Mary Umoh",
  "ekorunnersclub": "Èkó Runners Club",
  "tabatafitfest": "Tabata FitFest",
  "shight-runningclub": "SHIGHT Running Club",
  "nutrifynigeria": "Nutrify Run Club"
};
const PROJECT = '_project';

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// JSON API used by the GitHub Pages copy of the page.
function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const a = Array.isArray(body.args) ? body.args : [];
    if (body.action === 'setDecision') return json_({ ok: true, data: setDecision(a[0], a[1], a[2], a[3]) });
    if (body.action === 'addComment') return json_({ ok: true, data: addComment(a[0], a[1], a[2]) });
    if (body.action === 'getState') return json_({ ok: true, data: getState() });
    return json_({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'state') {
    try { return json_({ ok: true, data: getState() }); }
    catch (err) { return json_({ ok: false, error: String(err && err.message || err) }); }
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Tribrs · Lagos creator lineup')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

function sheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  return sh;
}
const decisions_ = () => sheet_('Decisions', ['Creator ID', 'Creator', 'Decision', 'Stars', 'Set by', 'Updated']);
const comments_ = () => sheet_('Comments', ['Creator ID', 'About', 'Comment', 'From', 'Posted']);

// Keep text plain in the sheet: never let input start a formula.
function clean_(s, max) {
  s = String(s == null ? '' : s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
function plain_(s) { s = String(s == null ? '' : s); return s.charAt(0) === "'" ? s.slice(1) : s; }
function iso_(v) { return v instanceof Date ? v.toISOString() : String(v || ''); }

function getState() {
  const out = { decisions: {}, comments: [] };
  const d = decisions_().getDataRange().getValues().slice(1);
  d.forEach(r => { if (CREATORS[r[0]]) out.decisions[r[0]] = { v: String(r[2] || '').toLowerCase(), stars: Number(r[3]) || 0, n: plain_(r[4]), at: iso_(r[5]) }; });
  const c = comments_().getDataRange().getValues().slice(1);
  c.forEach(r => { if (r[0] && r[2]) out.comments.push({ c: String(r[0]), t: plain_(r[2]), n: plain_(r[3]), at: iso_(r[4]) }); });
  return out;
}

function setDecision(id, v, stars, name) {
  id = String(id);
  if (!CREATORS[id]) throw new Error('Unknown creator');
  v = String(v || '');
  if (['', 'approve', 'maybe', 'pass'].indexOf(v) < 0) throw new Error('Bad decision');
  stars = Math.max(0, Math.min(5, Math.round(Number(stars) || 0)));
  name = clean_(name, 60);
  if (!name) throw new Error('Name required');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = decisions_();
    const ids = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues().map(r => String(r[0]));
    const row = [id, CREATORS[id], v ? v.charAt(0).toUpperCase() + v.slice(1) : '', stars || '', name, new Date()];
    const i = ids.indexOf(id);
    if (i > 0) sh.getRange(i + 1, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
  } finally { lock.releaseLock(); }
  return true;
}

function addComment(target, text, name) {
  target = String(target);
  if (target !== PROJECT && !CREATORS[target]) throw new Error('Unknown target');
  text = clean_(text, 1000);
  name = clean_(name, 60);
  if (!text || !name) throw new Error('Comment and name required');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    comments_().appendRow([target, target === PROJECT ? 'Whole campaign' : CREATORS[target], text, name, new Date()]);
  } finally { lock.releaseLock(); }
  return true;
}
