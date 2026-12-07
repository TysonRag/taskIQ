/**
 * Impactful FocusIQ – shared backend (Google Apps Script)
 * Stores the team task register in this Google Sheet, sends the daily alerts
 * and the weekly digest, and (optionally) holds the team's Gemini key so
 * colleagues do not need their own.
 *
 * Script properties (Project Settings > Script properties):
 *   TEAM_TOKEN      – access code everyone types into FocusIQ Settings (required)
 *   GEMINI_API_KEY  – optional; lets FocusIQ use the AI without a key in each browser
 *   APP_URL         – optional; the GitHub Pages link, added to emails
 */
var STATE_SHEET = 'State', TASK_SHEET = 'Tasks', PEOPLE_SHEET = 'People', PRIO_SHEET = 'Priorities';
var CHUNK = 45000;

function props_() { return PropertiesService.getScriptProperties(); }
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function authOk_(token) { var t = props_().getProperty('TEAM_TOKEN'); return !t || token === t; }

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (!authOk_(p.token)) return out_({ ok: false, error: 'Wrong team access code' });
  if (p.action === 'load') return out_({ ok: true, state: loadState_() });
  return out_({ ok: true, app: 'FocusIQ backend', time: new Date().toISOString() });
}

function doPost(e) {
  var body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'Bad request' }); }
  if (!authOk_(body.token)) return out_({ ok: false, error: 'Wrong team access code' });
  try {
    switch (body.action) {
      case 'save':
        var lock = LockService.getScriptLock(); lock.waitLock(20000);
        try { var merged = merge_(loadState_(), body.state || {}); saveState_(merged); return out_({ ok: true, state: merged }); }
        finally { lock.releaseLock(); }
      case 'ai': return out_(aiProxy_(body.prompt, body.model));
      case 'sendDigest': return out_({ ok: true, sent: weeklyDigest() });
      case 'sendAlerts': return out_({ ok: true, sent: dailyAlerts() });
      default: return out_({ ok: false, error: 'Unknown action' });
    }
  } catch (err) { return out_({ ok: false, error: String(err.message || err) }); }
}

/* ---------- storage ---------- */
function emptyState_() { return { version: 1, people: [], priorities: [], tasks: [], notifications: [], audit: [], settings: {} }; }
function loadState_() {
  var sh = ss_().getSheetByName(STATE_SHEET);
  if (!sh || sh.getLastRow() === 0) return emptyState_();
  var vals = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(function (r) { return r[0]; }).join('');
  try { var s = JSON.parse(vals); delete s.aiKey; return s; } catch (e) { return emptyState_(); }
}
function saveState_(state) {
  var ss = ss_();
  var sh = ss.getSheetByName(STATE_SHEET) || ss.insertSheet(STATE_SHEET);
  var json = JSON.stringify(state), rows = [];
  for (var i = 0; i < json.length; i += CHUNK) rows.push([json.substr(i, CHUNK)]);
  sh.clearContents();
  if (rows.length) sh.getRange(1, 1, rows.length, 1).setValues(rows);
  writeReadable_(state);
}
function mergeArr_(a, b) {
  var m = {};
  (a || []).forEach(function (x) { m[x.id] = x; });
  (b || []).forEach(function (x) { var l = m[x.id]; if (!l || String(x.updatedAt || '') > String(l.updatedAt || '')) m[x.id] = x; });
  return Object.keys(m).map(function (k) { return m[k]; });
}
function merge_(server, client) {
  var s = emptyState_();
  ['people', 'priorities', 'tasks', 'notifications', 'audit'].forEach(function (k) { s[k] = mergeArr_(server[k], client[k]); });
  s.tasks.sort(function (a, b) { return String(a.ref).localeCompare(String(b.ref)); });
  s.notifications.sort(function (a, b) { return String(b.at).localeCompare(String(a.at)); });
  s.notifications = s.notifications.slice(0, 1500);
  s.audit.sort(function (a, b) { return String(b.at).localeCompare(String(a.at)); });
  s.audit = s.audit.slice(0, 3000);
  var ss = server.settings || {}, cs = client.settings || {};
  s.settings = String(cs.updatedAt || '') > String(ss.updatedAt || '') ? cs : ss;
  s.demo = !!client.demo && !!server.demo;
  s.updatedAt = new Date().toISOString();
  return s;
}
function writeReadable_(state) {
  var ss = ss_();
  function put(name, header, rows) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.clearContents();
    sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold').setBackground('#283572').setFontColor('#ffffff');
    if (rows.length) sh.getRange(2, 1, rows.length, header.length).setValues(rows);
    sh.setFrozenRows(1);
  }
  var P = {}; live_(state.people).forEach(function (p) { P[p.id] = p; });
  var R = {}; live_(state.priorities).forEach(function (p) { R[p.id] = p; });
  put(TASK_SHEET, ['Ref', 'Title', 'Owner', 'Status', 'Priority', 'Impact', 'Effort', 'Focus score', 'Created', 'Due', 'Completed', 'Days open', 'Source', 'Comments'],
    live_(state.tasks).map(function (t) {
      return [t.ref, t.title, (P[t.ownerId] || {}).name || '', t.status, (R[t.priorityId] || {}).name || '', t.impact, t.effort, isOpen_(t) ? score_(t, state) : '',
        String(t.createdAt).slice(0, 10), t.dueDate || '', t.completedAt ? String(t.completedAt).slice(0, 10) : '', age_(t), (t.source || {}).name || '', (t.comments || []).length];
    }));
  put(PEOPLE_SHEET, ['Name', 'Email', 'Role', 'Capacity'], live_(state.people).map(function (p) { return [p.name, p.email || '', p.role || '', p.capacity || '']; }));
  put(PRIO_SHEET, ['Priority', 'Weight', 'Active', 'Description'], live_(state.priorities).map(function (p) { return [p.name, p.weight, p.active !== false, p.description || '']; }));
}

/* ---------- scoring (same rules as the app) ---------- */
function tz_() { return Session.getScriptTimeZone() || 'Africa/Johannesburg'; }
function today_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'); }
function days_(a, b) { return Math.round((Date.parse(String(b).slice(0, 10) + 'T00:00:00Z') - Date.parse(String(a).slice(0, 10) + 'T00:00:00Z')) / 86400000); }
function live_(a) { return (a || []).filter(function (x) { return !x.deleted; }); }
function isOpen_(t) { return t.status !== 'Done' && !t.deleted; }
function age_(t) { return Math.max(0, days_(String(t.createdAt).slice(0, 10), t.status === 'Done' && t.completedAt ? String(t.completedAt).slice(0, 10) : today_())); }
function dueIn_(t) { return t.dueDate ? days_(today_(), t.dueDate) : null; }
function score_(t, s) {
  var p = live_(s.priorities).filter(function (x) { return x.id === t.priorityId; })[0];
  var w = p && p.active !== false ? (+p.weight || 1) : 1, d = dueIn_(t);
  var u = d == null ? 1 : d < 0 ? 1.5 : d <= 3 ? 1.35 : d <= 7 ? 1.2 : d <= 14 ? 1.1 : 1;
  return Math.round((+t.impact || 3) * w * u / Math.sqrt(+t.effort || 3) * 10) / 10;
}
function settings_(s) {
  var d = { staleDays: 20, reminderDays: [7, 3, 1], escalateDays: 7, vitalShare: 20, digestDay: 'Monday', digestHour: 7, leaderEmail: '' };
  var x = s.settings || {}; Object.keys(x).forEach(function (k) { d[k] = x[k]; }); return d;
}
function weekKey_() { var d = new Date(today_() + 'T00:00:00Z'); var day = (d.getUTCDay() + 6) % 7; d.setUTCDate(d.getUTCDate() - day); return d.toISOString().slice(0, 10); }

/* ---------- alert engine (same keys as the app, so nothing is duplicated) ---------- */
function notify_(s, toId, type, t, text, key) {
  if (!toId) return;
  if (s.notifications.some(function (n) { return n.key === key && n.toId === toId; })) return;
  var now = new Date().toISOString();
  s.notifications.unshift({ id: 'n_' + Utilities.getUuid().slice(0, 12), key: key, toId: toId, type: type, taskId: t ? t.id : null, text: text, at: now, read: false, emailed: false, updatedAt: now });
}
function runEngine_(s) {
  var cfg = settings_(s), wk = weekKey_();
  var P = {}; live_(s.people).forEach(function (p) { P[p.id] = p; });
  live_(s.tasks).filter(isOpen_).forEach(function (t) {
    if (!t.ownerId || t.status === 'Deferred') return;
    var d = dueIn_(t);
    if (d != null) {
      if (d < 0) {
        notify_(s, t.ownerId, 'overdue', t, t.ref + ' "' + t.title + '" is overdue by ' + (-d) + ' day(s).', 'overdue:' + t.id + ':' + wk);
        if (-d >= cfg.escalateDays && t.createdBy && t.createdBy !== t.ownerId) notify_(s, t.createdBy, 'escalation', t, 'Escalation: ' + t.ref + ' owned by ' + ((P[t.ownerId] || {}).name || '?') + ' is ' + (-d) + ' days overdue.', 'esc:' + t.id + ':' + wk);
      } else if (d === 0 || cfg.reminderDays.indexOf(d) >= 0) {
        notify_(s, t.ownerId, 'due', t, t.ref + ' "' + t.title + '" is due ' + (d === 0 ? 'today' : 'in ' + d + ' day(s)') + ' (' + t.dueDate + ').', 'due:' + t.id + ':' + t.dueDate + ':' + d);
      }
    }
    var a = age_(t);
    if (a >= cfg.staleDays) {
      var b = Math.floor((a - cfg.staleDays) / 7);
      notify_(s, t.ownerId, 'stale', t, t.ref + ' "' + t.title + '" has been open for ' + a + ' days. Close it, re-plan it or defer it.', 'stale:' + t.id + ':' + b);
      if (t.createdBy && t.createdBy !== t.ownerId) notify_(s, t.createdBy, 'stale', t, t.ref + ' (owner ' + ((P[t.ownerId] || {}).name || '?') + ') has been open for ' + a + ' days.', 'stale:' + t.id + ':' + b);
    }
  });
}

/* ---------- emails ---------- */
function shell_(title, inner) {
  var url = props_().getProperty('APP_URL');
  return '<div style="font-family:Open Sans,Segoe UI,Arial,sans-serif;max-width:640px;margin:auto;color:#1c2340">' +
    '<div style="background:#283572;color:#fff;padding:16px 20px;border-radius:10px 10px 0 0"><b style="font-size:18px">Focus<span style="color:#ffcc00">IQ</span></b><div style="font-size:12px;opacity:.85">Impactful · Powered by LRMG</div></div>' +
    '<div style="border:1px solid #e1e5ef;border-top:4px solid #00a29a;padding:18px 20px;border-radius:0 0 10px 10px"><h2 style="color:#283572;font-size:17px;margin:0 0 10px">' + title + '</h2>' + inner +
    (url ? '<p style="margin-top:18px"><a href="' + url + '" style="background:#00a29a;color:#fff;padding:9px 16px;border-radius:8px;text-decoration:none;font-weight:600">Open FocusIQ</a></p>' : '') +
    '<p style="font-size:11px;color:#667092;margin-top:16px">Update a task by commenting in FocusIQ, e.g. /done, /due Friday, /assign Noel, or @mention a colleague.</p></div></div>';
}
function esc_(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
function list_(title, color, arr) {
  if (!arr.length) return '';
  return '<h3 style="font-size:13px;color:' + color + ';margin:14px 0 4px;text-transform:uppercase">' + title + ' (' + arr.length + ')</h3><table style="width:100%;border-collapse:collapse;font-size:13px">' +
    arr.map(function (t) { return '<tr><td style="padding:5px 6px;border-bottom:1px solid #eef0f5;color:#3459a4;font-weight:700;white-space:nowrap">' + t.ref + '</td><td style="padding:5px 6px;border-bottom:1px solid #eef0f5">' + esc_(t.title) + '</td><td style="padding:5px 6px;border-bottom:1px solid #eef0f5;white-space:nowrap;color:#667092">' + (t.dueDate || 'no date') + ' · ' + age_(t) + 'd open</td></tr>'; }).join('') + '</table>';
}
function vital_(s) {
  var r = live_(s.tasks).filter(function (t) { return isOpen_(t) && t.status !== 'Deferred'; }).sort(function (a, b) { return score_(b, s) - score_(a, s); });
  var n = Math.max(1, Math.ceil(r.length * (settings_(s).vitalShare || 20) / 100)), v = {};
  r.slice(0, n).forEach(function (t) { v[t.id] = 1; }); return v;
}

/** Weekly digest: one email per person with open tasks + a team roll-up for the leader. */
function weeklyDigest() {
  var s = loadState_(), cfg = settings_(s), vs = vital_(s), sent = 0, roll = [];
  live_(s.people).forEach(function (p) {
    var mine = live_(s.tasks).filter(function (t) { return isOpen_(t) && t.ownerId === p.id; }).sort(function (a, b) { return score_(b, s) - score_(a, s); });
    if (!mine.length) return;
    var od = mine.filter(function (t) { var d = dueIn_(t); return d != null && d < 0; });
    var wk = mine.filter(function (t) { var d = dueIn_(t); return d != null && d >= 0 && d <= 7; });
    var st = mine.filter(function (t) { return age_(t) >= cfg.staleDays; });
    var vf = mine.filter(function (t) { return vs[t.id]; });
    roll.push([p.name, mine.length, vf.length, od.length, wk.length, st.length]);
    if (!p.email) return;
    var html = '<p>Hi ' + esc_(p.name.split(' ')[0]) + ', here is your focus for the week. Start with the vital few: they carry most of the impact.</p>' +
      list_('Vital few – do these first', '#00a29a', vf) + list_('Overdue', '#d64545', od) + list_('Due in the next 7 days', '#8a6100', wk) +
      list_('Open ' + cfg.staleDays + '+ days – close, re-plan or defer', '#a24d00', st) + list_('All other open tasks', '#283572', mine.filter(function (t) { return !vs[t.id] && od.indexOf(t) < 0 && wk.indexOf(t) < 0 && st.indexOf(t) < 0; }));
    MailApp.sendEmail({ to: p.email, subject: 'FocusIQ weekly focus: ' + mine.length + ' open, ' + od.length + ' overdue', htmlBody: shell_('Your weekly focus', html) });
    sent++;
  });
  if (cfg.leaderEmail && roll.length) {
    var tbl = '<table style="width:100%;border-collapse:collapse;font-size:13px"><tr style="background:#283572;color:#fff"><th style="padding:6px;text-align:left">Person</th><th>Open</th><th>Vital</th><th>Overdue</th><th>Due 7d</th><th>' + cfg.staleDays + 'd+</th></tr>' +
      roll.map(function (r) { return '<tr>' + r.map(function (c, i) { return '<td style="padding:6px;border-bottom:1px solid #eef0f5;' + (i ? 'text-align:center' : '') + (i === 3 && c ? ';color:#d64545;font-weight:700' : '') + '">' + esc_(c) + '</td>'; }).join('') + '</tr>'; }).join('') + '</table>';
    MailApp.sendEmail({ to: cfg.leaderEmail, subject: 'FocusIQ team roll-up – week of ' + weekKey_(), htmlBody: shell_('Team roll-up', tbl) });
    sent++;
  }
  return sent;
}

/** Daily alerts: runs the alert engine, then emails every un-emailed notification grouped per person. */
function dailyAlerts() {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var s = loadState_(), sent = 0, now = new Date().toISOString();
    runEngine_(s);
    var P = {}; live_(s.people).forEach(function (p) { P[p.id] = p; });
    var by = {};
    s.notifications.forEach(function (n) { if (!n.emailed && P[n.toId] && P[n.toId].email) (by[n.toId] = by[n.toId] || []).push(n); });
    Object.keys(by).forEach(function (pid) {
      var ns = by[pid], p = P[pid];
      var html = '<p>Hi ' + esc_(p.name.split(' ')[0]) + ', you have ' + ns.length + ' update(s):</p><ul style="padding-left:18px">' + ns.map(function (n) { return '<li style="margin:6px 0">' + esc_(n.text) + '</li>'; }).join('') + '</ul>';
      MailApp.sendEmail({ to: p.email, subject: 'FocusIQ: ' + ns.length + ' task update(s) for you', htmlBody: shell_('Your task alerts', html) });
      ns.forEach(function (n) { n.emailed = true; n.updatedAt = now; });
      sent++;
    });
    saveState_(s);
    return sent;
  } finally { lock.releaseLock(); }
}

/* ---------- AI proxy (optional) ---------- */
function aiProxy_(prompt, model) {
  var key = props_().getProperty('GEMINI_API_KEY');
  if (!key) return { ok: false, error: 'No GEMINI_API_KEY set in the backend' };
  var url = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model || 'gemini-2.5-flash') + ':generateContent';
  var res = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, muteHttpExceptions: true,
    payload: JSON.stringify({ contents: [{ role: 'user', parts: [{ text: prompt }] }], generationConfig: { temperature: 0.2, responseMimeType: 'application/json' } }) });
  if (res.getResponseCode() !== 200) return { ok: false, error: 'AI returned ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200) };
  var j = JSON.parse(res.getContentText());
  var txt = ((((j.candidates || [])[0] || {}).content || {}).parts || []).map(function (p) { return p.text || ''; }).join('');
  return { ok: true, text: txt };
}

/* ---------- one-time setup: run this once from the editor ---------- */
function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  var cfg = settings_(loadState_());
  var days = { Monday: ScriptApp.WeekDay.MONDAY, Tuesday: ScriptApp.WeekDay.TUESDAY, Wednesday: ScriptApp.WeekDay.WEDNESDAY, Thursday: ScriptApp.WeekDay.THURSDAY, Friday: ScriptApp.WeekDay.FRIDAY };
  ScriptApp.newTrigger('dailyAlerts').timeBased().everyDays(1).atHour(7).create();
  ScriptApp.newTrigger('weeklyDigest').timeBased().onWeekDay(days[cfg.digestDay] || ScriptApp.WeekDay.MONDAY).atHour(+cfg.digestHour || 7).create();
  return 'Triggers installed: daily alerts 07:00, weekly digest ' + (cfg.digestDay || 'Monday') + ' ' + (cfg.digestHour || 7) + ':00';
}
