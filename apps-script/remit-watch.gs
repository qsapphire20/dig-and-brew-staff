
// ===== Midnight watch: closer's counted sales report vs Loyverse =====
// Staff upload the envelope report photo + the total they counted (cash + GCash + pay-later) in the app ("Sales Remit" tab).
// remitWatch() runs every night ~12 AM (Manila) for the day that just ended and writes the "Remit Check" tab.
var REMIT_TOL = 30; // pesos difference allowed (barya / rounding)
function remitDayNet_(ymd) {
  var from = gcManila_(ymd + ' 00:00'), to = new Date(from.getTime() + 864e5);
  var sh = ss_().getSheetByName('POS - Receipts'), n = sh.getLastRow(), start = Math.max(2, n - 1500);
  var v = sh.getRange(start, 1, n - start + 1, 11).getDisplayValues(), net = 0, cnt = 0;
  for (var i = 0; i < v.length; i++) {
    var t = new Date(v[i][2]); if (isNaN(t) || t < from || t >= to) continue;
    var a = Number(v[i][5]) || 0; net += v[i][9] === 'REFUND' ? -a : a; cnt++;
  }
  return { net: net, n: cnt };
}
function remitWatch(ymd) {
  if (typeof ymd !== 'string') ymd = Utilities.formatDate(new Date(Date.now() - 3600e3), 'Asia/Manila', 'yyyy-MM-dd');
  var pos = remitDayNet_(ymd), ss = ss_(), rs = ss.getSheetByName('Sales Remit'), ups = [];
  if (rs && rs.getLastRow() > 1) {
    var v = rs.getRange(2, 1, rs.getLastRow() - 1, 5).getDisplayValues();
    for (var i = 0; i < v.length; i++) if (v[i][1] === ymd) ups.push({ who: v[i][2], amt: v[i][3] === '' ? null : Number(String(v[i][3]).replace(/[^0-9.\-]/g, '')), t: v[i][0] });
  }
  var rep = 0, has = false, who = [];
  ups.forEach(function (u) { if (u.amt !== null && !isNaN(u.amt)) { rep += u.amt; has = true; } if (who.indexOf(u.who) < 0) who.push(u.who); });
  var res, diff = '';
  if (!ups.length) res = pos.n ? '🚩 No report uploaded' : '— No sales';
  else if (!has) res = '⚠️ Photo uploaded, no total typed';
  else { diff = rep - pos.net; res = Math.abs(diff) <= REMIT_TOL ? '✅ Matches' : (diff < 0 ? '🚩 Short ₱' : '🚩 Over ₱') + Math.abs(diff); }
  var gc = remitGcashCount_(ymd), gres = gc.pos === 0 && gc.photos === 0 ? '— No GCash' : gc.photos >= gc.pos ? '✅ All photos in' : '🚩 ' + (gc.pos - gc.photos) + ' GCash photo(s) missing';
  var H = ['Date', 'Loyverse net sales', 'Counted total (report)', 'Difference', 'Uploaded by', 'Uploads', 'Result', 'Checked at', 'Loyverse GCash sales', 'GCash photos', 'GCash result'];
  var sh = ss.getSheetByName('Remit Check');
  if (!sh) { sh = ss.insertSheet('Remit Check'); sh.setFrozenRows(1); sh.getRange('A:A').setNumberFormat('@'); }
  sh.getRange(1, 1, 1, H.length).setValues([H]);
  var row = [ymd, pos.net, has ? rep : '', diff, who.join(', '), ups.length, res, Utilities.formatDate(new Date(), 'Asia/Manila', 'MMM d h:mm a'), gc.pos, gc.photos, gres];
  var hit = sh.getRange('A:A').createTextFinder(ymd).matchEntireCell(true).findNext();
  if (hit) sh.getRange(hit.getRow(), 1, 1, row.length).setValues([row]); else sh.appendRow(row);
  return res + ' | ' + gres;
}
function remitGcashCount_(ymd) {
  var from = gcManila_(ymd + ' 00:00'), to = new Date(from.getTime() + 864e5 - 1);
  return { pos: gcPos_(from, to, 1500).filter(function (r) { return r.pay === 'GCash'; }).length, photos: gcProofs_(from, to).length };
}
// ===== End-of-shift push: reminds the bar closer (from the live schedule) to upload the report + missing GCash photos =====
function remitMin_(t) { var m = String(t || '').match(/(\d{1,2})(?::(\d{2}))?\s*([AaPp])/); if (!m) return null; var h = (+m[1]) % 12 + (/p/i.test(m[3]) ? 12 : 0); return h * 60 + (+(m[2] || 0)); }
function closerNudge() {
  var tz = 'Asia/Manila', now = new Date(), label = Utilities.formatDate(now, tz, 'MMM d'), ymd = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  var nowMin = (+Utilities.formatDate(now, tz, 'H')) * 60 + (+Utilities.formatDate(now, tz, 'm'));
  var P = PropertiesService.getScriptProperties(); if (P.getProperty('CLOSER_NUDGE') === ymd) return 'already sent';
  var sched; try { sched = schedLive_(); } catch (e) { return 'no sched'; }
  if (!sched || !sched.ok || !sched.days) return 'no sched';
  var day = null; sched.days.forEach(function (d) { if (d.date === label) day = d; }); if (!day) return 'no day';
  var bar = (day.slots || []).filter(function (x) { return /bar/i.test(x.a || '') && x.n && remitMin_(x.e) !== null && !/off|sick|leave/i.test((x.r || '') + ' ' + x.n); });
  if (!bar.length) return 'no bar shift';
  var closer = bar.reduce(function (a, b) { return remitMin_(b.e) > remitMin_(a.e) ? b : a; }), end = remitMin_(closer.e);
  if (end < 12 * 60) end += 24 * 60; // ends after midnight
  if (nowMin < end - 20 || nowMin > end + 90) return 'not yet (closer ' + closer.n + ' ends ' + closer.e + ')';
  var gc = remitGcashCount_(ymd), miss = gc.pos - gc.photos, remit = false, rs = ss_().getSheetByName('Sales Remit');
  if (rs && rs.getLastRow() > 1) remit = rs.getRange(2, 2, rs.getLastRow() - 1, 1).getDisplayValues().some(function (r) { return r[0] === ymd; });
  var lines = [];
  if (!remit) lines.push('🧾 Upload your counted sales report + type the total before you go home.');
  if (miss > 0) lines.push('💸 ' + miss + ' GCash photo' + (miss > 1 ? 's' : '') + ' missing (Loyverse GCash: ' + gc.pos + ', photos: ' + gc.photos + ').');
  P.setProperty('CLOSER_NUDGE', ymd);
  if (!lines.length) return 'all good';
  push_(closer.n, 'End of shift check', lines.join(' '));
  if (miss > 0) bar.forEach(function (x) { if (x.n !== closer.n) push_(x.n, 'GCash photos missing', lines[lines.length - 1] + ' Upload yours in the 💸 GCash tab.'); });
  return 'sent to ' + closer.n + ': ' + lines.join(' ');
}
function setupCloserNudge() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'closerNudge') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('closerNudge').timeBased().everyMinutes(10).create();
  return 'closerNudge every 10 min';
}
// Run once: sets the nightly 12 AM (Manila) trigger.
function setupRemitWatch() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'remitWatch') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('remitWatch').timeBased().everyDays(1).atHour(0).inTimezone('Asia/Manila').create();
  return 'Nightly remitWatch set for 12 AM Manila';
}
