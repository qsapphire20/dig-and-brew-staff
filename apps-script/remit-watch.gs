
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
    for (var i = 0; i < v.length; i++) if (v[i][1] === ymd) ups.push({ who: v[i][2], amt: v[i][3] === '' ? null : Number(v[i][3]), t: v[i][0] });
  }
  var rep = 0, has = false, who = [];
  ups.forEach(function (u) { if (u.amt !== null && !isNaN(u.amt)) { rep += u.amt; has = true; } if (who.indexOf(u.who) < 0) who.push(u.who); });
  var res, diff = '';
  if (!ups.length) res = pos.n ? '🚩 No report uploaded' : '— No sales';
  else if (!has) res = '⚠️ Photo uploaded, no total typed';
  else { diff = rep - pos.net; res = Math.abs(diff) <= REMIT_TOL ? '✅ Matches' : (diff < 0 ? '🚩 Short ₱' : '🚩 Over ₱') + Math.abs(diff); }
  var sh = ss.getSheetByName('Remit Check');
  if (!sh) { sh = ss.insertSheet('Remit Check'); sh.appendRow(['Date', 'Loyverse net sales', 'Counted total (report)', 'Difference', 'Uploaded by', 'Uploads', 'Result', 'Checked at']); sh.setFrozenRows(1); sh.getRange('A:A').setNumberFormat('@'); }
  var row = [ymd, pos.net, has ? rep : '', diff, who.join(', '), ups.length, res, Utilities.formatDate(new Date(), 'Asia/Manila', 'MMM d h:mm a')];
  var hit = sh.getRange('A:A').createTextFinder(ymd).matchEntireCell(true).findNext();
  if (hit) sh.getRange(hit.getRow(), 1, 1, row.length).setValues([row]); else sh.appendRow(row);
  return res;
}
// Run once: sets the nightly 12 AM (Manila) trigger.
function setupRemitWatch() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'remitWatch') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('remitWatch').timeBased().everyDays(1).atHour(0).inTimezone('Asia/Manila').create();
  return 'Nightly remitWatch set for 12 AM Manila';
}
