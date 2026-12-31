// My Pay from the sheet (Dec 16 2026). Owner: staff must see the SAME pay as the dashboard and the sheet.
// Cut-off shown = Deductions!B2 (the cut-off Mir is paying). Pay/hours/OT = that "Staff Sched - <cut-off>" tab's
// summary row ("Pay with OT"), shifts = that person's rows in the day blocks. Deductions still come from ded_.
// doPost: if (d.action === 'pay') return json_(payLive_(d));
function payLive_(d) {
  var who = String((d && d.who) || '').trim();
  if (!who) return { ok: false, error: 'no name' };
  var ss = ss_();
  var b2 = String(ss.getSheetByName('Deductions').getRange('B2').getDisplayValue()).trim();
  var cut = String((d && d.cutoff) || b2).trim();
  var sh = ss.getSheetByName('Staff Sched - ' + cut);
  if (!sh) return { ok: false, error: 'no tab for ' + cut };
  var v = sh.getDataRange().getDisplayValues();
  var num = function (s) { var n = parseFloat(String(s == null ? '' : s).replace(/[₱,\s]/g, '')); return isNaN(n) ? 0 : n; };
  var hr = -1, i, c;
  for (i = 0; i < v.length; i++) if (String(v[i][1]).trim() === 'Total Time') { hr = i; break; }
  if (hr < 0) return { ok: false, error: 'no summary' };
  var payCol = -1, otCol = -1, rateCol = -1, rate = num(v[hr][3]) || 45.45;
  for (c = 0; c < v[hr].length; c++) { var h = String(v[hr][c]).toLowerCase(); if (h.indexOf('pay with ot') === 0) payCol = c; if (h.indexOf('ot hrs') === 0) otCol = c; if (h.indexOf('rate per hr') === 0) rateCol = c; }
  var row = -1;
  for (i = hr + 1; i < v.length; i++) if (String(v[i][1]).trim() === who) { row = i; break; }
  if (row < 0 || payCol < 0) return { ok: false, error: 'not on ' + cut };
  if (rateCol >= 0) rate = num(v[row][rateCol]) || rate; // this person's own rate, if the tab has a "Rate per hr" column (Dec 29 2026)
  var tfix = function (s) { s = String(s || '').trim(); if (/^0?\.\d+$/.test(s)) { var m = Math.round(parseFloat(s) * 1440), H = Math.floor(m / 60) % 24, M = m % 60; return ((H % 12) || 12) + ':' + ('0' + M).slice(-2) + (H >= 12 ? ' PM' : ' AM'); } return s; };
  var dayRe = /^(Mon|Tue|Wed|Thu|Fri|Sat|Sun)[a-z]*\.?\s+([A-Z][a-z]{2})[a-z]*\.?\s+(\d{1,2})$/;
  var cur = {}, shifts = [];
  for (i = 0; i < hr; i++) {
    for (c = 0; c + 1 < v[i].length; c += 6) {
      var lab = String(v[i][c] || '').trim(), role = String(v[i][c + 1] || '').trim();
      if (dayRe.test(lab)) { cur[c] = { date: lab, station: 'Bar' }; continue; }
      var dd = cur[c]; if (!dd || !role) continue;
      var R = role.toUpperCase();
      if (R === 'KITCHEN') { dd.station = 'Kitchen'; continue; }
      if (R === 'BAR') { dd.station = 'Bar'; continue; }
      if (R === 'OFF') { cur[c] = null; continue; }
      if (String(v[i][c + 2] || '').trim() !== who) continue;
      var hrs = num(v[i][c + 5]);
      shifts.push({ date: dd.date, station: dd.station, role: role, start: tfix(v[i][c + 3]), end: tfix(v[i][c + 4]), hrs: hrs, ot: /^OT/i.test(role) ? hrs : Math.round(Math.max(0, hrs - 8) * 100) / 100, tin: '' });
    }
  }
  // OT counts per DAY (over 8 hrs), same as the sheet, even when the day is split in 2 shifts (Dec 31 2026)
  var mins = function (t) { var m = /(\d+)(?::(\d+))?\s*(AM|PM)/i.exec(t); return m ? (Number(m[1]) % 12 + (/pm/i.test(m[3]) ? 12 : 0)) * 60 + Number(m[2] || 0) : 0; };
  var byD = {};
  shifts.forEach(function (x) { if (!/^OT/i.test(x.role)) (byD[x.date] = byD[x.date] || []).push(x); });
  Object.keys(byD).forEach(function (k) {
    var a = byD[k].sort(function (p, q) { return mins(p.start) - mins(q.start); }), sum = 0, has = 0;
    a.forEach(function (x) { sum += x.hrs; has += x.ot; });
    var ex = Math.round((Math.max(0, sum - 8) - has) * 100) / 100, z = a[a.length - 1];
    if (ex > 0) z.ot = Math.round((z.ot + ex) * 100) / 100;
  });
  var MON = { Jan: 0, Feb: 1, Mar: 2, Apr: 3, May: 4, Jun: 5, Jul: 6, Aug: 7, Sep: 8, Oct: 9, Nov: 10, Dec: 11 };
  var cm = /^([A-Z][a-z]{2}) (\d+)-(\d+)$/.exec(cut);
  var today = Utilities.formatDate(new Date(), 'Asia/Manila', 'yyyy-MM-dd');
  var y = Number(today.slice(0, 4)), endIso = '';
  if (cm) { if (MON[cm[1]] > Number(today.slice(5, 7)) - 1) y -= 1; endIso = y + '-' + ('0' + (MON[cm[1]] + 1)).slice(-2) + '-' + ('0' + cm[3]).slice(-2); }
  // Owner, Dec 31 2026: on the last day of this cut-off show the whole cut-off (last shift included) as "final pay for review".
  var revCut = cut === 'Dec 16-31';
  var fin = !!endIso && (today > endIso || (revCut && today === endIso));
  var dn = function (x) { var m = /(\d+)\s*$/.exec(String(x.date)); return m ? Number(m[1]) : 0; };
  var res;
  if (fin) {
    res = { hours: num(v[row][2]), ot: otCol >= 0 ? num(v[row][otCol]) : 0, pay: Math.round(num(v[row][payCol])), shifts: shifts, asof: cm[1] + ' ' + cm[3] };
  } else {
    // still running: only finished days (before today, Manila), same rule as the old live My Pay
    var td = Number(today.slice(8, 10)), fs = shifts.filter(function (x) { return dn(x) < td; });
    var hs = 0, os = 0, ps = 0;
    fs.forEach(function (x) { hs += x.hrs; os += x.ot; ps += (x.hrs - x.ot) * rate + x.ot * rate * 1.5; });
    res = { hours: Math.round(hs * 100) / 100, ot: Math.round(os * 100) / 100, pay: Math.round(ps), shifts: fs, asof: cm ? cm[1] + ' ' + Math.max(Number(cm[2]) - 1, Math.min(Number(cm[3]), td - 1)) : '' };
  }
  var lastD = new Date(Number(today.slice(0, 4)), Number(today.slice(5, 7)), 0).getDate(), mon = Object.keys(MON)[Number(today.slice(5, 7)) - 1];
  var tc = Number(today.slice(8, 10)) <= 15 ? mon + ' 1-15' : mon + ' 16-' + lastD;
  var cuts = [b2]; if (tc !== b2 && ss.getSheetByName('Staff Sched - ' + tc)) cuts.push(tc);
  // Owner rule (Dec 16): "final" ONLY after she marks the person Paid on the dashboard (row in 'Staff Paid', note has "cut-off <cut>").
  var paid = false, sp = ss.getSheetByName('Staff Paid');
  if (sp && sp.getLastRow() > 1) {
    sp.getRange(2, 1, sp.getLastRow() - 1, 5).getDisplayValues().forEach(function (r) {
      if (String(r[2]).trim() === who && String(r[4]).indexOf('cut-off ' + cut) >= 0) paid = true;
    });
  }
  return { ok: true, cutoff: cut, hours: res.hours, ot: res.ot, pay: res.pay, rate: rate, shifts: res.shifts, final: paid, ended: fin, review: revCut && fin && !paid, asof: res.asof, cuts: cuts };
}
