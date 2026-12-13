// Add to StaffAppLog.gs. In doPost add: if (d && d.action === 'gcashToday') return json_(gcashToday_());
// ===== GCash check (cut-off) + staff nudge =====
// "GCash History" tab: Claude fills it from Mir's GCash history PDF (Time Manila, From, Ref, Amount, Type Shop/Personal).
// gcashCheck() matches each Shop GCash payment to a Loyverse receipt (same amount, within 2 hrs) and a staff photo,
// then writes the "GCash Check" tab. Run it from the editor after new history is added.
var GC_PAY_GCASH = '86d9ffd1-a493-411f-b667-5512a16ccfb4';
var GC_PAY_CASH = 'd818163f-775a-48e1-b09f-e411d367fc1c';
var GC_PAY_PL = '06b13d4b-6125-4365-b39e-bf2fb4fab6a7';
function gcManila_(s) { // 'yyyy-MM-dd HH:mm[:ss]' (Manila) or Date -> Date
  if (s instanceof Date) return s;
  var m = String(s).match(/(\d{4})-(\d{2})-(\d{2})[ T](\d{1,2}):(\d{2})/);
  return m ? new Date(Date.UTC(+m[1], +m[2] - 1, +m[3], +m[4] - 8, +m[5])) : null;
}
function gcFmt_(d) { return Utilities.formatDate(d, 'Asia/Manila', 'MMM d h:mm a'); }
function gcPayName_(p) { p = String(p); return p.indexOf(GC_PAY_GCASH) >= 0 ? 'GCash' : p.indexOf(GC_PAY_PL) >= 0 ? 'Pay later' : p.indexOf(GC_PAY_CASH) >= 0 ? 'Cash' : 'Other'; }
function gcPos_(from, to, back) {
  var sh = ss_().getSheetByName('POS - Receipts'), n = sh.getLastRow(), start = Math.max(2, n - (back || 3000));
  var v = sh.getRange(start, 1, n - start + 1, 11).getDisplayValues(), out = [];
  for (var i = 0; i < v.length; i++) {
    if (v[i][9] === 'REFUND') continue;
    var t = new Date(v[i][2]); if (isNaN(t) || t < from || t > to) continue;
    out.push({ no: v[i][1], t: t, amt: Number(v[i][5]), pay: gcPayName_(v[i][10]), used: false });
  }
  return out;
}
function gcProofs_(from, to) {
  var sh = ss_().getSheetByName('GCash Proofs'); if (!sh || sh.getLastRow() < 2) return [];
  var v = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getDisplayValues(), out = [];
  for (var i = 0; i < v.length; i++) { var t = gcManila_(v[i][0]); if (t && t >= from && t <= to) out.push({ t: t, who: v[i][2], amt: Number(v[i][3]) || 0, used: false }); }
  return out;
}
function gcashCheck() {
  var ss = ss_(), hs = ss.getSheetByName('GCash History');
  var hv = hs.getRange(2, 1, Math.max(1, hs.getLastRow() - 1), 5).getValues().filter(function (r) { return r[0] && r[3]; });
  var pays = hv.map(function (r) { return { t: gcManila_(r[0] instanceof Date ? Utilities.formatDate(r[0], 'Asia/Manila', 'yyyy-MM-dd HH:mm') : r[0]), from: r[1], ref: String(r[2]).replace('#', ''), amt: Number(r[3]), shop: /shop/i.test(r[4]) }; }).filter(function (p) { return p.t; });
  if (!pays.length) return 'No GCash history';
  var from = new Date(Math.min.apply(null, pays.map(function (p) { return p.t; })) - 3 * 3600e3);
  var to = new Date(Math.max.apply(null, pays.map(function (p) { return p.t; })) + 3 * 3600e3);
  var pos = gcPos_(from, to), proofs = gcProofs_(from, to), W = 120 * 60e3, rows = [], cnt = { ok: 0, cash: 0, none: 0, nophoto: 0 };
  pays.filter(function (p) { return p.shop; }).forEach(function (p) {
    var best = null;
    pos.forEach(function (r) { if (r.used || r.amt !== p.amt) return; var d = Math.abs(r.t - p.t); if (d > W) return;
      var score = d - (r.pay === 'GCash' ? 1e9 : 0); if (!best || score < best.score) best = { r: r, score: score }; });
    var ph = null;
    proofs.forEach(function (x) { if (x.used) return; var d = Math.abs(x.t - p.t); if (d > W || (x.amt && x.amt !== p.amt)) return; if (!ph || d < ph.d) ph = { x: x, d: d }; });
    if (ph) ph.x.used = true;
    var res, pair = null;
    if (!best) { // one GCash payment for 2 receipts (split bill)
      for (var i = 0; i < pos.length && !pair; i++) for (var j = i + 1; j < pos.length && !pair; j++) {
        var a = pos[i], b = pos[j]; if (a.used || b.used || a.amt + b.amt !== p.amt) continue;
        if (Math.abs(a.t - p.t) <= 30 * 60e3 && Math.abs(b.t - p.t) <= 30 * 60e3) pair = [a, b];
      }
    }
    if (pair) { pair[0].used = pair[1].used = true; var pp = pair[0].pay === 'GCash' && pair[1].pay === 'GCash';
      res = pp ? '✅ OK (2 receipts)' : '⚠️ 2 receipts, tapped as ' + pair[0].pay + ' + ' + pair[1].pay; if (pp) cnt.ok++; else cnt.cash++;
      best = { r: { no: pair[0].no + ' + ' + pair[1].no, t: pair[0].t, pay: pair[0].pay === pair[1].pay ? pair[0].pay : pair[0].pay + '/' + pair[1].pay } }; }
    else if (!best) { res = '❓ No Loyverse sale with this amount'; cnt.none++; }
    else if (!pair) { best.r.used = true; if (best.r.pay === 'GCash') { res = '✅ OK'; cnt.ok++; } else { res = '⚠️ Tapped as ' + best.r.pay; cnt.cash++; } }
    if (!ph) cnt.nophoto++;
    rows.push([gcFmt_(p.t), p.amt, p.from, "'" + p.ref, best ? best.r.no : '', best ? gcFmt_(best.r.t) : '', best ? best.r.pay : '', ph ? '📷 ' + ph.x.who : '—', res]);
  });
  var extra = pos.filter(function (r) { return !r.used && r.pay === 'GCash'; });
  extra.forEach(function (r) { rows.push([gcFmt_(r.t), r.amt, '', '', r.no, gcFmt_(r.t), 'GCash', '', '🚩 Loyverse says GCash, no money came in']); });
  var sh = ss.getSheetByName('GCash Check') || ss.insertSheet('GCash Check');
  sh.clear();
  var shopTotal = pays.filter(function (p) { return p.shop; }).reduce(function (a, p) { return a + p.amt; }, 0);
  sh.getRange(1, 1, 3, 1).setValues([
    ['GCash check ' + Utilities.formatDate(from, 'Asia/Manila', 'MMM d') + ' – ' + Utilities.formatDate(to, 'Asia/Manila', 'MMM d') + ' · checked ' + gcFmt_(new Date())],
    ['Shop GCash in: ₱' + shopTotal + ' (' + rows.length + ' rows) · ✅ ' + cnt.ok + ' OK · ⚠️ ' + cnt.cash + ' tapped wrong · ❓ ' + cnt.none + ' no sale · 🚩 ' + extra.length + ' GCash in Loyverse but no money · 📷 ' + cnt.nophoto + ' without photo'],
    ['Fix: wrong type in GCash History col E (Shop/Personal) then run gcashCheck again.']]);
  sh.getRange(5, 1, 1, 9).setValues([['GCash time', 'Amount', 'From', 'GCash ref', 'Loyverse receipt', 'Loyverse time', 'Tapped as', 'Photo', 'Result']]).setFontWeight('bold');
  if (rows.length) sh.getRange(6, 1, rows.length, 9).setValues(rows);
  sh.setFrozenRows(5); sh.getRange(1, 1).setFontWeight('bold').setFontSize(13);
  return cnt;
}
// Staff app nudge: today's Loyverse GCash receipts vs photos uploaded today.
function gcashToday_() {
  var c = CacheService.getScriptCache(), hit = c.get('gcToday'); if (hit) return JSON.parse(hit);
  var tz = 'Asia/Manila', today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var from = gcManila_(today + ' 00:00'), to = new Date(from.getTime() + 864e5);
  var pos = gcPos_(from, to, 300).filter(function (r) { return r.pay === 'GCash'; }).length;
  var ph = gcProofs_(from, to).length;
  var o = { ok: true, pos: pos, photos: ph }; c.put('gcToday', JSON.stringify(o), 60);
  return o;
}
