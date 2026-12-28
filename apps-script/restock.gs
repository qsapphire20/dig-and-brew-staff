// Add to the "Staff App" Apps Script project as a new file, then:
// 1) In doPost, right after the line that does `d = JSON.parse(...)`, add:
//      if (d && /^restock/.test(d.action || '')) return json_(restock_(d));
// 2) Deploy > Manage deployments > pencil > New version (same web app URL as DED_URL).
// The first phone that opens the owner's D&B Restock app becomes the owner phone (restockPair).
// New phone or reinstalled app? Run resetRestockOwner once, then open the app.

// ===== Restock list (staff app "Restock" tab, owner's D&B Restock phone app) =====
function restockSheet_() {
  var ss = ss_(), sh = ss.getSheetByName('Restock');
  if (!sh) {
    sh = ss.insertSheet('Restock');
    sh.appendRow(['ID', 'Item', 'Status', 'Added by', 'Added (Manila)', 'Ordered (Manila)', 'Closed (Manila)', 'Closed by']);
    sh.setFrozenRows(1);
    sh.getRange('A:H').setNumberFormat('@');
  }
  return sh;
}
// "Sporks", "spork " and "SPORK" are the same item.
function restockWords_(s) {
  return String(s).toLowerCase().split(/[^a-z0-9ñ]+/).filter(String).map(function (w) {
    return w.length > 3 && /[^s]s$/.test(w) ? w.slice(0, -1) : w;
  });
}
function restockSame_(a, b) { return restockWords_(a).sort().join(' ') === restockWords_(b).sort().join(' '); }
// "Spork" and "Disposable spork" might be the same item, so staff get asked.
function restockSimilar_(a, b) {
  var x = restockWords_(a), y = restockWords_(b);
  if (x.length > y.length) { var t = x; x = y; y = t; }
  return x.length > 0 && x.every(function (w) { return y.indexOf(w) >= 0; });
}
function restockRows_(sh) {
  var n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 8).getDisplayValues().map(function (r, i) {
    return { row: i + 2, id: r[0], item: r[1], status: r[2], who: r[3], added: r[4], ordered: r[5] };
  }).filter(function (x) { return x.id && x.item; });
}
function restockWhen_(stamp) {
  var m = /^(\d{4})-(\d\d)-(\d\d) (\d\d?):(\d\d)/.exec(stamp);
  if (!m) return stamp;
  var h = +m[4];
  return ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][m[2] - 1] + ' ' + (+m[3]) + ', ' + (h % 12 || 12) + ':' + m[5] + (h < 12 ? ' AM' : ' PM');
}
function restockView_(x) { return { id: x.id, item: x.item, status: x.status, who: x.who, when: restockWhen_(x.added), ordered: restockWhen_(x.ordered) }; }
function restockAnswer_(sh, extra) {
  var rows = restockRows_(sh), count = {}, name = {};
  rows.forEach(function (x) {
    if (x.status === 'Removed') return;
    var k = restockWords_(x.item).sort().join(' ');
    count[k] = (count[k] || 0) + 1;
    name[k] = x.item;
  });
  var known = Object.keys(count).sort(function (a, b) { return count[b] - count[a]; }).slice(0, 16).map(function (k) { return name[k]; });
  var out = { ok: true, items: rows.filter(function (x) { return x.status === 'Needed' || x.status === 'Ordered'; }).map(restockView_), known: known };
  for (var k in extra) out[k] = extra[k];
  return out;
}
function restock_(d) {
  var sh = restockSheet_();
  var props = PropertiesService.getScriptProperties();
  if (d.action === 'restockPair') {
    if (!/^[0-9a-f]{32}$/.test(String(d.key || ''))) return { ok: false, error: 'Bad key.' };
    var pairLock = LockService.getScriptLock();
    pairLock.waitLock(20000);
    try {
      if (!props.getProperty('RESTOCK_KEY')) props.setProperty('RESTOCK_KEY', d.key);
      return props.getProperty('RESTOCK_KEY') === d.key ? restockAnswer_(sh, {}) : { ok: false, error: 'Another phone is the owner phone.' };
    } finally { pairLock.releaseLock(); }
  }
  var key = props.getProperty('RESTOCK_KEY'), owner = !!key && d.key === key;
  if (d.action === 'restockList') return restockAnswer_(sh, {});
  var STAFF = ['Bins', 'Bam', 'Gee', 'Pia', 'M Jean', 'Shella', 'Jearon', 'Lean', 'Mir'];
  var who = String(d.who || '').trim();
  if (owner) who = 'Mir';
  else if (STAFF.indexOf(who) < 0) return { ok: false, error: 'Set up your phone on the Clock tab first.' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var rows = restockRows_(sh), now = Utilities.formatDate(new Date(), 'Asia/Manila', 'yyyy-MM-dd HH:mm:ss');
    if (d.action === 'restockAdd') {
      var item = String(d.item || '').replace(/\s+/g, ' ').trim().slice(0, 40);
      if (!restockWords_(item).length) return { ok: false, error: 'Type the item name.' };
      if (/^[=+\-@]/.test(item)) return { ok: false, error: 'Start with a letter or number.' };
      item = item.charAt(0).toUpperCase() + item.slice(1);
      var need = rows.filter(function (x) { return x.status === 'Needed'; });
      var pick = function (list, test) { for (var i = 0; i < list.length; i++) if (test(list[i].item, item)) return list[i]; return null; };
      var hit = pick(need, restockSame_);
      if (hit) return restockAnswer_(sh, { ok: false, why: 'dup', match: restockView_(hit) });
      if (!d.sure) {
        hit = pick(need, restockSimilar_);
        if (hit) return restockAnswer_(sh, { ok: false, why: 'similar', match: restockView_(hit) });
        hit = pick(rows.filter(function (x) { return x.status === 'Ordered'; }), restockSame_);
        if (hit) return restockAnswer_(sh, { ok: false, why: 'way', match: restockView_(hit) });
      }
      // Plain text cells, so Sheets doesn't turn times or names like "3-4" into dates.
      sh.getRange(sh.getLastRow() + 1, 1, 1, 8).setNumberFormat('@').setValues([['R' + Utilities.getUuid().slice(0, 8), item, 'Needed', who, now, '', '', '']]);
      return restockAnswer_(sh, { item: item });
    }
    var x = rows.filter(function (r) { return r.id === String(d.id); })[0];
    if (!x) return restockAnswer_(sh, { ok: false, error: 'That item is gone. List updated.' });
    if (d.action === 'restockRemove') {
      if (x.status !== 'Needed' || (x.who !== who && !owner)) return restockAnswer_(sh, { ok: false, error: 'Only the one who added it can remove it, before it is ordered.' });
      sh.getRange(x.row, 3).setValue('Removed');
      sh.getRange(x.row, 7, 1, 2).setNumberFormat('@').setValues([[now, who]]);
    } else if (d.action === 'restockArrived') {
      if (x.status !== 'Ordered') return restockAnswer_(sh, { ok: false, error: 'This item is not ordered yet.' });
      sh.getRange(x.row, 3).setValue('Arrived');
      sh.getRange(x.row, 7, 1, 2).setNumberFormat('@').setValues([[now, who]]);
    } else if (d.action === 'restockOrdered') {
      if (!owner) return { ok: false, error: 'Owner only.' };
      if (x.status !== 'Needed') return restockAnswer_(sh, { ok: false, error: 'Already ordered or removed.' });
      sh.getRange(x.row, 3).setValue('Ordered');
      sh.getRange(x.row, 6).setNumberFormat('@').setValue(now);
    } else return { ok: false, error: 'Unknown action.' };
    return restockAnswer_(sh, {});
  } finally { lock.releaseLock(); }
}
function resetRestockOwner() { PropertiesService.getScriptProperties().deleteProperty('RESTOCK_KEY'); Logger.log('Open the D&B Restock app now to pair it.'); }
