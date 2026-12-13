// Add to the "Staff App" Apps Script project (StaffApp.Log.gs), then:
// 1) In doPost, right after the line that does `d = JSON.parse(...)`, add:
//      if (d && d.action === 'gcash') return json_(gcash_(d));
// 2) Save, pick setupGcash in the Run menu, click Run, and Allow Drive access (owner only).
// 3) Deploy > Manage deployments > pencil > New version (same web app URL as DED_URL).

// ===== GCash proof upload (staff app "GCash" tab) =====
// Saves each photo to Drive folder "DnB GCash Proofs" and logs a row in tab "GCash Proofs".
function gcashFolder_() {
  var p = PropertiesService.getScriptProperties();
  var id = p.getProperty('GCASH_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var f = DriveApp.createFolder('DnB GCash Proofs');
  p.setProperty('GCASH_FOLDER_ID', f.getId());
  return f;
}
function gcashSheet_() {
  var ss = ss_(), sh = ss.getSheetByName('GCash Proofs');
  if (!sh) {
    sh = ss.insertSheet('GCash Proofs');
    sh.appendRow(['Time (Manila)', 'Date', 'Staff', 'Amount', 'Photo', 'Matched receipt', 'Note', 'File ID', 'Upload ID', 'Device']);
    sh.setFrozenRows(1);
    sh.getRange('A:B').setNumberFormat('@');
  }
  return sh;
}
function remitFolder_() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('REMIT_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var f = DriveApp.createFolder('DnB Sales Remit');
  p.setProperty('REMIT_FOLDER_ID', f.getId());
  return f;
}
function remitSheet_() {
  var ss = ss_(), sh = ss.getSheetByName('Sales Remit');
  if (!sh) {
    sh = ss.insertSheet('Sales Remit');
    sh.appendRow(['Time (Manila)', 'Date', 'Staff', 'Total to remit', 'Photo', 'Checked vs Loyverse', 'Note', 'File ID', 'Upload ID', 'Device']);
    sh.setFrozenRows(1);
    sh.getRange('A:B').setNumberFormat('@');
  }
  return sh;
}
function gcash_(d) {
  var who = String(d.who || '').trim().slice(0, 30);
  if (!who) return { ok: false, error: 'Tap your name first.' };
  var BARISTAS = ['Bins', 'Jearon', 'Bam', 'Lean', 'Mir'];
  if (BARISTAS.indexOf(who) < 0) return { ok: false, error: 'Baristas only.' };
  var kind = d.kind === 'remit' ? 'remit' : 'gcash';
  var img = String(d.img || '');
  if (img.length < 1000) return { ok: false, error: 'Photo is empty. Try again.' };
  if (img.length > 6000000) return { ok: false, error: 'Photo is too big.' };
  var uid = String(d.uid || '').slice(0, 60);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = kind === 'remit' ? remitSheet_() : gcashSheet_();
    if (uid) {
      var hit = sh.getRange('I:I').createTextFinder(uid).matchEntireCell(true).findNext();
      if (hit) return { ok: true, dup: true, time: String(sh.getRange(hit.getRow(), 1).getDisplayValue()).slice(11, 16) };
    }
    var now = new Date(), tz = 'Asia/Manila';
    var stamp = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm:ss');
    var name = (kind === 'remit' ? 'Remit ' : 'GCash ') + Utilities.formatDate(now, tz, 'yyyy-MM-dd HHmmss') + ' ' + who + '.jpg';
    var file = (kind === 'remit' ? remitFolder_() : gcashFolder_()).createFile(Utilities.newBlob(Utilities.base64Decode(img), 'image/jpeg', name));
    var amt = String(d.amt || '').replace(/[^0-9.]/g, '');
    sh.appendRow([stamp, stamp.slice(0, 10), who, amt ? Number(amt) : '', '=HYPERLINK("' + file.getUrl() + '","View")', '', '', file.getId(), uid, String(d.device || '').slice(0, 40)]);
    return { ok: true, time: Utilities.formatDate(now, tz, 'h:mm a') };
  } finally { lock.releaseLock(); }
}
// Run once from the editor to give the script Drive access (makes the folder + tab).
function setupGcash() { gcashFolder_(); gcashSheet_(); Logger.log('GCash proof upload ready'); }
