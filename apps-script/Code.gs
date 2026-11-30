/**
 * @OnlyCurrentDoc
 * Christmas list claims backend. Paste into the claims sheet's own script editor
 * (Extensions > Apps Script), then Deploy > New deployment > Web app:
 * Execute as "Me", Who has access "Anyone".
 * @OnlyCurrentDoc limits its Google permission to this one spreadsheet.
 * It only reads and writes the "Claims" tab. Nothing else.
 */

// Only ids listed on the "Items" tab can be claimed. Add a gift there; no redeploy needed.
function items_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Items');
  var map = {};
  if (!sh) return map;
  sh.getDataRange().getValues().slice(1).forEach(function (r) {
    if (r[0]) map[String(r[0])] = String(r[1] || r[0]);
  });
  return map;
}

function sheet_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Claims');
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Public read: which items are taken. Names and tokens are never returned.
function doGet() {
  var ITEMS = items_();
  var rows = sheet_().getDataRange().getValues().slice(1);
  var taken = [];
  rows.forEach(function (r) { if (r[0] && ITEMS[r[0]]) taken.push(r[0]); });
  return json_({ ok: true, taken: taken });
}

// text/plain JSON body: {action:'claim'|'unclaim', id, token, name?}
function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ITEMS = items_();
    var body = JSON.parse(e.postData.contents);
    var id = String(body.id || '');
    var token = String(body.token || '').slice(0, 64);
    if (!ITEMS[id]) return json_({ ok: false, error: 'unknown_item' });
    if (token.length < 16) return json_({ ok: false, error: 'bad_token' });
    var sh = sheet_();
    var rows = sh.getDataRange().getValues();
    var rowIndex = -1;
    for (var i = 1; i < rows.length; i++) { if (rows[i][0] === id) { rowIndex = i + 1; break; } }

    if (body.action === 'claim') {
      if (rowIndex > 0) return json_({ ok: false, error: 'already_taken' });
      var name = String(body.name || '').slice(0, 60).replace(/^[=+\-@]/, "'$&");
      sh.appendRow([id, ITEMS[id], name, new Date(), token]);
      return json_({ ok: true });
    }
    if (body.action === 'unclaim') {
      if (rowIndex < 0) return json_({ ok: true });
      if (rows[rowIndex - 1][4] !== token) return json_({ ok: false, error: 'not_yours' });
      sh.deleteRow(rowIndex);
      return json_({ ok: true });
    }
    return json_({ ok: false, error: 'bad_action' });
  } catch (err) {
    return json_({ ok: false, error: 'server' });
  } finally {
    lock.releaseLock();
  }
}
