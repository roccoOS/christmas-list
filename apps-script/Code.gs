/**
 * @OnlyCurrentDoc
 * Christmas list claims backend. Paste into the claims sheet's own script editor
 * (Extensions > Apps Script), then Deploy > New deployment > Web app:
 * Execute as "Me", Who has access "Anyone".
 * @OnlyCurrentDoc limits its Google permission to this one spreadsheet.
 * It only reads and writes the "Claims" tab. Nothing else.
 */

// Only these item ids can be claimed. Keep in sync with data-id in index.html.
var ITEMS = {
  'porsche-artifacts': 'Artifacts: Porsche Motorsport',
  'magic-keyboard': 'Apple Magic Keyboard with Touch ID and Numeric Keypad',
  'owc-express-4m2': 'OWC Express 4M2 SSD Enclosure',
  'stream-deck-plus': 'Elgato Stream Deck +',
  'mx-master-4': 'Logitech MX Master 4 Mouse',
  'samsung-990-evo-plus-4tb': 'Samsung 990 EVO Plus 4TB SSD',
  'wolfbox-mf60': 'WOLFBOX MF60 Cordless Air Duster',
  'blue-yeti': 'Logitech Blue Yeti USB Microphone',
  'porsche-pepita-mug': 'Porsche Pepita Thermal Coffee Mug'
};

function sheet_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Claims');
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Public read: which items are taken. Names and tokens are never returned.
function doGet() {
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
