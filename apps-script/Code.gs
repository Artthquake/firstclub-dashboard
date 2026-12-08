/**
 * SYNTHETIC DEMO - Apps Script that sits inside the Google Sheet.
 * It gives the dashboard one web link that can:
 *   ?action=data                                  -> read all rows + targets (JSON)
 *   ?action=setTarget&store=X&month=2026-11&value=N -> save a monthly GMV target
 *
 * Bare-bones on purpose: no login. Anyone with the link can use it.
 * For real company data you would add authentication and read-only access.
 */

var DATA_SHEET = 'Data';
var TARGET_SHEET = 'Targets';

function doGet(e) {
  var p = (e && e.parameter) || {};
  var action = p.action || 'data';
  var out;
  try {
    if (action === 'data') {
      out = readAll_();
    } else if (action === 'setTarget') {
      out = setTarget_(p);
    } else {
      out = { error: 'Unknown action: ' + action };
    }
  } catch (err) {
    out = { error: String(err) };
  }
  return ContentService
    .createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function readAll_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = ss.getSpreadsheetTimeZone();

  var dataVals = ss.getSheetByName(DATA_SHEET).getDataRange().getValues();
  var columns = dataVals.shift();
  var rows = dataVals
    .filter(function (r) { return r[0] !== ''; })
    .map(function (r) {
      r[0] = fmt_(r[0], tz, 'yyyy-MM-dd');
      return r;
    });

  var tVals = ss.getSheetByName(TARGET_SHEET).getDataRange().getValues();
  tVals.shift();
  var targets = tVals
    .filter(function (r) { return r[0] !== ''; })
    .map(function (r) {
      return {
        store: r[0],
        month: fmt_(r[1], tz, 'yyyy-MM'),
        target_gmv: Number(r[2]),
        updated_at: fmt_(r[3], tz, "yyyy-MM-dd HH:mm")
      };
    });

  return { synthetic: true, columns: columns, rows: rows, targets: targets };
}

function setTarget_(p) {
  var store = String(p.store || '').trim();
  var month = String(p.month || '').trim();
  var value = Number(p.value);

  if (!store) throw new Error('store is required');
  if (!/^\d{4}-\d{2}$/.test(month)) throw new Error('month must look like 2026-11');
  if (!isFinite(value) || value < 0 || value > 1e10) throw new Error('value must be a sensible number');

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var tz = ss.getSpreadsheetTimeZone();
    var sh = ss.getSheetByName(TARGET_SHEET);
    var vals = sh.getDataRange().getValues();
    var now = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');

    var rowIndex = -1;
    for (var i = 1; i < vals.length; i++) {
      if (vals[i][0] === store && fmt_(vals[i][1], tz, 'yyyy-MM') === month) {
        rowIndex = i + 1;
        break;
      }
    }
    if (rowIndex === -1) {
      rowIndex = sh.getLastRow() + 1;
      sh.getRange(rowIndex, 2).setNumberFormat('@'); // keep "2026-11" as text
    }
    sh.getRange(rowIndex, 1, 1, 4).setValues([[store, month, value, now]]);
    return { ok: true, store: store, month: month, target_gmv: value, updated_at: now };
  } finally {
    lock.releaseLock();
  }
}

// Sheets sometimes turns "2026-11" into a real date; handle both cases.
function fmt_(v, tz, pattern) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, pattern);
  return v === null || v === undefined ? '' : String(v);
}
