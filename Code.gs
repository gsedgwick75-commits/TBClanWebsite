/**
 * ============================================================================
 * CLAN PORTAL CONFIGURATION (EDIT THIS SECTION)
 * ============================================================================
 */
var CONFIG = {
  PORTAL_TITLE: 'K000 [TAG] CLAN NAME',
  MG_SHEET_ID: 'YOUR_MG_LEVELS_GOOGLE_SHEET_ID_HERE',
  MG_SHEET_GID: 0
};

function doGet(e) {
  var params = (e && e.parameter) ? e.parameter : {};
  var page = String(params.page || '').trim();
  var section = String(params.section || '').trim();

  var template = HtmlService.createTemplateFromFile('Index');
  template.initialPage = page;
  template.initialSection = section;

  return template.evaluate()
    .setTitle(CONFIG.PORTAL_TITLE)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

function getMgLevelsSheet_() {
  var ss = SpreadsheetApp.openById(CONFIG.MG_SHEET_ID);
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    if (sheets[i].getSheetId() === CONFIG.MG_SHEET_GID) {
      return sheets[i];
    }
  }
  return sheets[0];
}

function formatDateDDMMYYYY_(dateObj) {
  var tz = Session.getScriptTimeZone() || 'UTC';
  return Utilities.formatDate(dateObj || new Date(), tz, 'dd/MM/yyyy');
}

function getMgPlayersList() {
  var sheet = getMgLevelsSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var values = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  var players = [];
  for (var i = 0; i < values.length; i++) {
    var name = String(values[i][0] || '').trim();
    if (name) {
      players.push({
        player: name,
        away: String(values[i][1] || '').trim(),
        left: String(values[i][2] || '').trim(),
        updated: values[i][3] instanceof Date ? formatDateDDMMYYYY_(values[i][3]) : String(values[i][3] || '').trim(),
        mLevel: String(values[i][4] || '').trim(),
        gLevel: String(values[i][5] || '').trim()
      });
    }
  }
  return players;
}

function normalizeLevelTag_(raw, prefix) {
  var cleaned = String(raw || '').trim().toUpperCase();
  if (!cleaned) return '';
  if (cleaned.indexOf(prefix) === 0) return cleaned;
  if (/^\d+$/.test(cleaned)) return prefix + cleaned;
  return cleaned;
}

function updateMgLevelsEntry(payload) {
  var data = payload || {};
  var playerName = String(data.player || '').trim();
  if (!playerName) {
    throw new Error('Player name is required.');
  }

  var mLevel = normalizeLevelTag_(data.mLevel, 'M');
  var gLevel = normalizeLevelTag_(data.gLevel, 'G');
  var awayVal = String(data.away || '').trim();
  var leftVal = String(data.left || '').trim();
  var todayStr = formatDateDDMMYYYY_(new Date());

  var sheet = getMgLevelsSheet_();
  var lastRow = sheet.getLastRow();
  var targetRow = -1;
  var existingRow = null;

  if (lastRow >= 2) {
    var names = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < names.length; i++) {
      if (String(names[i][0] || '').trim().toLowerCase() === playerName.toLowerCase()) {
        targetRow = i + 2;
        existingRow = sheet.getRange(targetRow, 1, 1, 6).getValues()[0];
        playerName = String(existingRow[0] || '').trim() || playerName;
        break;
      }
    }
  }

  var finalAway = data.keepAway ? (existingRow ? existingRow[1] : '') : awayVal;
  var finalLeft = data.keepLeft ? (existingRow ? existingRow[2] : '') : leftVal;
  var finalM = mLevel || (existingRow ? existingRow[4] : '');
  var finalG = gLevel || (existingRow ? existingRow[5] : '');

  if (targetRow > 0) {
    sheet.getRange(targetRow, 1, 1, 6).setValues([[
      playerName,
      finalAway,
      finalLeft,
      todayStr,
      finalM,
      finalG
    ]]);
  } else {
    var nextRow = Math.max(lastRow + 1, 2);
    sheet.getRange(nextRow, 1, 1, 6).setValues([[
      playerName,
      finalAway,
      finalLeft,
      todayStr,
      finalM,
      finalG
    ]]);
    targetRow = nextRow;
  }

  return {
    ok: true,
    row: targetRow,
    player: playerName,
    away: finalAway,
    left: finalLeft,
    updated: todayStr,
    mLevel: finalM,
    gLevel: finalG
  };
}
