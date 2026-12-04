// 2026 臺北城市盃青少年棒球邀請賽 - Google Apps Script 後端 (Code.gs)
// 綁定試算表 ID：1SkCMRKwuuvL3F_P4H5LLKJufQxNdfSHF29_iQkUBzOQ

const SPREADSHEET_ID = '1SkCMRKwuuvL3F_P4H5LLKJufQxNdfSHF29_iQkUBzOQ';
const ADMIN_PIN = 'enix';

function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'data') {
    return ContentService.createTextOutput(JSON.stringify(getTournamentData()))
      .setMimeType(ContentService.MimeType.JSON);
  }
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('2026 臺北城市盃青少年棒球邀請賽｜每日戰況與複決賽樹狀圖')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const pin = String(payload.pin || '');

    if (payload.action === 'verifyPin') {
      return ContentService.createTextOutput(JSON.stringify({ ok: pin === ADMIN_PIN }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (pin !== ADMIN_PIN) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'AUTH_REQUIRED' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    let result = { ok: false, error: 'Unknown action' };
    if (payload.action === 'saveScore') {
      result = saveMatchScore(payload.matchId, payload.awayScore, payload.homeScore);
    } else if (payload.action === 'saveDraw') {
      result = saveBracketDraw(payload.slot, payload.teamName);
    }
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function getTournamentData() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const matchSheet = ss.getSheetByName('賽程與比分');
  const drawSheet = ss.getSheetByName('複賽抽籤');

  const scores = {};
  const matchRows = matchSheet.getRange(2, 1, 64, 10).getValues();
  matchRows.forEach(row => {
    const id = Number(row[0]);
    const away = row[8];
    const home = row[9];
    if (id && away !== '' && home !== '') {
      scores[id] = { away: Number(away), home: Number(home) };
    }
  });

  const draw = {};
  const drawRows = drawSheet.getRange(2, 1, 16, 3).getValues();
  drawRows.forEach(row => {
    if (row[0] && row[2]) {
      draw[String(row[0]).trim()] = String(row[2]).trim();
    }
  });

  return { scores: scores, draw: draw };
}

function saveMatchScore(matchId, awayScore, homeScore) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('賽程與比分');
  const rowIndex = Number(matchId) + 1; // 場次 1 在第 2 列
  if (rowIndex >= 2 && rowIndex <= 65) {
    sheet.getRange(rowIndex, 9, 1, 2).setValues([[awayScore === null ? '' : awayScore, homeScore === null ? '' : homeScore]]);
  }
  return { ok: true };
}

function saveBracketDraw(slot, teamName) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('複賽抽籤');
  const rows = sheet.getRange(2, 1, 16, 1).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === String(slot).trim()) {
      sheet.getRange(i + 2, 3).setValue(teamName || '');
      break;
    }
  }
  return { ok: true };
}
