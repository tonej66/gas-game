/* =========================================
   RE:FORM — MAIN SERVER
   Gate → Rebel Island → Rehab Island
========================================= */

const CONFIG = {
  SHEET_NAME: 'Leaderboard',
  HEADERS: ['Timestamp', 'Nickname', 'Level', 'Duration', 'SessionId']
};


/* =========================================
   PAGE ROUTING
========================================= */

function doGet(e) {
  const page = (
    e &&
    e.parameter &&
    e.parameter.page
  ) ? String(e.parameter.page).toLowerCase() : 'gate';

  const routes = {
    gate: 'Gate',
    home: 'Gate',

    index: 'Index',
    rebel: 'Index',

    island: 'Home',
    'rehab-island': 'Home',

    rehab: 'Rehab',
    facility: 'Rehab',

    certificate: 'Certificate'
  };

  const fileName = routes[page] || 'Gate';

  try {
    return HtmlService
      .createHtmlOutputFromFile(fileName)
      .setTitle('RE:FORM — ' + page.toUpperCase())
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');

  } catch (error) {
    return HtmlService.createHtmlOutput(
      '<h2>RE:FORM 頁面載入失敗</h2>' +
      '<p>找不到檔案：' + fileName + '.html</p>' +
      '<p>請確認 Apps Script 左側檔案名稱及大小寫。</p>' +
      '<pre>' + error.message + '</pre>'
    );
  }
}


/* =========================================
   URL FUNCTIONS
========================================= */

function getScriptUrl() {
  const url = ScriptApp.getService().getUrl();

  if (!url) {
    throw new Error(
      '尚未取得 Web App 網址，請先部署 Apps Script 為網頁應用程式。'
    );
  }

  return url;
}


function getPageUrl_(page) {
  const baseUrl = getScriptUrl();
  const sep = baseUrl.indexOf('?') >= 0 ? '&' : '?';
  return baseUrl + sep + 'page=' + encodeURIComponent(page);
}


// 大門前往反叛島
function getAntiGameUrl() {
  return getPageUrl_('rebel');
}


// 反叛島網址
function getRebelUrl() {
  return getPageUrl_('rebel');
}


// 感化島網址
function getIslandUrl() {
  return getPageUrl_('island');
}


// 感化所網址
function getRehabUrl() {
  return getPageUrl_('rehab');
}


// 結業證書網址
function getCertificateUrl() {
  return getPageUrl_('certificate');
}


// 回到大門
function getHomeUrl() {
  return getPageUrl_('gate');
}


/* =========================================
   GOOGLE SHEETS — LEADERBOARD
========================================= */

function getSheet_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();

  if (!spreadsheet) {
    throw new Error(
      '目前 Apps Script 沒有連結 Google 試算表，請確認專案是否綁定試算表。'
    );
  }

  let sheet = spreadsheet.getSheetByName(CONFIG.SHEET_NAME);

  if (!sheet) {
    sheet = spreadsheet.insertSheet(CONFIG.SHEET_NAME);
  }

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(CONFIG.HEADERS);
  }

  return sheet;
}


function safeNumber_(value) {
  const number = Number(value);
  return Number.isFinite(number) ? number : 0;
}


function safeText_(value) {
  return String(value == null ? '' : value)
    .trim()
    .slice(0, 200);
}


function saveScore(nickname, level, duration, sessionId) {
  const sheet = getSheet_();

  nickname = safeText_(nickname);
  level = safeNumber_(level);
  duration = safeNumber_(duration);
  sessionId = safeText_(sessionId);

  if (!nickname) {
    throw new Error('玩家暱稱不可為空白。');
  }

  if (!sessionId) {
    sessionId = Utilities.getUuid();
  }

  const lastRow = sheet.getLastRow();
  const rows = lastRow > 1
    ? sheet.getRange(2, 1, lastRow - 1, 5).getValues()
    : [];

  let targetRow = -1;

  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][4]).trim() === sessionId) {
      targetRow = i + 2;
      break;
    }
  }

  const record = [
    new Date(),
    nickname,
    level,
    duration,
    sessionId
  ];

  if (targetRow > 0) {
    sheet.getRange(targetRow, 1, 1, 5).setValues([record]);
  } else {
    sheet.appendRow(record);
  }

  return getLeaderboard();
}


function getLeaderboard() {
  try {
    const sheet = getSheet_();
    const lastRow = sheet.getLastRow();

    if (lastRow <= 1) {
      return [];
    }

    const rows = sheet.getRange(2, 1, lastRow - 1, 5).getValues();

    return rows
      .filter(function (row) {
        return String(row[1] || '').trim() !== '';
      })
      .map(function (row) {
        let ts = '';
        if (row[0] instanceof Date && !isNaN(row[0].getTime())) {
          ts = Utilities.formatDate(
            row[0],
            Session.getScriptTimeZone() || 'Asia/Taipei',
            'yyyy/MM/dd HH:mm:ss'
          );
        } else {
          ts = String(row[0] || '');
        }

        return {
          timestamp: ts,
          nickname: String(row[1] || '').trim(),
          level: safeNumber_(row[2]),
          duration: safeNumber_(row[3]),
          sessionId: String(row[4] || '').trim()
        };
      })
      .sort(function (a, b) {
        return b.level - a.level || a.duration - b.duration;
      });
  } catch (err) {
    return [];
  }
}


function deletePlayerRecords(nickname, sessionId) {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();

  if (lastRow <= 1) {
    return { deletedCount: 0, leaderboard: [] };
  }

  nickname = safeText_(nickname);
  sessionId = safeText_(sessionId);

  const rows = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
  let deleted = 0;

  for (let i = rows.length - 1; i >= 0; i--) {
    const sameNickname = String(rows[i][1]).trim() === nickname;
    const sameSession = !sessionId || String(rows[i][4]).trim() === sessionId;

    if (sameNickname && sameSession) {
      sheet.deleteRow(i + 2);
      deleted++;
    }
  }

  return {
    deletedCount: deleted,
    leaderboard: getLeaderboard()
  };
}


/* =========================================
   CONNECTION TEST
========================================= */

function testREForm() {
  return {
    status: 'RE:FORM server is running',
    scriptUrl: getScriptUrl(),
    gateUrl: getHomeUrl(),
    rebelUrl: getAntiGameUrl(),
    islandUrl: getIslandUrl(),
    rehabUrl: getRehabUrl(),
    certificateUrl: getCertificateUrl()
  };
}