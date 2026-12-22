/**
 * MIDNIGHT MONSTER MOVIE MADNESS — Google Apps Script Backend (Code.gs)
 * --------------------------------------------------------------------
 * Deployment Settings:
 *   1. Open your bound Google Sheet → Extensions → Apps Script.
 *   2. Add three files:
 *        - Code.gs          (this file)
 *        - index.html       (HTML file — 100% self-contained game)
 *        - construction.html (HTML file — end-of-season wrap-up page)
 *   3. Click Deploy → New deployment → Web app:
 *        - Execute as: Me
 *        - Who has access: Anyone within your organization
 *   4. Update EVENT_END_ISO below before launching each season.
 */

var EVENT_END_ISO = '2028-11-01T00:00:00-04:00'; // Locks & switches to construction.html on Nov 1, 2028
var PROGRESS_TAB_NAME = 'AppProgress';
var WALL_TAB_NAME = 'LobbyWall';
var SUGGESTION_BOX_URL = 'https://script.google.com/a/macros/google.com/s/AKfycbyZtq4Vzcgrn4gGsuVAvfh2LSpX312QdM2vAJjLcwotLBe12-x0smTYUPl7cnsB7HVc/exec';

var PROGRESS_HEADERS = [
  'Email',
  'DisplayName',
  'TaskADone',
  'TaskBDone',
  'TaskCDone',
  'AllDone',
  'Score',
  'ShowsCompleted',
  'LastReelTitle',
  'LastScare',
  'LastUpdated',
  'StateJSON'
];

var WALL_HEADERS = [
  'Id',
  'OwnerEmail',
  'Creator',
  'Title',
  'Tagline',
  'Billing',
  'BackdropId',
  'TitleColor',
  'Honks',
  'CreatedAt',
  'StickersJSON'
];

function isEventExpired_() {
  var endMs = new Date(EVENT_END_ISO).getTime();
  return !isNaN(endMs) && Date.now() >= endMs;
}

function getCurrentUserEmail_() {
  try {
    return Session.getActiveUser().getEmail() || '';
  } catch (err) {
    return '';
  }
}

function formatDisplayName_(email) {
  if (!email) return 'Night Shift Projectionist';
  var local = String(email).split('@')[0] || 'Projectionist';
  return local.replace(/[._-]+/g, ' ').replace(/\b\w/g, function (c) {
    return c.toUpperCase();
  }).slice(0, 32);
}

function getOrCreateTab_(sheetName, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('This Apps Script must be bound to a Google Spreadsheet.');
  }
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  } else if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * Web App entry point.
 * Serves construction.html after EVENT_END_ISO or when ?page=construction is passed.
 */
function doGet(e) {
  var pageParam = (e && e.parameter && e.parameter.page)
    ? String(e.parameter.page).toLowerCase()
    : '';
  var showWrapUp = pageParam === 'construction' || isEventExpired_();

  if (showWrapUp) {
    return HtmlService.createHtmlOutputFromFile('construction')
      .setTitle('MIDNIGHT MONSTER MOVIE MADNESS — Thanks for Joining Us!')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('MIDNIGHT MONSTER MOVIE MADNESS')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Returns the signed-in user's saved progress, top leaderboard, and Shared Lobby Wall.
 */
function loadInitialData() {
  var email = getCurrentUserEmail_();
  var progressData = readProgressAndLeaderboard_(email);
  var lobbyWall = readLobbyWall_();

  return {
    email: email,
    progress: progressData.userProgress,
    leaderboard: progressData.leaderboard,
    lobbyWall: lobbyWall,
    isExpired: isEventExpired_(),
    eventEndIso: EVENT_END_ISO,
    suggestionBoxUrl: SUGGESTION_BOX_URL
  };
}

function readProgressAndLeaderboard_(activeEmail) {
  var sheet = getOrCreateTab_(PROGRESS_TAB_NAME, PROGRESS_HEADERS);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return { userProgress: null, leaderboard: [] };
  }

  var rows = sheet.getRange(2, 1, lastRow - 1, PROGRESS_HEADERS.length).getValues();
  var userProgress = null;
  var board = [];

  for (var i = 0; i < rows.length; i++) {
    var row = rows[i];
    var rowEmail = String(row[0] || '');
    if (!rowEmail) continue;

    var entry = {
      email: rowEmail,
      displayName: String(row[1] || formatDisplayName_(rowEmail)),
      score: Number(row[6] || 0),
      showsCompleted: Number(row[7] || 0),
      allDone: row[5] === true || String(row[5]).toUpperCase() === 'TRUE',
      lastUpdated: String(row[10] || '')
    };
    board.push(entry);

    if (activeEmail && rowEmail.toLowerCase() === activeEmail.toLowerCase()) {
      var parsedState = {};
      try {
        parsedState = row[11] ? JSON.parse(String(row[11])) : {};
      } catch (err) {
        parsedState = {};
      }
      userProgress = {
        email: rowEmail,
        taskADone: row[2] === true || String(row[2]).toUpperCase() === 'TRUE',
        taskBDone: row[3] === true || String(row[3]).toUpperCase() === 'TRUE',
        taskCDone: row[4] === true || String(row[4]).toUpperCase() === 'TRUE',
        allDone: entry.allDone,
        score: entry.score,
        showsCompleted: entry.showsCompleted,
        lastReelTitle: String(row[8] || ''),
        lastScare: String(row[9] || ''),
        matchedPosterIds: Array.isArray(parsedState.matchedPosterIds) ? parsedState.matchedPosterIds : [],
        lastUpdated: entry.lastUpdated
      };
    }
  }

  board.sort(function (a, b) {
    if (b.showsCompleted !== a.showsCompleted) return b.showsCompleted - a.showsCompleted;
    if (b.score !== a.score) return b.score - a.score;
    return String(b.lastUpdated).localeCompare(String(a.lastUpdated));
  });

  return {
    userProgress: userProgress,
    leaderboard: board.slice(0, 25)
  };
}

/**
 * Thread-safe upsert of the signed-in user's progress & score in AppProgress.
 */
function saveProgress(progress) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var email = getCurrentUserEmail_() || 'anonymous@local';
    var sheet = getOrCreateTab_(PROGRESS_TAB_NAME, PROGRESS_HEADERS);
    var lastRow = sheet.getLastRow();
    var targetRow = -1;

    if (lastRow >= 2) {
      var emailCol = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (var i = 0; i < emailCol.length; i++) {
        if (String(emailCol[i][0] || '').toLowerCase() === email.toLowerCase()) {
          targetRow = i + 2;
          break;
        }
      }
    }

    var safeState = {
      matchedPosterIds: Array.isArray(progress && progress.matchedPosterIds)
        ? progress.matchedPosterIds.slice(0, 12)
        : []
    };

    var rowValues = [
      email,
      formatDisplayName_(email),
      Boolean(progress && progress.taskADone),
      Boolean(progress && progress.taskBDone),
      Boolean(progress && progress.taskCDone),
      Boolean(progress && progress.allDone),
      Number((progress && progress.score) || 0),
      Number((progress && progress.showsCompleted) || 0),
      String((progress && progress.lastReelTitle) || '').slice(0, 80),
      String((progress && progress.lastScare) || '').slice(0, 20),
      new Date().toISOString(),
      JSON.stringify(safeState)
    ];

    if (targetRow > 0) {
      sheet.getRange(targetRow, 1, 1, PROGRESS_HEADERS.length).setValues([rowValues]);
    } else {
      sheet.appendRow(rowValues);
    }

    SpreadsheetApp.flush();
    return { ok: true, email: email };
  } finally {
    lock.releaseLock();
  }
}

function readLobbyWall_() {
  var sheet = getOrCreateTab_(WALL_TAB_NAME, WALL_HEADERS);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var rows = sheet.getRange(2, 1, lastRow - 1, WALL_HEADERS.length).getValues();
  var posters = [];

  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0]) continue;
    var stickers = [];
    try {
      stickers = r[10] ? JSON.parse(String(r[10])) : [];
    } catch (err) {
      stickers = [];
    }
    posters.push({
      id: String(r[0]),
      creator: String(r[2] || 'Night Shift Projectionist'),
      title: String(r[3] || 'MIDNIGHT TERROR!'),
      tagline: String(r[4] || ''),
      billing: String(r[5] || 'COMING SOON'),
      backdropId: String(r[6] || 'diner_street'),
      titleColor: String(r[7] || '#fde047'),
      honks: Number(r[8] || 1),
      createdAt: Number(r[9] || Date.now()),
      stickers: Array.isArray(stickers) ? stickers : []
    });
  }

  posters.sort(function (a, b) {
    return b.createdAt - a.createdAt;
  });

  return posters.slice(0, 60);
}

/**
 * Thread-safe save of a newly designed Coming Soon poster to LobbyWall.
 */
function savePosterToWall(poster) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var email = getCurrentUserEmail_() || 'anonymous@local';
    var sheet = getOrCreateTab_(WALL_TAB_NAME, WALL_HEADERS);
    var safeId = String((poster && poster.id) || ('gas-' + Date.now())).slice(0, 64);
    var safeStickers = Array.isArray(poster && poster.stickers)
      ? poster.stickers.slice(0, 14)
      : [];

    sheet.appendRow([
      safeId,
      email,
      String((poster && poster.creator) || formatDisplayName_(email)).slice(0, 32),
      String((poster && poster.title) || 'MIDNIGHT TERROR!').slice(0, 48).toUpperCase(),
      String((poster && poster.tagline) || '').slice(0, 96),
      String((poster && poster.billing) || 'COMING SOON').slice(0, 48),
      String((poster && poster.backdropId) || 'diner_street').slice(0, 32),
      String((poster && poster.titleColor) || '#fde047').slice(0, 16),
      Number((poster && poster.honks) || 1),
      Number((poster && poster.createdAt) || Date.now()),
      JSON.stringify(safeStickers)
    ]);

    SpreadsheetApp.flush();
    return readLobbyWall_();
  } finally {
    lock.releaseLock();
  }
}

/**
 * Thread-safe increment of a poster's honk counter in LobbyWall.
 */
function honkPoster(posterId) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sheet = getOrCreateTab_(WALL_TAB_NAME, WALL_HEADERS);
    var lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      var idCol = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (var i = 0; i < idCol.length; i++) {
        if (String(idCol[i][0]) === String(posterId)) {
          var honkCell = sheet.getRange(i + 2, 9);
          var current = Number(honkCell.getValue() || 0);
          honkCell.setValue(current + 1);
          SpreadsheetApp.flush();
          break;
        }
      }
    }
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Thread-safe delete of a poster from LobbyWall (allowed for owner or script owner).
 */
function deletePosterFromWall(posterId) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var email = getCurrentUserEmail_().toLowerCase();
    var sheet = getOrCreateTab_(WALL_TAB_NAME, WALL_HEADERS);
    var lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      var data = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
      for (var i = 0; i < data.length; i++) {
        if (String(data[i][0]) === String(posterId)) {
          var owner = String(data[i][1] || '').toLowerCase();
          if (!owner || !email || owner === email) {
            sheet.deleteRow(i + 2);
            SpreadsheetApp.flush();
          }
          break;
        }
      }
    }
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}
