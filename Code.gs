/**
 * ERT Spring Word Search - Google Apps Script Backend (Code.gs)
 * Compliant with Google Workspace Apps Script & HTML Service
 *
 * Automatically manages:
 * - Sheet2: High Scores (Points, Hints, Time)
 * - Sheet3: Eggs
 */

// ============================================================================
// MARCH 31ST GAME LOCK CONFIGURATION
// ============================================================================
// When today's date reaches LOCK_DATE (YYYY-MM-DD), the game automatically
// locks and shows construction.html instead of Index.html.
// Tip: Flip FORCE_CONSTRUCTION to true (or append ?preview=construction to your
// Web App URL) anytime to test construction.html before March 31st!
var LOCK_DATE = "2027-03-31";
var FORCE_CONSTRUCTION = false;

function isGameLockedForConstruction() {
  if (FORCE_CONSTRUCTION) return true;
  var tz = Session.getScriptTimeZone() || "America/Phoenix";
  var todayStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
  return todayStr >= LOCK_DATE;
}

function doGet(e) {
  var action = e && e.parameter && e.parameter.action;
  if (action === "getLeaderboard") {
    return ContentService.createTextOutput(JSON.stringify(getLeaderboard()))
      .setMimeType(ContentService.MimeType.JSON);
  }
  if (action === "getEggs") {
    return ContentService.createTextOutput(JSON.stringify(getEggs()))
      .setMimeType(ContentService.MimeType.JSON);
  }
  if (action === "getCaterpillarLeaderboard") {
    return ContentService.createTextOutput(JSON.stringify(getCaterpillarLeaderboard()))
      .setMimeType(ContentService.MimeType.JSON);
  }

  var previewMode = e && e.parameter && e.parameter.preview === "construction";
  if (previewMode || isGameLockedForConstruction()) {
    return HtmlService.createHtmlOutputFromFile('construction')
      .setTitle('ERT Spring Word Search - On Snack Break')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
  }

  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('ERT Spring Word Search')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

/**
 * Robust helper to find or create the High Scores sheet
 */
function getScoresSheet(ss) {
  var names = ["Sheet2", "High Scores", "Sheet 2", "high scores", "Scores", "Leaderboard"];
  for (var i = 0; i < names.length; i++) {
    var s = ss.getSheetByName(names[i]);
    if (s) return s;
  }
  var allSheets = ss.getSheets();
  for (var j = 0; j < allSheets.length; j++) {
    var sheet = allSheets[j];
    if (sheet.getLastRow() > 0) {
      var headers = sheet.getRange(1, 1, 1, Math.min(sheet.getLastColumn(), 10)).getDisplayValues()[0];
      var headerStr = headers.join(" ").toLowerCase();
      if (headerStr.indexOf("score") !== -1 || headerStr.indexOf("formatted time") !== -1 || headerStr.indexOf("hints") !== -1) {
        return sheet;
      }
    }
  }
  if (allSheets.length >= 2) {
    return allSheets[1];
  }
  return ss.insertSheet("Sheet2");
}

/**
 * Robust helper to find or create the Eggs sheet
 */
function getEggsSheet(ss) {
  var names = ["Sheet3", "Eggs", "Sheet 3", "eggs", "Egg", "Sheet_3", "Sheet-3"];
  for (var i = 0; i < names.length; i++) {
    var s = ss.getSheetByName(names[i]);
    if (s) return s;
  }
  var allSheets = ss.getSheets();
  for (var j = 0; j < allSheets.length; j++) {
    var sheet = allSheets[j];
    if (sheet.getLastRow() > 0) {
      var headers = sheet.getRange(1, 1, 1, Math.min(sheet.getLastColumn(), 10)).getDisplayValues()[0];
      var headerStr = headers.join(" ").toLowerCase();
      if (headerStr.indexOf("artist") !== -1 || headerStr.indexOf("egg") !== -1 || headerStr.indexOf("pattern") !== -1) {
        return sheet;
      }
    }
  }
  if (allSheets.length >= 3) {
    return allSheets[2];
  }
  return ss.insertSheet("Sheet3");
}

/**
 * Ensures Sheet2 (High Scores) and Sheet3 (Eggs) exist with proper headers
 */
function setupSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return;
  
  // Sheet2: High Scores
  var sheetScores = getScoresSheet(ss);
  if (sheetScores.getLastRow() === 0) {
    sheetScores.appendRow([
      "Timestamp",
      "Date",
      "Name",
      "Office (PHX/DTW)",
      "Time (seconds)",
      "Formatted Time",
      "Score (Points)",
      "Hints Used (-100 ea)",
      "Theme",
      "Grid Size",
      "Email"
    ]);
    sheetScores.getRange(1, 1, 1, 11).setFontWeight("bold").setBackground("#D1FAE5");
  } else {
    // Non-destructively add Email header in column K for existing sheets
    var lastCol = Math.max(sheetScores.getLastColumn(), 1);
    var existingHeaders = sheetScores.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
    var hasEmailHeader = false;
    for (var h = 0; h < existingHeaders.length; h++) {
      if (String(existingHeaders[h] || "").trim().toLowerCase().indexOf("email") !== -1) {
        hasEmailHeader = true;
        break;
      }
    }
    if (!hasEmailHeader && lastCol <= 10) {
      sheetScores.getRange(1, 11).setValue("Email").setFontWeight("bold").setBackground("#D1FAE5");
    }
  }
  
  // Sheet3: Eggs
  var sheetEggs = getEggsSheet(ss);
  if (sheetEggs.getLastRow() === 0) {
    sheetEggs.appendRow([
      "Timestamp",
      "Date",
      "Artist Name",
      "Office (PHX/DTW)",
      "Egg Title",
      "Base Color",
      "Pattern",
      "Pattern Color",
      "Stamp"
    ]);
    sheetEggs.getRange(1, 1, 1, 9).setFontWeight("bold").setBackground("#FEF3C7");
  }

  // Sheet4: Secret Caterpillar Leaderboard
  var sheetCat = getCaterpillarSheet(ss);
  if (sheetCat.getLastRow() === 0) {
    sheetCat.appendRow([
      "Timestamp",
      "Date",
      "Name",
      "Office (PHX/DTW)",
      "Score",
      "Length",
      "Berries",
      "Email"
    ]);
    sheetCat.getRange(1, 1, 1, 8).setFontWeight("bold").setBackground("#E0F2FE");
  }
}

/**
 * Robust helper to find or create the Secret Caterpillar Leaderboard sheet
 */
function getCaterpillarSheet(ss) {
  var names = ["Caterpillar", "caterpillar", "Sheet4", "Sheet 4", "Secret Caterpillar"];
  for (var i = 0; i < names.length; i++) {
    var s = ss.getSheetByName(names[i]);
    if (s) return s;
  }
  return ss.insertSheet("Caterpillar");
}

/**
 * Appends a completed Caterpillar game run (silently capturing Workspace user email).
 */
function submitCaterpillarScore(data) {
  try {
    if (isGameLockedForConstruction()) {
      return { success: false, error: "Game is locked for maintenance — bunny is on snack break!" };
    }
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return { success: false, error: "No active spreadsheet" };
    setupSheets();
    var sheetCat = getCaterpillarSheet(ss);

    var cleanDate = data.date || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
    var cleanName = String(data.name || "Anonymous").trim();
    var cleanOffice = String(data.office || "PHX").trim().toUpperCase() === "DTW" ? "DTW" : "PHX";
    var score = Math.max(0, Number(data.score) || 0);
    var length = Math.max(3, Number(data.length) || 3);
    var berries = Math.max(0, Number(data.berries) || 0);
    var sessionEmail = getCurrentUserEmail();
    var cleanEmail = sessionEmail || String(data.email || "").trim().toLowerCase();

    sheetCat.appendRow([
      data.timestamp || new Date().toISOString(),
      cleanDate,
      cleanName,
      cleanOffice,
      score,
      length,
      berries,
      cleanEmail
    ]);

    SpreadsheetApp.flush();
    return { success: true, email: cleanEmail };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

/**
 * Returns all raw Caterpillar runs (UI groups by email for 1 Personal Best per coworker).
 */
function getCaterpillarLeaderboard() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return [];
    var sheetCat = getCaterpillarSheet(ss);
    var lastRow = sheetCat.getLastRow();
    if (lastRow <= 1) return [];

    var rows = sheetCat.getRange(2, 1, lastRow - 1, Math.max(8, sheetCat.getLastColumn())).getDisplayValues();
    var entries = [];
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];
      if (!r || (!r[2] && !r[4])) continue;
      var tsRaw = r[0];
      var ts = tsRaw ? new Date(tsRaw).getTime() : 0;
      entries.push({
        id: "cat-row-" + (i + 2),
        timestamp: isNaN(ts) ? 0 : ts,
        date: String(r[1] || "").trim(),
        name: String(r[2] || "Anonymous").trim(),
        office: String(r[3] || "PHX").trim().toUpperCase() === "DTW" ? "DTW" : "PHX",
        score: Number(r[4]) || 0,
        length: Number(r[5]) || 3,
        berries: Number(r[6]) || 0,
        email: String(r[7] || "").trim().toLowerCase()
      });
    }
    entries.sort(function(a, b) {
      return (b.score || 0) - (a.score || 0) || (b.length || 0) - (a.length || 0);
    });
    return entries;
  } catch (err) {
    return [];
  }
}

/**
 * Helper to return the signed-in Google Workspace user's email when available
 * (works automatically when deployed within a Workspace org).
 */
function getCurrentUserEmail() {
  try {
    return String(Session.getActiveUser().getEmail() || "").trim().toLowerCase();
  } catch (err) {
    return "";
  }
}

/**
 * Server-side function called by Index.html via google.script.run.submitScore(data)
 * Always appends a new row (preserving full play history & total rounds played).
 */
function submitScore(data) {
  try {
    if (isGameLockedForConstruction()) {
      return { success: false, error: "Game is locked for maintenance — bunny is on snack break!" };
    }
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return { success: false, error: "No active spreadsheet" };
    setupSheets();
    var sheetScores = getScoresSheet(ss);
    
    var timeSecs = Number(data.timeSeconds) || 0;
    var cleanTime = data.formattedTime || (Math.floor(timeSecs / 60) + ":" + ("0" + (timeSecs % 60)).slice(-2));
    var cleanDate = data.date || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
    var score = Number(data.score) || 0;
    var hints = Number(data.hintsUsed) || 0;
    var sessionEmail = getCurrentUserEmail();
    var cleanEmail = sessionEmail || String(data.email || "").trim().toLowerCase();

    sheetScores.appendRow([
      data.timestamp || new Date().toISOString(),
      cleanDate,
      String(data.name || "Anonymous").trim(),
      String(data.office || "PHX").trim().toUpperCase() === "DTW" ? "DTW" : "PHX",
      timeSecs,
      "'" + cleanTime, // Quote prefix ensures Google Sheets stores pure text string (never 1899 date!)
      score,
      hints,
      data.theme || "spring",
      data.gridSize || "8x8",
      cleanEmail
    ]);
    
    SpreadsheetApp.flush();
    return { success: true, email: cleanEmail };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

/**
 * Server-side function called by Index.html via google.script.run.submitEgg(data)
 */
function submitEgg(data) {
  try {
    if (isGameLockedForConstruction()) {
      return { success: false, error: "Game is locked for maintenance — bunny is on snack break!" };
    }
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return { success: false, error: "No active spreadsheet linked" };
    setupSheets();
    var sheetEggs = getEggsSheet(ss);
    
    sheetEggs.appendRow([
      data.timestamp || new Date().toISOString(),
      data.date || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd"),
      data.artistName || data.name || "Anonymous",
      data.office || "PHX",
      data.title || "Custom Egg",
      data.baseColor || "#FDE047",
      data.pattern || "solid",
      data.patternColor || "#F43F5E",
      data.stampEmoji || ""
    ]);
    
    // Immediately commit changes to Google Sheets so getEggs() sees it right away
    SpreadsheetApp.flush();
    
    return { success: true };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

/**
 * Server-side function called by Index.html via google.script.run.getLeaderboard()
 * Uses getDisplayValues() to guarantee pure clean strings without 1899 Date objects
 */
function getLeaderboard() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return [];
    setupSheets();
    var sheetScores = getScoresSheet(ss);
    var displayRows = sheetScores.getDataRange().getDisplayValues();
    var rawRows = sheetScores.getDataRange().getValues();
    var entries = [];
    var emailColIdx = 10; // Default column K
    if (displayRows.length > 0) {
      for (var hc = 0; hc < displayRows[0].length; hc++) {
        if (String(displayRows[0][hc] || "").trim().toLowerCase().indexOf("email") !== -1) {
          emailColIdx = hc;
          break;
        }
      }
    }
    
    for (var i = 1; i < displayRows.length; i++) {
      var dRow = displayRows[i];
      var rRow = rawRows[i];
      if (!dRow[2]) continue; // Skip empty rows
      
      var secs = Number(rRow[4]) || Number(dRow[4]) || 0;
      var cleanTime = String(dRow[5] || "");
      if (!cleanTime || cleanTime.indexOf("1899") !== -1 || cleanTime.indexOf("GMT") !== -1 || cleanTime.indexOf(":") === -1) {
        cleanTime = Math.floor(secs / 60) + ":" + ("0" + (secs % 60)).slice(-2);
      }
      
      var cleanDate = String(dRow[1] || "");
      if (cleanDate.indexOf("GMT") !== -1 || cleanDate.length > 12) {
        try {
          cleanDate = Utilities.formatDate(new Date(rRow[1]), Session.getScriptTimeZone(), "yyyy-MM-dd");
        } catch(e) {
          cleanDate = cleanDate.slice(0, 10);
        }
      }
      
      var scoreVal = Number(rRow[6]) || Number(dRow[6]);
      var hintsVal = Number(rRow[7]) || Number(dRow[7]) || 0;
      if (isNaN(scoreVal) || scoreVal === 0) {
        // Fallback points calculation for older sheet rows
        scoreVal = Math.max(50, 1000 - secs * 5 + 1000) - (hintsVal * 100);
      }

      var rawEmail = dRow.length > emailColIdx ? dRow[emailColIdx] : "";
      var cleanEmail = String(rawEmail || "").trim().toLowerCase();

      entries.push({
        id: "score-" + i,
        email: cleanEmail,
        timestamp: new Date(rRow[0]).getTime() || Date.now(),
        date: cleanDate,
        name: String(dRow[2]).trim(),
        office: String(dRow[3] || "").trim().toUpperCase() === "DTW" ? "DTW" : "PHX",
        timeSeconds: secs,
        formattedTime: cleanTime,
        score: scoreVal,
        hintsUsed: hintsVal,
        theme: String(dRow[8] || dRow[6] || "spring").trim().toLowerCase(),
        gridSize: String(dRow[9] || dRow[7]).indexOf("10") !== -1 ? 10 : 8
      });
    }
    
    // Sort primarily by Score (points descending), then by timeSeconds (ascending)
    entries.sort(function(a, b) { 
      return (b.score - a.score) || (a.timeSeconds - b.timeSeconds); 
    });
    return entries;
  } catch (err) {
    return [];
  }
}

/**
 * Server-side function called by Index.html via google.script.run.getEggs()
 */
function getEggs() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return [];
    setupSheets();
    var sheetEggs = getEggsSheet(ss);
    var displayRows = sheetEggs.getDataRange().getDisplayValues();
    var rawRows = sheetEggs.getDataRange().getValues();
    var eggs = [];
    
    for (var j = 1; j < displayRows.length; j++) {
      var dRow = displayRows[j];
      var rRow = rawRows[j];
      // Only skip truly empty rows
      if (!dRow[0] && !dRow[1] && !dRow[2] && !dRow[4]) continue;

      var artist = String(dRow[2] || dRow[1] || "Anonymous").trim();
      var title = String(dRow[4] || artist + "'s Egg").trim();
      var baseCol = String(dRow[5] || "#FDE047").trim();
      var pat = String(dRow[6] || "floral").trim().toLowerCase();
      var patCol = String(dRow[7] || "#F43F5E").trim();
      var stamp = String(dRow[8] || "").trim();

      var ts = 0;
      try {
        ts = new Date(rRow[0]).getTime();
      } catch(e) {}
      if (isNaN(ts) || !ts) ts = Date.now() - (displayRows.length - j) * 1000;

      var cleanDate = String(dRow[1] || "");
      if (cleanDate.indexOf("GMT") !== -1 || cleanDate.length > 12) {
        try {
          cleanDate = Utilities.formatDate(new Date(rRow[1]), Session.getScriptTimeZone(), "yyyy-MM-dd");
        } catch(e) {
          cleanDate = cleanDate.slice(0, 10);
        }
      }
      if (!cleanDate) cleanDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");

      eggs.push({
        id: "egg-" + j,
        timestamp: ts,
        date: cleanDate,
        artistName: artist,
        office: dRow[3] === "DTW" ? "DTW" : "PHX",
        title: title,
        baseColor: baseCol,
        pattern: pat,
        patternColor: patCol,
        stampEmoji: stamp
      });
    }
    
    eggs.sort(function(a, b) { return (b.timestamp || 0) - (a.timestamp || 0); });
    return eggs;
  } catch (err) {
    return [];
  }
}

/**
 * Handles external HTTP POST requests if deployed as a Web App URL
 */
function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    if (data.action === "submitEgg") {
      var res = submitEgg(data);
      return ContentService.createTextOutput(JSON.stringify(res))
        .setMimeType(ContentService.MimeType.JSON);
    }
    if (data.action === "submitCaterpillarScore") {
      var resCat = submitCaterpillarScore(data);
      return ContentService.createTextOutput(JSON.stringify(resCat))
        .setMimeType(ContentService.MimeType.JSON);
    }
    var resScore = submitScore(data);
    return ContentService.createTextOutput(JSON.stringify(resScore))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, error: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}


