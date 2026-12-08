/**
 * Autumn Harvest Bingo - Google Apps Script & Google Sheets Integration
 */

// 1. Web App Entry Point (switches from Index.html to construction.html starting Dec 1, 2026)
function doGet(e) {
  const tz = Session.getScriptTimeZone();
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const isConstruction = today >= '2026-12-01';

  let output;
  if (isConstruction) {
    try {
      output = HtmlService.createHtmlOutputFromFile('construction');
    } catch (err) {
      output = HtmlService.createHtmlOutputFromFile('Construction');
    }
    output.setTitle('Under Construction');
  } else {
    output = HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Autumn Harvest Bingo - Thanksgiving Office Edition');
  }

  return output
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

// 2. Helper to get or initialize the "Leaderboard" tab in your Google Sheet
function getLeaderboardSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return null;

  let sheet = ss.getSheetByName("Leaderboard");
  if (!sheet) {
    sheet = ss.insertSheet("Leaderboard");
  }

  // If the sheet is empty, add formatted headers
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      "Player Name",
      "Bingo Pattern",
      "Free Space Used",
      "Squares Marked",
      "Time Elapsed",
      "Turkey Palette",
      "Date Recorded"
    ]);

    const headerRange = sheet.getRange(1, 1, 1, 7);
    headerRange
      .setFontWeight("bold")
      .setBackground("#381E11")
      .setFontColor("#FDE68A")
      .setHorizontalAlignment("center");

    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 180);
    sheet.setColumnWidth(2, 220);
    sheet.setColumnWidth(3, 140);
    sheet.setColumnWidth(4, 120);
    sheet.setColumnWidth(5, 120);
    sheet.setColumnWidth(6, 150);
    sheet.setColumnWidth(7, 180);
  }

  return sheet;
}

// 3. Saves a new Bingo win directly into the "Leaderboard" tab!
function recordBingoScore(entry) {
  try {
    const sheet = getLeaderboardSheet();
    if (!sheet) return { success: false, error: "Leaderboard sheet not found" };

    const formattedDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MMM d, yyyy h:mm a");

    sheet.appendRow([
      entry.playerName,
      entry.bingoType,
      entry.usedFreeSpace ? "Yes" : "No (Hard Mode)",
      entry.squaresMarked,
      entry.timeElapsedDisplay,
      entry.turkeyPaletteName || "Harvest Amber",
      formattedDate
    ]);

    const lastRow = sheet.getLastRow();
    sheet.getRange(lastRow, 1, 1, 7).setVerticalAlignment("middle");
    sheet.getRange(lastRow, 3, 1, 3).setHorizontalAlignment("center");

    return { success: true };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

// 4. Reads all scores from the "Leaderboard" tab for office live rankings!
function getLeaderboardScores() {
  try {
    const sheet = getLeaderboardSheet();
    if (!sheet) return [];

    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];

    const results = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (!row[0]) continue;

      const patternText = String(row[1] || "");
      let patternCategory = "side-to-side";
      if (patternText.toLowerCase().includes("vertical")) patternCategory = "vertical";
      else if (patternText.toLowerCase().includes("diagonal")) patternCategory = "diagonal";
      else if (patternText.toLowerCase().includes("blackout")) patternCategory = "blackout";

      const freeSpaceUsed = String(row[2]).toLowerCase().includes("yes");

      results.push({
        id: "sheet-row-" + i,
        playerName: String(row[0]),
        bingoType: patternText,
        patternCategory: patternCategory,
        usedFreeSpace: freeSpaceUsed,
        squaresMarked: Number(row[3]) || 5,
        timeElapsedSeconds: 0,
        timeElapsedDisplay: String(row[4] || ""),
        turkeyPaletteId: "amber-ember",
        turkeyPaletteName: String(row[5] || "Harvest Amber"),
        dateTimestamp: Date.now() - (data.length - i) * 60000,
        dateDisplay: String(row[6] || "")
      });
    }

    return results.reverse();
  } catch (err) {
    return [];
  }
}

// 5. Google Sheet Button Function (Right-click button > 3 dots > Assign script > openTheThing)
function openTheThing() {
  const url = 'https://script.google.com/a/macros/google.com/s/AKfycbxj3SdZ8EsQDBzlArySseC71e0w6yY1x2U5UWEeW1RkvMmnQkW0waBhphKhwYwmVpqGkw/exec';
  const htmlOutput = HtmlService.createHtmlOutput(
    '<!DOCTYPE html><html><head><base target="_blank">' +
    '<style>' +
    'body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; background: #26160F; color: #FDF8F3; padding: 22px 18px; text-align: center; margin: 0; }' +
    'h3 { margin: 0 0 6px 0; color: #FDE68A; font-size: 16px; font-weight: bold; }' +
    'p { margin: 4px 0 16px 0; font-size: 12px; color: #F5D0A9; opacity: 0.9; }' +
    'a.launch-btn { display: block; width: 100%; box-sizing: border-box; padding: 12px 16px; background: #EA580C; color: #FFFFFF; font-weight: bold; text-decoration: none; border-radius: 10px; font-size: 14px; box-shadow: 0 2px 4px rgba(0,0,0,0.3); }' +
    'button.close-btn { margin-top: 10px; background: transparent; border: none; color: #B45309; font-size: 11px; cursor: pointer; text-decoration: underline; }' +
    '</style>' +
    '</head><body>' +
    '<div style="font-size:32px; margin-bottom: 4px;">🦃🍁</div>' +
    '<h3>Autumn Harvest Bingo</h3>' +
    '<p>Click below to open the game in a new browser tab:</p>' +
    '<a class="launch-btn" href="' + url + '" onclick="setTimeout(function(){ google.script.host.close(); }, 500);">Open Bingo Game &rarr;</a>' +
    '<button class="close-btn" onclick="google.script.host.close();">Cancel</button>' +
    '</body></html>'
  )
  .setWidth(360)
  .setHeight(210);

  SpreadsheetApp.getUi().showModalDialog(htmlOutput, '🍂 Launch Bingo Game');
}
