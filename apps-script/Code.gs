/**
 * Google Apps Script Web App connector (v2 — Votes + Family Notes)
 * for: Japan Family Trip Voting Board (Mar 1–9, 2027)
 *
 * To update an existing deployment (keeps the EXACT same /exec URL!):
 * 1. Open your Google Sheet -> Extensions -> Apps Script.
 * 2. Replace everything with this file and click Save.
 * 3. Click Deploy -> Manage deployments -> Edit (pencil icon)
 *    -> Version: "New version" -> Deploy.
 */

var PASSKEY = "japan2027";

var ALLOWED_ROWS = {
  "1_Activities_Vote": [6, 7, 8, 11, 12, 15, 16, 19, 20, 21, 22],
  "2_Restaurants_Vote": [
    6, 7, 8,
    11, 12, 13,
    16, 17, 18,
    21, 22, 23,
    26, 27, 28,
    31, 32, 33,
    36, 37, 38,
    41, 42,
    45, 46, 47,
    50, 51,
    54, 55, 56,
    59, 60, 61,
    64, 65, 66
  ]
};

// Columns G, H, I, J (1-indexed: 7=Saya/Me, 8=Ibu/Mom, 9=Ayah/Dad, 10=Kel. 4)
var FIRST_VOTE_COL = 7;
var NUM_VOTER_COLS = 4;

// Per-person suggestion rows on Overview_Results (Column B)
var NOTES_SHEET = "Overview_Results";
var NOTE_ROWS = {
  "mom": 42,
  "dad": 43,
  "me": 44
};

function jsonOutput_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function readAllVotes_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var rows = {};

  var specs = [
    { tab: "1_Activities_Vote", startRow: 6, endRow: 22 },
    { tab: "2_Restaurants_Vote", startRow: 6, endRow: 66 }
  ];

  for (var s = 0; s < specs.length; s++) {
    var spec = specs[s];
    var sheet = ss.getSheetByName(spec.tab);
    if (!sheet) continue;

    var allowed = ALLOWED_ROWS[spec.tab];
    var allowedSet = {};
    for (var i = 0; i < allowed.length; i++) {
      allowedSet[allowed[i]] = true;
    }

    var numRows = spec.endRow - spec.startRow + 1;
    var values = sheet.getRange(spec.startRow, FIRST_VOTE_COL, numRows, NUM_VOTER_COLS).getValues();

    for (var r = 0; r < numRows; r++) {
      var sheetRow = spec.startRow + r;
      if (!allowedSet[sheetRow]) continue;
      rows[spec.tab + "!" + sheetRow] = [
        values[r][0] === true,
        values[r][1] === true,
        values[r][2] === true,
        values[r][3] === true
      ];
    }
  }

  return rows;
}

function readAllNotes_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(NOTES_SHEET);
  if (!sheet) return { mom: "", dad: "", me: "" };

  var vals = sheet.getRange(42, 2, 3, 1).getValues();
  return {
    mom: String(vals[0][0] || ""),
    dad: String(vals[1][0] || ""),
    me: String(vals[2][0] || "")
  };
}

function sanitizeNoteText_(raw) {
  var text = String(raw || "").trim();
  if (text.length > 1500) text = text.substring(0, 1500);
  // Prevent accidental spreadsheet formula evaluation if someone starts a note with "=" or "+"
  if (text && /^[=+\-@]/.test(text)) {
    text = "'" + text;
  }
  return text;
}

function doGet(e) {
  try {
    var key = (e && e.parameter && e.parameter.key) ? String(e.parameter.key) : "";
    if (PASSKEY && key !== PASSKEY) {
      return jsonOutput_({ ok: false, error: "unauthorized" });
    }
    return jsonOutput_({
      ok: true,
      updatedAt: new Date().toISOString(),
      rows: readAllVotes_(),
      notes: readAllNotes_()
    });
  } catch (err) {
    return jsonOutput_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);

    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "";
    var payload = JSON.parse(raw || "{}");

    if (PASSKEY && String(payload.key || "") !== PASSKEY) {
      return jsonOutput_({ ok: false, error: "unauthorized" });
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();

    // Branch 1: Save a family member's text suggestion / note
    if (payload.action === "note") {
      var voterKey = String(payload.voterKey || "");
      var noteRow = NOTE_ROWS[voterKey];
      if (!noteRow) {
        return jsonOutput_({ ok: false, error: "invalid_voter_key" });
      }
      var ovSheet = ss.getSheetByName(NOTES_SHEET);
      if (!ovSheet) {
        return jsonOutput_({ ok: false, error: "notes_sheet_not_found" });
      }
      var cleanText = sanitizeNoteText_(payload.text);
      ovSheet.getRange(noteRow, 2).setValue(cleanText);
      SpreadsheetApp.flush();
      return jsonOutput_({
        ok: true,
        action: "note",
        voterKey: voterKey,
        text: cleanText,
        updatedAt: new Date().toISOString()
      });
    }

    // Branch 2: Toggle a vote checkbox on 1_Activities_Vote or 2_Restaurants_Vote
    var tab = String(payload.tab || "");
    var row = Number(payload.row);
    var voterIndex = Number(payload.voterIndex);
    var checked = Boolean(payload.checked);

    var allowed = ALLOWED_ROWS[tab];
    if (!allowed || allowed.indexOf(row) === -1) {
      return jsonOutput_({ ok: false, error: "invalid_target_row" });
    }
    if (isNaN(voterIndex) || voterIndex < 0 || voterIndex >= NUM_VOTER_COLS) {
      return jsonOutput_({ ok: false, error: "invalid_voter_index" });
    }

    var sheet = ss.getSheetByName(tab);
    if (!sheet) {
      return jsonOutput_({ ok: false, error: "sheet_not_found" });
    }

    var targetCol = FIRST_VOTE_COL + voterIndex;
    sheet.getRange(row, targetCol).setValue(checked);
    SpreadsheetApp.flush();

    return jsonOutput_({
      ok: true,
      tab: tab,
      row: row,
      voterIndex: voterIndex,
      checked: checked,
      updatedAt: new Date().toISOString()
    });
  } catch (err) {
    return jsonOutput_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}
