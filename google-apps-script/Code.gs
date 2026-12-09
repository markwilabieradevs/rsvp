/**
 * Holy Baptism RSVP logger for Mark William L. Abiera.
 *
 * Setup:
 * 1. Create a Google Sheet for the guest list.
 * 2. Extensions → Apps Script, replace the default file with this script, and save.
 * 3. Deploy → New deployment → Web app.
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. Copy the Web app URL ending in /exec.
 * 5. Paste that URL into GAS_WEB_APP_URL in index.html and redeploy the website.
 *
 * Leave SPREADSHEET_ID empty when this project is bound to the RSVP sheet.
 * If the script is standalone, paste the sheet ID from its URL:
 * https://docs.google.com/spreadsheets/d/THIS_PART/edit
 */
var SPREADSHEET_ID = "";
var SHEET_NAME = "RSVPs";

function doGet() {
  return json_({ ok: true, service: "baptism-rsvp" });
}

function doPost(e) {
  try {
    var data = parseBody_(e);
    var name = asText_(data.name, 120);

    if (letterCount_(name) < 2) {
      return json_({ ok: false, error: "Please enter your full name." });
    }

    var sheet = getSheet_();
    sheet.appendRow([
      new Date(),
      name,
      asText_(data.event, 160),
      asText_(data.submittedAt, 40)
    ]);

    return json_({ ok: true });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: "Could not save your RSVP. Please try again." });
  }
}

function parseBody_(e) {
  var contents = e && e.postData && e.postData.contents ? e.postData.contents : "";
  if (contents && contents.replace(/^\s+/, "").charAt(0) === "{") {
    try {
      return JSON.parse(contents);
    } catch (err) {
      return {};
    }
  }
  return (e && e.parameter) || {};
}

function getSheet_() {
  var ss = SPREADSHEET_ID
    ? SpreadsheetApp.openById(SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();

  if (!ss) {
    throw new Error("Bind this script to the RSVP Google Sheet before deploying.");
  }

  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["Timestamp", "Full Name", "Event", "Submitted At"]);
    sheet.getRange(1, 1, 1, 4).setFontWeight("bold");
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 180);
    sheet.setColumnWidth(2, 240);
    sheet.setColumnWidth(3, 280);
    sheet.setColumnWidth(4, 220);
  }

  return sheet;
}

function asText_(value, max) {
  var text = String(value || "")
    .replace(/[\u0000-\u001F\u007F]/g, "")
    .replace(/\s+/g, " ")
    .trim();

  if (text.length > max) text = text.slice(0, max);
  if (/^[=+\-@]/.test(text)) text = "'" + text;
  return text;
}

function letterCount_(value) {
  var matches = String(value).match(/\p{L}/gu);
  return matches ? matches.length : 0;
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
