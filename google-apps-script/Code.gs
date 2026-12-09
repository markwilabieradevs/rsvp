/**
 * Holy Baptism RSVP logger for Mark William L. Abiera.
 *
 * Setup:
 * 1. Open the guest-list Google Sheet.
 * 2. Extensions → Apps Script, replace the default file with this script, and save.
 * 3. Deploy → Manage deployments → pencil icon → New version.
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. Copy the Web app URL ending in /exec into index.html and admin.html.
 *
 * The guest list page asks for ADMIN_KEY. Change this before sharing the site.
 * Leave SPREADSHEET_ID empty when this project is bound to the RSVP sheet.
 * If the script is standalone, paste the sheet ID from its URL:
 * https://docs.google.com/spreadsheets/d/THIS_PART/edit
 */
var SPREADSHEET_ID = "";
var SHEET_NAME = "RSVPs";
var ADMIN_KEY = "liam-baptism-2027";

function doGet(e) {
  var params = (e && e.parameter) || {};
  if (String(params.list || "") === "1") {
    return listGuests_(params.key);
  }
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
    SpreadsheetApp.flush();

    return json_({ ok: true });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: publicError_(err, "Could not save your RSVP. Please try again.") });
  }
}

function listGuests_(key) {
  try {
    if (!ADMIN_KEY || String(key || "") !== String(ADMIN_KEY)) {
      return json_({ ok: false, error: "That passcode is not correct." });
    }

    var ss = openSpreadsheet_();
    var sheet = getSheet_();
    var values = sheet.getDataRange().getValues();
    var guests = [];

    for (var i = 1; i < values.length; i++) {
      var name = asText_(values[i][1], 120);
      if (letterCount_(name) < 2) continue;
      guests.push({
        timestamp: formatWhen_(values[i][0]),
        name: name,
        event: asText_(values[i][2], 160),
        submittedAt: formatWhen_(values[i][3])
      });
    }

    guests.reverse();

    return json_({
      ok: true,
      count: guests.length,
      sheetName: sheet.getName(),
      sheetUrl: ss.getUrl(),
      guests: guests
    });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: publicError_(err, "Could not open the guest list. Please try again.") });
  }
}

function openSpreadsheet_() {
  var ss = SPREADSHEET_ID
    ? SpreadsheetApp.openById(SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();

  if (!ss) {
    throw new Error("Bind this script to the RSVP Google Sheet before deploying.");
  }

  return ss;
}

function getSheet_() {
  var ss = openSpreadsheet_();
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

function formatWhen_(value) {
  if (Object.prototype.toString.call(value) === "[object Date]" && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, "Asia/Manila", "MMM d, yyyy h:mm a");
  }
  return asText_(value, 80);
}

function publicError_(err, fallback) {
  var message = String(err && err.message ? err.message : err || "");
  if (/Bind this script|openById|Specified ID|permission/i.test(message)) {
    return "The RSVP script is not connected to the guest list sheet.";
  }
  return fallback;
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
