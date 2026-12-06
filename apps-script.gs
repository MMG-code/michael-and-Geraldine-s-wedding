// Saves each RSVP as a new row in this Google Sheet.
// Paste this into Extensions > Apps Script, then deploy it as a web app (see README.md).

const SHEET_NAME = "RSVPs";
const NOTIFY_EMAIL = ""; // Optional. Put an email address here to get a message for every reply.

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.website) return ok_(); // hidden spam trap was filled in

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(["Received", "Name", "Reply", "Number attending", "Names", "Dietary needs", "Message"]);
      sheet.setFrozenRows(1);
    }

    const name = clean_(d.name);
    sheet.appendRow([
      new Date(),
      name,
      clean_(d.attending),
      Number(d.count) || 0,
      clean_(d.names),
      clean_(d.diet),
      clean_(d.message)
    ]);

    if (NOTIFY_EMAIL) {
      MailApp.sendEmail(
        NOTIFY_EMAIL,
        "New RSVP from " + name,
        clean_(d.attending) + "\nAttending: " + (Number(d.count) || 0) + "\nNames: " + clean_(d.names) +
        "\nDietary: " + clean_(d.diet) + "\nMessage: " + clean_(d.message)
      );
    }
    return ok_();
  } catch (err) {
    return ContentService.createTextOutput("error");
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput("The RSVP script is running.");
}

function ok_() {
  return ContentService.createTextOutput("ok");
}

// Trim length and stop text starting with = + - @ from being read as a formula.
function clean_(v) {
  return String(v == null ? "" : v).slice(0, 500).replace(/^[=+\-@]/, " $&");
}
