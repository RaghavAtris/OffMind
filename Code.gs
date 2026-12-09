/**
 * MindVeda sleep quiz -> Google Sheets recorder.
 *
 * Setup:
 * 1. Open the Google Sheet that should store responses > Extensions > Apps Script.
 * 2. Paste this file as Code.gs (leave SPREADSHEET_ID empty for a bound script).
 * 3. Deploy > New deployment > Web app
 *      Execute as: Me
 *      Who has access: Anyone
 * 4. Copy the /exec URL into SHEETS_WEB_APP_URL in sleep-quiz.html.
 *    After any later edit, use Deploy > Manage deployments > Edit > New version.
 */

const SPREADSHEET_ID = "";
const SHEET_NAME = "Quiz Responses";

const QUESTION_LABELS = [
  "Biggest bedtime problem",
  "Mind activity (1-10)",
  "Time to fall asleep",
  "How often",
  "How long",
  "When can't sleep",
  "Next-day coping"
];

const HEADERS = [
  "Timestamp",
  "Submission ID",
  "Result pattern"
].concat(QUESTION_LABELS, ["Answers JSON"]);

function doPost(e) {
  const params = (e && e.parameter) || {};
  const nonce = String(params.nonce || "");

  // Honeypot: bots fill the hidden "website" field.
  if (params.website) return respond_(nonce, false);
  if (params.consent !== "yes") return respond_(nonce, false);

  let answers;
  try {
    answers = JSON.parse(params.answersJson || "");
  } catch (err) {
    return respond_(nonce, false);
  }
  if (!Array.isArray(answers) || answers.length !== QUESTION_LABELS.length) {
    return respond_(nonce, false);
  }

  const submissionId = String(params.submissionId || "").slice(0, 64);
  if (!/^[a-z0-9]{8,64}$/i.test(submissionId)) return respond_(nonce, false);

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const sheet = getSheet_();

    // Ignore duplicate submissions (browser retries / double posts).
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      const ids = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
      if (ids.some(function (row) { return row[0] === submissionId; })) {
        return respond_(nonce, true);
      }
    }

    const row = [
      new Date(),
      submissionId,
      String(params.resultPattern || "").slice(0, 60)
    ]
      .concat(answers.map(formatAnswer_))
      .concat([JSON.stringify(answers)]);

    sheet.appendRow(row);
    SpreadsheetApp.flush();
    return respond_(nonce, true);
  } catch (err) {
    console.error(err);
    return respond_(nonce, false);
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}

// Visiting the /exec URL in a browser confirms the deployment is live.
function doGet() {
  return ContentService.createTextOutput("MindVeda quiz endpoint is running.");
}

function getSheet_() {
  const ss = SPREADSHEET_ID
    ? SpreadsheetApp.openById(SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold");
  }
  return sheet;
}

function formatAnswer_(value) {
  const text = Array.isArray(value) ? value.join(", ") : String(value == null ? "" : value);
  // Prevent spreadsheet formula injection from user-controlled text.
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

// The quiz posts into a hidden iframe and waits for this message to confirm the save.
function respond_(nonce, ok) {
  const message = JSON.stringify({
    type: "mindveda-sheet-response",
    nonce: nonce,
    ok: ok
  }).replace(/</g, "\\u003c");
  return HtmlService.createHtmlOutput(
    "<!doctype html><html><body><script>" +
      "window.top.postMessage(" + message + ",'*');" +
    "</script></body></html>"
  );
}

// Run once from the Apps Script editor to authorize and create the sheet.
function testSetup() {
  const sheet = getSheet_();
  Logger.log("Ready: " + sheet.getParent().getUrl());
}
