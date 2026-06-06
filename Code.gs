/**
 * Perfection Services — Weekly Timesheet (API Backend)
 * Google Apps Script — receives data from external form hosted on GitHub Pages
 *
 * Setup:
 * 1. Create a Google Sheet
 * 2. Extensions → Apps Script → paste this into Code.gs
 * 3. Run initialSetup() once
 * 4. Add staff to the "Staff List" tab (columns: Name, Email)
 * 5. Deploy → New deployment → Web app → Execute as "Me" → Who has access "Anyone" → Deploy
 * 6. Update FORM_URL below with your GitHub Pages URL
 * 7. Each pay period: Timesheets menu → Send Timesheet Links
 */

const FORM_URL = "https://realmindsai.github.io/perfection-timesheet/";
const TOKEN_SECRET = "perfection-services-2026";

/**
 * Run this once to grant email permission. Select this function and click Run.
 */
function authoriseEmail() {
  MailApp.getRemainingDailyQuota();
  SpreadsheetApp.getActiveSpreadsheet();
  Logger.log("Permissions OK — email quota remaining: " + MailApp.getRemainingDailyQuota());
}

/**
 * Adds a "Timesheets" menu to the spreadsheet
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Timesheets")
    .addItem("Send timesheet links", "sendTimesheetLinks")
    .addItem("Refresh This Fortnight", "buildCurrentFortnight")
    .addToUi();
}

/**
 * Generates a token for a staff member + pay period
 * Token = first 16 chars of SHA256(secret + email + weekEnding)
 */
function generateToken(email, weekEnding) {
  var raw = TOKEN_SECRET + "|" + email.toLowerCase().trim() + "|" + weekEnding;
  var hash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw);
  return hash.map(function(b) { return ("0" + (b & 0xFF).toString(16)).slice(-2); }).join("").substring(0, 16);
}

/**
 * Validates a token and returns the staff name, or null if invalid
 */
function validateToken(token, weekEnding) {
  var staff = getStaffList();
  for (var i = 0; i < staff.length; i++) {
    var expected = generateToken(staff[i].email, weekEnding);
    if (expected === token) {
      return staff[i].name;
    }
  }
  return null;
}

/**
 * Returns staff names and emails from the Staff List tab
 */
function getStaffList() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(STAFF_SHEET);
  if (!sheet) return [];

  var data = sheet.getRange("A2:B").getValues();
  return data.filter(function(row) { return row[0] !== "" && row[1] !== ""; })
    .map(function(row) { return { name: row[0], email: row[1] }; });
}

/**
 * Sends timesheet links to all staff for the current pay period.
 * Called from the Timesheets menu. Optional — staff can also just open the URL directly.
 */
function sendTimesheetLinks() {
  var staff = getStaffList();

  if (staff.length === 0) {
    SpreadsheetApp.getUi().alert("No staff found. Add names and emails to the Staff List tab (columns A and B).");
    return;
  }

  var sent = [];
  var failed = [];

  for (var i = 0; i < staff.length; i++) {
    try {
      MailApp.sendEmail({
        to: staff[i].email,
        subject: "Submit your timesheet",
        htmlBody: "<p>Hi " + staff[i].name + ",</p>" +
          "<p>Time to enter your hours:</p>" +
          "<p><a href='" + FORM_URL + "' style='display:inline-block;padding:12px 24px;background:#6B3FA0;color:white;text-decoration:none;border-radius:6px;font-weight:bold;'>Enter My Hours</a></p>" +
          "<p>You can fill in hours each day and submit at the end of the period.</p>" +
          "<p style='color:#999;font-size:12px;'>Perfection Services Timesheets</p>"
      });
      sent.push(staff[i].name);
    } catch (err) {
      failed.push(staff[i].name + " (" + err.message + ")");
    }
  }

  var msg = "Links sent to: " + sent.join(", ");
  if (failed.length > 0) msg += "\n\nFailed: " + failed.join(", ");
  SpreadsheetApp.getUi().alert(msg);
}

const SHEET_NAME = "Timesheet Responses";
const SUMMARY_SHEET = "Pay Summary";
const FORTNIGHT_SHEET = "Fortnight Summary";
const STAFF_SHEET = "Staff List";
const SETTINGS_SHEET = "Settings";
const DRAFTS_SHEET = "Drafts";
const SUBMISSION_LOG_SHEET = "Submission Log";
const DRAFT_HISTORY_SHEET = "Draft History";
const CURRENT_SHEET = "This Fortnight";
const CALC_SHEET_NOTE = "⚠ CALCULATED SHEET — DO NOT EDIT.\nThis tab is wiped and rebuilt automatically on every timesheet submission; any manual changes will be lost.";

const DAYS = ["fri", "sat", "sun", "mon", "tue", "wed", "thu"];
const DAYS_TITLE = ["Fri", "Sat", "Sun", "Mon", "Tue", "Wed", "Thu"];

/**
 * Handles GET requests — draft loading + health check
 */
function doGet(e) {
  var action = (e.parameter && e.parameter.action) || "";

  if (action === "health") {
    return ContentService
      .createTextOutput(JSON.stringify({
        ok: true,
        service: "perfection-timesheet",
        time: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm:ssXXX")
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  if (action === "loadDraft") {
    var email = (e.parameter.email || "").toLowerCase().trim();
    var weekEnding = e.parameter.weekEnding || "";
    var prefix = e.parameter.prefix || "w1";
    var draft = loadDraftFromSheet(email, weekEnding, prefix);
    return ContentService
      .createTextOutput(JSON.stringify({ success: true, draft: draft }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  if (action === "getPayPeriod") {
    var cycleStart = getCycleStart();
    var offset = parseInt(e.parameter.offset || "0", 10) || 0;

    // Normalize to midnight local time so DST shifts don't skew day count
    var today = new Date();
    var todayMid = new Date(today.getFullYear(), today.getMonth(), today.getDate());
    var cycleMid = new Date(cycleStart.getFullYear(), cycleStart.getMonth(), cycleStart.getDate());
    var msPerDay = 86400000;
    var daysSinceCycle = Math.round((todayMid - cycleMid) / msPerDay);
    var bucketNum = Math.floor(daysSinceCycle / 14) + offset;

    // Use setDate for DST-safe date arithmetic
    var fnStart = new Date(cycleStart);
    fnStart.setDate(fnStart.getDate() + bucketNum * 14);
    var fnEnd = new Date(fnStart);
    fnEnd.setDate(fnEnd.getDate() + 13);
    var w1End = new Date(fnStart);
    w1End.setDate(w1End.getDate() + 6);
    var w2End = new Date(fnEnd);

    var tz = Session.getScriptTimeZone();
    var fmt = "yyyy-MM-dd";
    var w1EndStr = Utilities.formatDate(w1End, tz, fmt);
    var w2EndStr = Utilities.formatDate(w2End, tz, fmt);

    // Bundle drafts if email provided (saves 2 extra API calls)
    var drafts = null;
    var email = (e.parameter.email || "").toLowerCase().trim();
    if (email) {
      drafts = {
        w1: loadDraftFromSheet(email, w1EndStr, "w1"),
        w2: loadDraftFromSheet(email, w2EndStr, "w2")
      };
    }

    return ContentService
      .createTextOutput(JSON.stringify({
        success: true,
        cycleStart: Utilities.formatDate(cycleStart, tz, fmt),
        fortnightStart: Utilities.formatDate(fnStart, tz, fmt),
        fortnightEnd: Utilities.formatDate(fnEnd, tz, fmt),
        week1Ending: w1EndStr,
        week2Ending: w2EndStr,
        drafts: drafts
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  return ContentService
    .createTextOutput(JSON.stringify({ success: true, message: "Timesheet API running" }))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Handles POST requests — processes timesheet submission
 */
function doPost(e) {
  var rawBody = "";
  var logRow = -1;
  try {
    // Handle both form-encoded (hidden iframe) and raw JSON (fetch) submissions
    let formData;
    if (e.parameter && e.parameter.data) {
      rawBody = e.parameter.data;
      formData = JSON.parse(rawBody);
    } else if (e.postData && e.postData.contents) {
      rawBody = e.postData.contents;
      formData = JSON.parse(rawBody);
    } else {
      throw new Error("No data received");
    }

    // Route draft actions before submission logic
    if (formData.action === "saveDraft") {
      return saveDraftToSheet(formData);
    }
    if (formData.action === "clearDraft") {
      return clearDraftFromSheet(formData);
    }

    // Capture the raw submission payload BEFORE processing, so a row survives
    // even if processing later throws. (The May incident lost submissions with
    // no trace — this is the diagnostic backbone.) Logging never blocks a submit.
    logRow = logSubmission(formData.staffEmail || formData.copyEmail || "", "SUBMISSION", rawBody);

    // Resolve email to staff name
    if (formData.staffEmail) {
      var email = formData.staffEmail.toLowerCase().trim();
      var staff = getStaffList();
      var match = staff.filter(function(s) { return s.email.toLowerCase().trim() === email; })[0];
      if (!match) {
        throw new Error("Email not recognised. Check with Paul if you need to be added.");
      }
      formData.staffName = match.name;
    }

    let result;
    if (formData.version === 2) {
      result = processV2(formData);
    } else {
      result = processV1(formData);
    }

    updateSubmissionLogResult(logRow, "OK");

    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    updateSubmissionLogResult(logRow, "ERROR: " + err.message);
    return ContentService
      .createTextOutput(JSON.stringify({success: false, error: err.message}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}


// ---------------------------------------------------------------------------
// v1 (legacy) processing — backward compatible with original flat format
// ---------------------------------------------------------------------------

/**
 * Processes a v1 (flat) timesheet submission and writes to sheet
 */
function processV1(formData) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = createResponseSheet(ss);
  }

  const row = [
    new Date(),
    formData.staffName,
    formData.weekEnding,
  ];

  let totalRaw = 0;
  let totalBreaks = 0;
  let totalOrdinary = 0;
  let totalOvertime = 0;
  let totalOT1 = 0;
  let totalOT2 = 0;

  for (let i = 0; i < DAYS.length; i++) {
    const start = formData[DAYS[i] + "Start"] || "";
    const end = formData[DAYS[i] + "End"] || "";
    const notes = formData[DAYS[i] + "Notes"] || "";

    const calc = calcDayHours(start, end);
    totalRaw += calc.rawHrs || 0;
    totalBreaks += calc.breakHrs || 0;
    totalOrdinary += calc.ordinary || 0;
    totalOvertime += calc.overtime || 0;
    totalOT1 += calc.overtime1 || 0;
    totalOT2 += calc.overtime2 || 0;

    row.push(start, end, calc.rawHrs, calc.ordinary, calc.overtime, notes);
  }

  totalRaw = round2(totalRaw);
  totalBreaks = round2(totalBreaks);
  totalOrdinary = round2(totalOrdinary);
  totalOvertime = round2(totalOvertime);
  totalOT1 = round2(totalOT1);
  totalOT2 = round2(totalOT2);

  let status = "OK";
  if (totalRaw > 60) status = "CHECK: >60hrs";
  else if (totalRaw > 45) status = "WARN: >45hrs";

  row.push(totalRaw, totalBreaks, totalOrdinary, totalOvertime);
  row.push(totalOT1, totalOT2);           // Total OT 1.5x / 2x (right after Total Overtime)
  row.push(0);                            // High Risk Hours
  row.push("N");                          // Is Estimate
  row.push("SUBMISSION");                 // Type
  row.push(status);                       // Status
  row.push("");                           // Unavailable Days
  row.push(formData.generalNotes || "");  // General Notes

  sheet.appendRow(row);
  updatePaySummary(ss);
  updateFortnightSummary(ss);
  buildCurrentFortnight(ss);

  return {
    success: true,
    name: formData.staffName,
    weekEnding: formData.weekEnding,
    totalOrdinary: totalOrdinary,
    totalOvertime: totalOvertime
  };
}

// ---------------------------------------------------------------------------
// v2 processing — multi-week, corrections, high-risk hours
// ---------------------------------------------------------------------------

/**
 * Processes a v2 (multi-week + corrections) submission
 */
function processV2(formData) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = createResponseSheet(ss);
  }

  const results = [];

  // Process each week
  for (let i = 0; i < formData.weeks.length; i++) {
    const weekResult = processWeekSubmission(
      ss, sheet, formData.staffName, formData.weeks[i],
      formData.unavailableDays || "", formData.generalNotes || ""
    );
    results.push(weekResult);
  }

  // Process correction if present
  if (formData.correction) {
    processCorrection(ss, sheet, formData.staffName, formData.correction);
  }

  updatePaySummary(ss);
  updateFortnightSummary(ss);
  buildCurrentFortnight(ss);

  // Build summary from first week for response
  const primary = results[0] || {};
  const response = {
    success: true,
    name: formData.staffName,
    weeksProcessed: results.length,
    correctionProcessed: !!formData.correction,
    weekEnding: primary.weekEnding,
    totalOrdinary: primary.totalOrdinary,
    totalOvertime: primary.totalOvertime
  };

  // Send confirmation email if requested
  if (formData.copyEmail) {
    try {
      sendConfirmationEmail(formData, results);
    } catch (emailErr) {
      // Don't fail the submission if email fails
      response.emailError = emailErr.message;
    }
  }

  return response;
}

/**
 * Sends a confirmation email to the staff member with their submitted hours
 */
function sendConfirmationEmail(formData, weekResults) {
  const email = formData.copyEmail;
  if (!email) return;

  const name = formData.staffName;
  const managerEmail = getManagerEmail();
  const weeks = formData.weeks || [];

  let body = "Hi " + name + ",\n\nYour timesheet has been received. Full breakdown below.\n\n";

  let grandOrd = 0, grandOT = 0, grandOT1 = 0, grandOT2 = 0;

  for (let i = 0; i < weeks.length; i++) {
    const wk = weeks[i];
    const res = weekResults[i] || {};

    // Skip a completely empty week
    let hasData = false;
    for (let d = 0; d < DAYS.length; d++) {
      if (wk[DAYS[d] + "Start"] && wk[DAYS[d] + "End"]) { hasData = true; break; }
    }
    if (!hasData) continue;

    body += "Week ending " + wk.weekEnding + "\n";

    for (let d = 0; d < DAYS.length; d++) {
      const start = wk[DAYS[d] + "Start"] || "";
      const end = wk[DAYS[d] + "End"] || "";
      if (!start || !end) continue;

      const calc = calcDayHours(start, end);
      body += "  " + DAYS_TITLE[d] + "  " + start + "-" + end +
              "   raw " + (calc.rawHrs || 0).toFixed(2) +
              "  ord " + (calc.ordinary || 0).toFixed(2) +
              "  OT " + (calc.overtime || 0).toFixed(2);
      if (calc.overtime > 0) {
        body += "  (" + calc.overtime1.toFixed(2) + " @1.5x";
        if (calc.overtime2 > 0) body += " + " + calc.overtime2.toFixed(2) + " @2x";
        body += ")";
      }
      body += "\n";
    }

    const wkOrd = res.totalOrdinary || 0;
    const wkOT = res.totalOvertime || 0;
    const wkOT1 = res.totalOvertime1 || 0;
    const wkOT2 = res.totalOvertime2 || 0;
    body += "  Week totals: " + wkOrd.toFixed(2) + " ordinary, " + wkOT.toFixed(2) + " overtime";
    if (wkOT > 0) body += " (" + wkOT1.toFixed(2) + " @1.5x + " + wkOT2.toFixed(2) + " @2x)";
    body += "\n";
    if (res.highRiskHours > 0) body += "  High risk hours: " + res.highRiskHours + "\n";
    if (res.isEstimate) body += "  (includes estimates)\n";
    body += "\n";

    grandOrd += wkOrd; grandOT += wkOT; grandOT1 += wkOT1; grandOT2 += wkOT2;
  }

  body += "Fortnight total: " + round2(grandOrd).toFixed(2) + " ordinary, " + round2(grandOT).toFixed(2) + " overtime";
  if (grandOT > 0) body += " (" + round2(grandOT1).toFixed(2) + " @1.5x + " + round2(grandOT2).toFixed(2) + " @2x)";
  body += "\n\n";

  if (formData.correction) {
    body += "Correction submitted for week ending " + formData.correction.weekEnding + " (" + formData.correction.day + ")\n\n";
  }
  if (formData.unavailableDays) {
    body += "Upcoming unavailable: " + formData.unavailableDays + "\n";
  }
  if (formData.generalNotes) {
    body += "Notes: " + formData.generalNotes + "\n";
  }

  body += "\nThis is an automated confirmation from Perfection Services Timesheets.";

  const options = {
    to: email,
    subject: "Timesheet received — " + name + " (w/e " + (weekResults[0] || {}).weekEnding + ")",
    body: body,
    name: "Perfection Services Timesheets"
  };
  // CC the manager with the full breakdown (skip if they are the same address)
  if (managerEmail && managerEmail.toLowerCase() !== String(email).toLowerCase()) {
    options.cc = managerEmail;
  }
  MailApp.sendEmail(options);
}

/**
 * Appends a single week's submission row to "Timesheet Responses"
 */
function processWeekSubmission(ss, sheet, staffName, weekData, unavailableDays, generalNotes) {
  const row = [
    new Date(),
    staffName,
    weekData.weekEnding,
  ];

  let totalRaw = 0;
  let totalBreaks = 0;
  let totalOrdinary = 0;
  let totalOvertime = 0;
  let totalOT1 = 0;
  let totalOT2 = 0;

  for (let i = 0; i < DAYS.length; i++) {
    const start = weekData[DAYS[i] + "Start"] || "";
    const end = weekData[DAYS[i] + "End"] || "";
    const notes = weekData[DAYS[i] + "Notes"] || "";

    const calc = calcDayHours(start, end);
    totalRaw += calc.rawHrs || 0;
    totalBreaks += calc.breakHrs || 0;
    totalOrdinary += calc.ordinary || 0;
    totalOvertime += calc.overtime || 0;
    totalOT1 += calc.overtime1 || 0;
    totalOT2 += calc.overtime2 || 0;

    row.push(start, end, calc.rawHrs, calc.ordinary, calc.overtime, notes);
  }

  totalRaw = round2(totalRaw);
  totalBreaks = round2(totalBreaks);
  totalOrdinary = round2(totalOrdinary);
  totalOvertime = round2(totalOvertime);
  totalOT1 = round2(totalOT1);
  totalOT2 = round2(totalOT2);

  let status = "OK";
  if (totalRaw > 60) status = "CHECK: >60hrs";
  else if (totalRaw > 45) status = "WARN: >45hrs";

  const highRiskHours = weekData.highRiskHours || 0;
  const isEstimate = weekData.isEstimate ? "Y" : "N";

  row.push(totalRaw, totalBreaks, totalOrdinary, totalOvertime);
  row.push(totalOT1, totalOT2);           // Total OT 1.5x / 2x (right after Total Overtime)
  row.push(highRiskHours);
  row.push(isEstimate);
  row.push("SUBMISSION");
  row.push(status);
  row.push(unavailableDays);
  row.push(generalNotes);

  sheet.appendRow(row);

  return {
    weekEnding: weekData.weekEnding,
    totalOrdinary: totalOrdinary,
    totalOvertime: totalOvertime,
    totalOvertime1: totalOT1,
    totalOvertime2: totalOT2,
    highRiskHours: highRiskHours,
    isEstimate: weekData.isEstimate || false
  };
}

/**
 * Appends a CORRECTION row — only the corrected day has values
 */
function processCorrection(ss, sheet, staffName, correction) {
  const row = [
    new Date(),
    staffName,
    correction.weekEnding,
  ];

  let totalRaw = 0;
  let totalBreaks = 0;
  let totalOrdinary = 0;
  let totalOvertime = 0;
  let totalOT1 = 0;
  let totalOT2 = 0;

  for (let i = 0; i < DAYS.length; i++) {
    if (DAYS[i] === correction.day) {
      const start = correction.start || "";
      const end = correction.end || "";
      const calc = calcDayHours(start, end);

      totalRaw = calc.rawHrs || 0;
      totalBreaks = calc.breakHrs || 0;
      totalOrdinary = calc.ordinary || 0;
      totalOvertime = calc.overtime || 0;
      totalOT1 = calc.overtime1 || 0;
      totalOT2 = calc.overtime2 || 0;

      row.push(start, end, calc.rawHrs, calc.ordinary, calc.overtime, "");
    } else {
      row.push("", "", "", "", "", "");
    }
  }

  totalRaw = round2(totalRaw);
  totalBreaks = round2(totalBreaks);
  totalOrdinary = round2(totalOrdinary);
  totalOvertime = round2(totalOvertime);
  totalOT1 = round2(totalOT1);
  totalOT2 = round2(totalOT2);

  row.push(totalRaw, totalBreaks, totalOrdinary, totalOvertime);
  row.push(totalOT1, totalOT2);  // Total OT 1.5x / 2x (right after Total Overtime)
  row.push(0);              // High Risk Hours
  row.push("N");            // Is Estimate
  row.push("CORRECTION");   // Type
  row.push("CORRECTION");   // Status
  row.push("");             // Unavailable Days
  row.push("");             // General Notes

  sheet.appendRow(row);
}

// ---------------------------------------------------------------------------
// Shared calculation helpers
// ---------------------------------------------------------------------------

/**
 * Calculates raw hours between two HH:MM time strings
 */
function calcRawHours(start, end) {
  const [sh, sm] = start.split(":").map(Number);
  const [eh, em] = end.split(":").map(Number);
  let hours = (eh * 60 + em - sh * 60 - sm) / 60;
  if (hours < 0) hours += 24;
  return hours;
}

/**
 * Calculates raw, break, ordinary, and overtime hours for a single day
 * Returns object with rawHrs, breakHrs, ordinary, overtime (all "" if no start/end)
 */
function calcDayHours(start, end) {
  if (!start || !end) {
    return { rawHrs: "", breakHrs: 0, ordinary: "", overtime: "", overtime1: 0, overtime2: 0 };
  }

  let rawHrs = calcRawHours(start, end);
  let breakHrs = 0;
  let worked = rawHrs;

  if (rawHrs > 5) {
    worked = rawHrs - 0.5;
    breakHrs = 0.5;
  }

  let ordinary, overtime;
  if (worked > 8.5) {
    ordinary = 8.5;
    overtime = round2(worked - 8.5);
  } else {
    ordinary = round2(worked);
    overtime = 0;
  }

  rawHrs = round2(rawHrs);

  // OT split: first 2h/day at 1.5x, remainder at 2x (totals-level only).
  var split = splitOvertime(overtime);

  return {
    rawHrs: rawHrs, breakHrs: breakHrs, ordinary: ordinary, overtime: overtime,
    overtime1: split.ot1, overtime2: split.ot2
  };
}

/**
 * Splits a single day's overtime into the 1.5x band (first 2h) and the 2x band
 * (everything after). Pure function of the day's overtime, so the summed split
 * always reconciles to Total Overtime.
 */
function splitOvertime(overtime) {
  var ot = Number(overtime) || 0;
  return { ot1: round2(Math.min(ot, 2)), ot2: round2(Math.max(ot - 2, 0)) };
}

/**
 * Sums the per-day Overtime cells of a response row into the 1.5x / 2x split.
 * Derived live (not read from stored columns) so it reconciles for every row,
 * including historical rows whose Total OT 1.5x/2x cells are blank.
 * Day layout: 6 cols/day from index 3; Overtime is the 5th (base + 4).
 */
function overtimeSplitFromRow(row) {
  var ot1 = 0, ot2 = 0;
  for (var d = 0; d < DAYS.length; d++) {
    var dayOT = Number(row[3 + d * 6 + 4]) || 0;
    ot1 += Math.min(dayOT, 2);
    ot2 += Math.max(dayOT - 2, 0);
  }
  return { ot1: round2(ot1), ot2: round2(ot2) };
}

/**
 * Rounds a number to 2 decimal places
 */
function round2(n) {
  return Math.round(n * 100) / 100;
}

// ---------------------------------------------------------------------------
// Sheet creation and formatting
// ---------------------------------------------------------------------------

/**
 * Creates the "Timesheet Responses" sheet with headers
 */
function createResponseSheet(ss) {
  const sheet = ss.insertSheet(SHEET_NAME, 0);
  const headers = buildResponseHeaders();

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length)
    .setFontWeight("bold")
    .setBackground("#6B3FA0")
    .setFontColor("#FFFFFF");
  sheet.setFrozenRows(1);

  return sheet;
}

/**
 * Canonical "Timesheet Responses" header row (Fri-first). Single source of
 * truth shared by createResponseSheet and ensureResponseHeaders so they can't
 * drift. The W16 OT-split columns sit directly after Total Overtime. On the
 * existing live sheet they are added via migrateOtColumns (which INSERTS two
 * columns so existing data shifts with them — no row misalignment, old rows
 * just get blank OT cells).
 */
function buildResponseHeaders() {
  const headers = ["Timestamp", "Name", "Week Ending"];
  for (const day of DAYS_TITLE) {
    headers.push(day + " Start", day + " End", day + " Raw Hrs", day + " Ordinary", day + " Overtime", day + " Notes");
  }
  headers.push(
    "Total Raw", "Total Breaks", "Total Ordinary", "Total Overtime",
    "Total OT 1.5x (first 2h/day)", "Total OT 2x (after 2h)",
    "High Risk Hours", "Is Estimate", "Type", "Status",
    "Unavailable Days", "General Notes"
  );
  return headers;
}

/**
 * Relabels row 1 of an existing "Timesheet Responses" with the canonical
 * Fri-first headers. LABELS ONLY — never touches data rows; the day columns
 * already hold correct Fri-first data, only the header text was stale.
 *
 * NOT wired into doGet/doPost: run this ONCE manually at Runbook Stage 3.6,
 * after a human has re-confirmed the live header + a sample data row are
 * Fri-first. Auto-running would relabel production before that confirmation.
 */
function ensureResponseHeaders(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) return;
  var headers = buildResponseHeaders();
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length)
    .setFontWeight("bold")
    .setBackground("#6B3FA0")
    .setFontColor("#FFFFFF");
  sheet.setFrozenRows(1);
}

/**
 * One-time migration for an EXISTING "Timesheet Responses" sheet that predates
 * the W16 OT-split columns. INSERTS the two OT columns directly after Total
 * Overtime, so existing High Risk…General Notes data shifts right with them —
 * no row misalignment; historical rows simply get blank OT cells. Then relabels
 * the header (which also fixes the stale Mon-first day labels — E2). Idempotent.
 * Run ONCE on the live sheet at cutover, in the quiet window.
 */
function migrateOtColumns(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) return;
  var hdr = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  if (hdr.indexOf("Total OT 1.5x (first 2h/day)") !== -1) {
    ensureResponseHeaders(ss); // already migrated — just (re)apply canonical labels
    return;
  }
  var otCol = hdr.indexOf("Total Overtime"); // 0-based
  if (otCol < 0) return;                      // unexpected layout — do nothing
  sheet.insertColumnsAfter(otCol + 1, 2);     // shift existing data right; blank OT cells for old rows
  ensureResponseHeaders(ss);                  // canonical Fri-first labels incl. OT in the new spot
}

/**
 * Creates the "Settings" sheet if it doesn't exist
 */
function ensureSettingsSheet(ss) {
  let sheet = ss.getSheetByName(SETTINGS_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(SETTINGS_SHEET);
    sheet.getRange("A1").setValue("Fortnight Cycle Start").setFontWeight("bold");
    sheet.getRange("B1").setValue(new Date());
    sheet.getRange("A3").setValue("High Risk Premium ($/hr)").setFontWeight("bold");
    sheet.getRange("B3").setValue(10);
    sheet.setColumnWidth(1, 200);
    sheet.setColumnWidth(2, 220);
  }

  // Self-heal the manager-email row (W16) — added to existing Settings sheets too.
  if (!sheet.getRange("A5").getValue()) {
    sheet.getRange("A5").setValue("Manager Email (CC)").setFontWeight("bold");
    sheet.getRange("B5").setValue("paul@perfectionservices.com.au");
  }

  // Monitor recipients (W16) — label only; left blank for the deployer to fill.
  if (!sheet.getRange("A7").getValue()) {
    sheet.getRange("A7").setValue("Monitor Recipients (comma-sep)").setFontWeight("bold");
  }

  return sheet;
}

/**
 * Gets the manager email to CC on confirmations.
 * Reads Settings!B5 first, falls back to Script Properties, then a default.
 * Mirrors getCycleStart's resilient pattern.
 */
function getManagerEmail() {
  var props = PropertiesService.getScriptProperties();
  var DEFAULT_MANAGER = "paul@perfectionservices.com.au";

  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var settingsSheet = ensureSettingsSheet(ss);
    var val = settingsSheet.getRange("B5").getValue();
    if (val && String(val).indexOf("@") !== -1) {
      var email = String(val).trim();
      props.setProperty("managerEmail", email);
      return email;
    }
  } catch (e) {
    // Settings sheet inaccessible — fall through to backup
  }

  var backup = props.getProperty("managerEmail");
  if (backup) return backup;

  return DEFAULT_MANAGER;
}

// ---------------------------------------------------------------------------
// Pay Summary
// ---------------------------------------------------------------------------

/**
 * Rebuilds the "Pay Summary" tab from Timesheet Responses data
 * Excludes CORRECTION rows (those are handled by Fortnight Summary)
 */
function updatePaySummary(ss) {
  let summary = ss.getSheetByName(SUMMARY_SHEET);
  const headers = [
    "Name", "Week Ending", "Total Raw Hrs", "Breaks Deducted",
    "Ordinary Hrs", "Overtime Hrs", "OT 1.5x Hrs", "OT 2x Hrs", "High Risk Hours",
    "Is Estimate", "Type", "Status"
  ];

  if (!summary) {
    summary = ss.insertSheet(SUMMARY_SHEET);
  }

  // Always rewrite headers (handles v1 → v2 upgrade)
  summary.getRange(1, 1, 1, headers.length).setValues([headers]);
  summary.getRange(1, 1, 1, headers.length)
    .setFontWeight("bold")
    .setBackground("#6B3FA0")
    .setFontColor("#FFFFFF");
  summary.setFrozenRows(1);
  summary.getRange("A1").setNote(CALC_SHEET_NOTE);

  const responses = ss.getSheetByName(SHEET_NAME);
  if (!responses) return;

  const data = responses.getDataRange().getValues();
  if (data.length < 2) return;

  if (summary.getLastRow() > 1) {
    summary.getRange(2, 1, summary.getLastRow() - 1, headers.length).clearContent();
  }

  const hdr = data[0];
  const totalRawCol = hdr.indexOf("Total Raw");
  const totalBreaksCol = hdr.indexOf("Total Breaks");
  const totalOrdCol = hdr.indexOf("Total Ordinary");
  const totalOTCol = hdr.indexOf("Total Overtime");
  const highRiskCol = hdr.indexOf("High Risk Hours");
  const isEstimateCol = hdr.indexOf("Is Estimate");
  const typeCol = hdr.indexOf("Type");
  const statusCol = hdr.indexOf("Status");

  const summaryData = [];
  for (let i = 1; i < data.length; i++) {
    // Skip CORRECTION rows — they're merged in Fortnight Summary
    const rowType = typeCol >= 0 ? data[i][typeCol] : "";
    if (rowType === "CORRECTION") continue;

    const split = overtimeSplitFromRow(data[i]);
    summaryData.push([
      data[i][1],                                               // Name
      data[i][2],                                               // Week Ending
      totalRawCol >= 0 ? data[i][totalRawCol] : "",             // Total Raw Hrs
      totalBreaksCol >= 0 ? data[i][totalBreaksCol] : "",       // Breaks Deducted
      totalOrdCol >= 0 ? data[i][totalOrdCol] : "",             // Ordinary Hrs
      totalOTCol >= 0 ? data[i][totalOTCol] : "",               // Overtime Hrs
      split.ot1,                                                // OT 1.5x Hrs
      split.ot2,                                                // OT 2x Hrs
      highRiskCol >= 0 ? data[i][highRiskCol] : 0,              // High Risk Hours
      isEstimateCol >= 0 ? data[i][isEstimateCol] : "N",        // Is Estimate
      typeCol >= 0 ? data[i][typeCol] : "SUBMISSION",           // Type
      statusCol >= 0 ? data[i][statusCol] : ""                  // Status
    ]);
  }

  if (summaryData.length > 0) {
    summary.getRange(2, 1, summaryData.length, headers.length).setValues(summaryData);
  }
}

// ---------------------------------------------------------------------------
// Fortnight Summary
// ---------------------------------------------------------------------------

/**
 * Rebuilds the "Fortnight Summary" tab.
 *
 * Groups weeks into fortnights based on a cycle start date from Settings,
 * applies corrections, and calculates totals.
 */
function updateFortnightSummary(ss) {
  const cycleStart = getCycleStart();
  const settingsSheet = ensureSettingsSheet(ss);
  const hrPremium = settingsSheet.getRange("B3").getValue() || 10;

  const responses = ss.getSheetByName(SHEET_NAME);
  if (!responses) return;

  const data = responses.getDataRange().getValues();
  if (data.length < 2) return;

  const hdr = data[0];
  const colIdx = buildColumnIndex(hdr);

  // Separate submissions and corrections by person
  const submissions = {};  // { name: [ { weekEnding, ordinary, overtime, hrHrs, isEstimate, dayData } ] }
  const corrections = {};  // { name: [ { weekEnding, day, ... } ] }

  for (let i = 1; i < data.length; i++) {
    const name = data[i][1];
    const weekEnding = data[i][2];
    const rowType = colIdx.type >= 0 ? data[i][colIdx.type] : "SUBMISSION";

    if (rowType === "CORRECTION") {
      if (!corrections[name]) corrections[name] = [];
      corrections[name].push(extractCorrectionData(data[i], hdr, colIdx));
    } else {
      if (!submissions[name]) submissions[name] = [];
      submissions[name].push(extractSubmissionData(data[i], colIdx));
    }
  }

  // Apply corrections to submissions
  for (const name in corrections) {
    if (!submissions[name]) continue;
    for (const corr of corrections[name]) {
      applyCorrectionToSubmissions(submissions[name], corr);
    }
  }

  // Group into fortnights and build output rows
  const outputRows = [];
  const allNames = Object.keys(submissions).sort();

  for (const name of allNames) {
    const personWeeks = submissions[name].sort(function(a, b) {
      return parseWeekEnding(a.weekEnding) - parseWeekEnding(b.weekEnding);
    });

    // Assign each week to a fortnight bucket
    const fortnights = groupIntoFortnights(personWeeks, cycleStart);

    for (const fn of fortnights) {
      const wk1 = fn.week1;
      const wk2 = fn.week2;

      const wk1Ord = wk1 ? wk1.totalOrdinary : 0;
      const wk1OT = wk1 ? wk1.totalOvertime : 0;
      const wk1OT1 = wk1 ? (wk1.totalOvertime1 || 0) : 0;
      const wk1OT2 = wk1 ? (wk1.totalOvertime2 || 0) : 0;
      const wk1HR = wk1 ? wk1.highRiskHours : 0;
      const wk2Ord = wk2 ? wk2.totalOrdinary : 0;
      const wk2OT = wk2 ? wk2.totalOvertime : 0;
      const wk2OT1 = wk2 ? (wk2.totalOvertime1 || 0) : 0;
      const wk2OT2 = wk2 ? (wk2.totalOvertime2 || 0) : 0;
      const wk2HR = wk2 ? wk2.highRiskHours : 0;

      const totalOrd = round2(wk1Ord + wk2Ord);
      const totalOT = round2(wk1OT + wk2OT);
      const totalOT1 = round2(wk1OT1 + wk2OT1);
      const totalOT2 = round2(wk1OT2 + wk2OT2);
      const totalHR = round2(wk1HR + wk2HR);
      const hrPremiumVal = round2(totalHR * hrPremium);

      // Determine status
      let status;
      const hasWk1 = !!wk1;
      const hasWk2 = !!wk2;
      const hasEstimate = (wk1 && wk1.isEstimate === "Y") || (wk2 && wk2.isEstimate === "Y");

      if (hasWk1 && hasWk2 && !hasEstimate) {
        status = "Complete";
      } else if (hasWk1 && hasWk2 && hasEstimate) {
        status = "Complete (estimates)";
      } else if (hasWk1 || hasWk2) {
        status = "Partial";
      } else {
        continue; // "Missing" — don't show
      }

      outputRows.push([
        name,
        formatDate(fn.fortnightStart),
        formatDate(fn.fortnightEnd),
        wk1 ? wk1.weekEnding : "",
        wk1 ? wk1Ord : "",
        wk1 ? wk1OT : "",
        wk1 ? wk1OT1 : "",
        wk1 ? wk1OT2 : "",
        wk1 ? wk1HR : "",
        wk2 ? wk2.weekEnding : "",
        wk2 ? wk2Ord : "",
        wk2 ? wk2OT : "",
        wk2 ? wk2OT1 : "",
        wk2 ? wk2OT2 : "",
        wk2 ? wk2HR : "",
        totalOrd,
        totalOT,
        totalOT1,
        totalOT2,
        totalHR,
        hrPremiumVal,
        status
      ]);
    }
  }

  // Write to sheet
  const fnHeaders = [
    "Name", "Fortnight Start", "Fortnight End",
    "Wk1 Ending", "Wk1 Ordinary", "Wk1 Overtime", "Wk1 OT 1.5x", "Wk1 OT 2x", "Wk1 HR Hrs",
    "Wk2 Ending", "Wk2 Ordinary", "Wk2 Overtime", "Wk2 OT 1.5x", "Wk2 OT 2x", "Wk2 HR Hrs",
    "Total Ordinary", "Total Overtime", "Total OT 1.5x", "Total OT 2x", "Total High Risk",
    "HR Premium ($" + hrPremium + "/hr)", "Status"
  ];

  let fnSheet = ss.getSheetByName(FORTNIGHT_SHEET);
  if (!fnSheet) {
    fnSheet = ss.insertSheet(FORTNIGHT_SHEET);
  }

  // Clear everything and rewrite
  fnSheet.clearContents();
  fnSheet.clearFormats();

  fnSheet.getRange(1, 1, 1, fnHeaders.length).setValues([fnHeaders]);
  fnSheet.getRange(1, 1, 1, fnHeaders.length)
    .setFontWeight("bold")
    .setBackground("#6B3FA0")
    .setFontColor("#FFFFFF");
  fnSheet.setFrozenRows(1);
  fnSheet.getRange("A1").setNote(CALC_SHEET_NOTE);

  if (outputRows.length > 0) {
    fnSheet.getRange(2, 1, outputRows.length, fnHeaders.length).setValues(outputRows);

    // Colour-code the Status column
    const statusColNum = fnHeaders.length; // last column
    for (let r = 0; r < outputRows.length; r++) {
      const statusCell = fnSheet.getRange(r + 2, statusColNum);
      const st = outputRows[r][fnHeaders.length - 1];
      if (st === "Complete") {
        statusCell.setBackground("#C6EFCE"); // green
      } else if (st === "Partial") {
        statusCell.setBackground("#FCD5B4"); // orange
      } else if (st === "Complete (estimates)") {
        statusCell.setBackground("#FFFFCC"); // yellow
      }
    }
  }
}

// ---------------------------------------------------------------------------
// Fortnight Summary helpers
// ---------------------------------------------------------------------------

/**
 * Builds a lookup of key column indices from the header row
 */
function buildColumnIndex(hdr) {
  return {
    totalRaw: hdr.indexOf("Total Raw"),
    totalBreaks: hdr.indexOf("Total Breaks"),
    totalOrdinary: hdr.indexOf("Total Ordinary"),
    totalOvertime: hdr.indexOf("Total Overtime"),
    highRisk: hdr.indexOf("High Risk Hours"),
    isEstimate: hdr.indexOf("Is Estimate"),
    type: hdr.indexOf("Type"),
    status: hdr.indexOf("Status")
  };
}

/**
 * Extracts submission data from a response row
 */
function extractSubmissionData(row, colIdx) {
  var split = overtimeSplitFromRow(row);
  return {
    weekEnding: row[2],
    totalOrdinary: colIdx.totalOrdinary >= 0 ? (Number(row[colIdx.totalOrdinary]) || 0) : 0,
    totalOvertime: colIdx.totalOvertime >= 0 ? (Number(row[colIdx.totalOvertime]) || 0) : 0,
    totalOvertime1: split.ot1,
    totalOvertime2: split.ot2,
    highRiskHours: colIdx.highRisk >= 0 ? (Number(row[colIdx.highRisk]) || 0) : 0,
    isEstimate: colIdx.isEstimate >= 0 ? row[colIdx.isEstimate] : "N",
    // Store per-day data for correction merging
    dayData: extractDayData(row)
  };
}

/**
 * Extracts per-day start/end/hours from a response row
 * Each day occupies 6 columns: Start, End, Raw Hrs, Ordinary, Overtime, Notes
 * Starting at column index 3
 */
function extractDayData(row) {
  const result = {};
  for (let d = 0; d < DAYS.length; d++) {
    const base = 3 + d * 6;
    result[DAYS[d]] = {
      start: row[base] || "",
      end: row[base + 1] || "",
      rawHrs: row[base + 2] || 0,
      ordinary: row[base + 3] || 0,
      overtime: row[base + 4] || 0,
      notes: row[base + 5] || ""
    };
  }
  return result;
}

/**
 * Extracts correction data from a response row
 */
function extractCorrectionData(row, hdr, colIdx) {
  const weekEnding = row[2];
  // Find which day has data
  let corrDay = null;
  const dayData = extractDayData(row);

  for (const day of DAYS) {
    if (dayData[day].start && dayData[day].end) {
      corrDay = day;
      break;
    }
  }

  return {
    weekEnding: weekEnding,
    day: corrDay,
    dayData: corrDay ? dayData[corrDay] : null
  };
}

/**
 * Applies a correction to the matching submission (same week ending).
 * Overrides that day's hours and recalculates totals.
 */
function applyCorrectionToSubmissions(personSubmissions, corr) {
  if (!corr.day || !corr.dayData) return;

  for (let i = 0; i < personSubmissions.length; i++) {
    const sub = personSubmissions[i];
    if (normaliseWeekEnding(sub.weekEnding) === normaliseWeekEnding(corr.weekEnding)) {
      // Override the corrected day
      sub.dayData[corr.day] = corr.dayData;

      // Recalculate totals from day data (incl. the 1.5x/2x split, derived per day)
      let totalOrdinary = 0;
      let totalOvertime = 0;
      let totalOT1 = 0;
      let totalOT2 = 0;
      for (const day of DAYS) {
        totalOrdinary += Number(sub.dayData[day].ordinary) || 0;
        var dayOT = Number(sub.dayData[day].overtime) || 0;
        totalOvertime += dayOT;
        totalOT1 += Math.min(dayOT, 2);
        totalOT2 += Math.max(dayOT - 2, 0);
      }
      sub.totalOrdinary = round2(totalOrdinary);
      sub.totalOvertime = round2(totalOvertime);
      sub.totalOvertime1 = round2(totalOT1);
      sub.totalOvertime2 = round2(totalOT2);
      break;
    }
  }
}

/**
 * Normalises a week ending value to a comparable string (YYYY-MM-DD)
 */
function normaliseWeekEnding(we) {
  if (we instanceof Date) {
    return Utilities.formatDate(we, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return String(we);
}

/**
 * Parses a week ending value to a Date for sorting
 */
function parseWeekEnding(we) {
  if (we instanceof Date) return we;
  return new Date(we);
}

/**
 * Formats a Date as YYYY-MM-DD string
 */
function formatDate(d) {
  if (!(d instanceof Date)) return String(d);
  return Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd");
}

/**
 * Groups an array of week submissions into fortnight buckets
 * based on a cycle start date.
 *
 * Returns array of { fortnightStart, fortnightEnd, week1, week2 }
 */
function groupIntoFortnights(personWeeks, cycleStart) {
  // Map each week to its fortnight bucket number
  const buckets = {}; // bucketNum -> { week1, week2, fortnightStart, fortnightEnd }

  for (const week of personWeeks) {
    const weekEndDate = parseWeekEnding(week.weekEnding);
    // Week start is 6 days before week ending (Fri for a Thu week-ending)
    const weekStartDate = new Date(weekEndDate);
    weekStartDate.setDate(weekStartDate.getDate() - 6);

    // Calculate days since cycle start
    const msPerDay = 86400000;
    const daysSinceCycle = Math.floor((weekStartDate - cycleStart) / msPerDay);
    const bucketNum = Math.floor(daysSinceCycle / 14);

    if (!buckets[bucketNum]) {
      // Calculate fortnight start and end dates for this bucket
      const fnStart = new Date(cycleStart);
      fnStart.setDate(fnStart.getDate() + bucketNum * 14);
      const fnEnd = new Date(fnStart);
      fnEnd.setDate(fnEnd.getDate() + 13);

      buckets[bucketNum] = {
        fortnightStart: fnStart,
        fortnightEnd: fnEnd,
        week1: null,
        week2: null
      };
    }

    // Determine if this is week 1 or week 2 within the fortnight
    const fnStart = buckets[bucketNum].fortnightStart;
    const daysIntoFortnight = Math.floor((weekStartDate - fnStart) / msPerDay);

    if (daysIntoFortnight < 7) {
      buckets[bucketNum].week1 = week;
    } else {
      buckets[bucketNum].week2 = week;
    }
  }

  // Sort buckets by number and return
  const sortedKeys = Object.keys(buckets).map(Number).sort(function(a, b) { return a - b; });
  return sortedKeys.map(function(k) { return buckets[k]; });
}

// ---------------------------------------------------------------------------
// "This Fortnight" dashboard — payday-focused current-period view for Paul.
// Pay runs Thursday night (last day of the fortnight); this shows who's in,
// who's still out (chase list), and the totals to pay. Rebuilds on each submit.
// ---------------------------------------------------------------------------

/**
 * Rebuilds the "This Fortnight" tab: every staff member (joined from Staff List)
 * with their status for the CURRENT fortnight — Complete / Partial / Not in —
 * sorted action-items first, with a ready-to-pay banner and totals. Never throws
 * (wrapped) so it can't block a submission.
 */
function buildCurrentFortnight(ss) {
  try {
    ss = ss || SpreadsheetApp.getActiveSpreadsheet();
    var tz = Session.getScriptTimeZone(), msPerDay = 86400000;

    // Current fortnight window (same bucketing as getPayPeriod)
    var cycleStart = getCycleStart();
    var today = new Date();
    var todayMid = new Date(today.getFullYear(), today.getMonth(), today.getDate());
    var cycleMid = new Date(cycleStart.getFullYear(), cycleStart.getMonth(), cycleStart.getDate());
    var bucket = Math.floor(Math.round((todayMid - cycleMid) / msPerDay) / 14);
    var fnStart = new Date(cycleStart); fnStart.setDate(fnStart.getDate() + bucket * 14);
    var fnEnd = new Date(fnStart); fnEnd.setDate(fnEnd.getDate() + 13);
    var w1End = new Date(fnStart); w1End.setDate(w1End.getDate() + 6);
    var w1EndStr = formatDate(w1End), w2EndStr = formatDate(fnEnd);
    var daysToPay = Math.round((new Date(fnEnd.getFullYear(), fnEnd.getMonth(), fnEnd.getDate()) - todayMid) / msPerDay);

    // Gather current-fortnight submissions per person (corrections merged)
    var byPerson = {};
    var responses = ss.getSheetByName(SHEET_NAME);
    if (responses) {
      var data = responses.getDataRange().getValues();
      if (data.length >= 2) {
        var hdr = data[0], colIdx = buildColumnIndex(hdr), subs = {}, corrs = {};
        for (var i = 1; i < data.length; i++) {
          var nm = data[i][1];
          var t = colIdx.type >= 0 ? data[i][colIdx.type] : "SUBMISSION";
          if (t === "CORRECTION") (corrs[nm] = corrs[nm] || []).push(extractCorrectionData(data[i], hdr, colIdx));
          else (subs[nm] = subs[nm] || []).push(extractSubmissionData(data[i], colIdx));
        }
        for (var cn in corrs) if (subs[cn]) corrs[cn].forEach(function(c) { applyCorrectionToSubmissions(subs[cn], c); });
        for (var sn in subs) subs[sn].forEach(function(s) {
          var we = normaliseWeekEnding(s.weekEnding);
          if (we === w1EndStr) (byPerson[sn] = byPerson[sn] || {}).w1 = s;
          else if (we === w2EndStr) (byPerson[sn] = byPerson[sn] || {}).w2 = s;
        });
      }
    }

    // Every staff member + any extra submitters (de-duped by name, defensively)
    var rawNames = getStaffList().map(function(s) { return s.name; });
    for (var bn in byPerson) if (rawNames.indexOf(bn) === -1) rawNames.push(bn);
    var names = [], seen = {};
    rawNames.forEach(function(n) { var k = String(n).trim().toLowerCase(); if (k && !seen[k]) { seen[k] = 1; names.push(n); } });

    var rows = [], tot = { ord: 0, ot1: 0, ot2: 0, hr: 0 }, nIn = 0, nPart = 0, nOut = 0, outNames = [];
    names.forEach(function(name) {
      var p = byPerson[name] || {}, w1 = p.w1, w2 = p.w2, hasW1 = !!w1, hasW2 = !!w2;
      var est = (w1 && w1.isEstimate === "Y") || (w2 && w2.isEstimate === "Y");
      var status, sort;
      if (hasW1 && hasW2) { status = est ? "Complete (est)" : "Complete"; sort = 3; nIn++; }
      else if (hasW1 || hasW2) { status = "Partial"; sort = 2; nPart++; outNames.push(name + " (part)"); }
      else { status = "Not in"; sort = 1; nOut++; outNames.push(name); }
      var ord = round2((w1 ? w1.totalOrdinary : 0) + (w2 ? w2.totalOrdinary : 0));
      var ot1 = round2((w1 ? (w1.totalOvertime1 || 0) : 0) + (w2 ? (w2.totalOvertime1 || 0) : 0));
      var ot2 = round2((w1 ? (w1.totalOvertime2 || 0) : 0) + (w2 ? (w2.totalOvertime2 || 0) : 0));
      var hr = round2((w1 ? w1.highRiskHours : 0) + (w2 ? w2.highRiskHours : 0));
      if (hasW1 || hasW2) { tot.ord += ord; tot.ot1 += ot1; tot.ot2 += ot2; tot.hr += hr; }
      var flags = [];
      if ((w1 ? (w1.totalOrdinary + w1.totalOvertime) : 0) > 45 || (w2 ? (w2.totalOrdinary + w2.totalOvertime) : 0) > 45) flags.push(">45h/wk");
      if (est) flags.push("estimate");
      rows.push([name, status,
        hasW1 ? round2(w1.totalOrdinary + w1.totalOvertime) : "",
        hasW2 ? round2(w2.totalOrdinary + w2.totalOvertime) : "",
        (hasW1 || hasW2) ? ord : "", (hasW1 || hasW2) ? ot1 : "", (hasW1 || hasW2) ? ot2 : "",
        (hasW1 || hasW2) ? hr : "", flags.join(", "), sort]);
    });
    rows.sort(function(a, b) { return a[9] - b[9] || (a[0] < b[0] ? -1 : 1); });
    rows.forEach(function(r) { r.pop(); });

    // Write the sheet (no merges — banner text overflows a coloured row, robust to rebuilds)
    var COLS = 9;
    var sheet = ss.getSheetByName(CURRENT_SHEET) || ss.insertSheet(CURRENT_SHEET, 0);
    sheet.clear();
    var total = nIn + nPart + nOut, ready = (nOut === 0 && nPart === 0 && nIn > 0);
    var range = Utilities.formatDate(fnStart, tz, "d MMM") + " → Thu " + Utilities.formatDate(fnEnd, tz, "d MMM yyyy");
    var payWhen = daysToPay <= 0 ? "TODAY" : (daysToPay === 1 ? "tomorrow" : "in " + daysToPay + " days");

    function bar(r, text, bg, fc, size) {
      sheet.getRange(r, 1, 1, COLS).setBackground(bg);
      sheet.getRange(r, 1).setValue(text).setFontWeight("bold").setFontColor(fc || "#FFF").setFontSize(size || 11).setWrap(false);
    }
    bar(1, "THIS FORTNIGHT  —  " + range + "      💰 PAYDAY: Thu " + Utilities.formatDate(fnEnd, tz, "d MMM") + " (" + payWhen + ")", "#6B3FA0", "#FFF", 13);
    bar(2, ready ? ("✓ READY TO PAY — " + nIn + " of " + total + " submitted")
                 : ("⚠ NOT READY — " + (nOut + nPart) + " still out: " + outNames.slice(0, 10).join(", ") + (outNames.length > 10 ? " …" : "")),
        ready ? "#C6EFCE" : "#FFC7CE", "#222", 12);
    bar(3, "Totals to pay:  " + round2(tot.ord).toFixed(2) + " ordinary   ·   " + round2(tot.ot1 + tot.ot2).toFixed(2) +
           " OT (" + round2(tot.ot1).toFixed(2) + " @1.5× / " + round2(tot.ot2).toFixed(2) + " @2×)   ·   " +
           round2(tot.hr).toFixed(2) + " high-risk", "#EDE7F6", "#333", 11);
    sheet.getRange(4, 1).setValue("⚠ CALCULATED SHEET — DO NOT EDIT. Rebuilds automatically on every submission (and via Timesheets → Refresh This Fortnight).")
      .setFontColor("#C0392B").setFontWeight("bold").setFontSize(10);

    var TH = ["Name", "Status", "Wk1 hrs", "Wk2 hrs", "Total Ord", "OT 1.5x", "OT 2x", "High Risk", "Flags"];
    sheet.getRange(5, 1, 1, COLS).setValues([TH]).setFontWeight("bold").setBackground("#6B3FA0").setFontColor("#FFF");
    if (rows.length) {
      sheet.getRange(6, 1, rows.length, COLS).setValues(rows);
      for (var r = 0; r < rows.length; r++) {
        var st = rows[r][1], bg = st.indexOf("Complete") === 0 ? "#C6EFCE" : st === "Partial" ? "#FCD5B4" : st === "Not in" ? "#FFC7CE" : null;
        if (st.indexOf("(est)") > -1) bg = "#FFEB9C";
        if (bg) sheet.getRange(6 + r, 2).setBackground(bg);
      }
    }
    var trow = 6 + rows.length;
    sheet.getRange(trow, 1, 1, COLS).setValues([["TOTAL", nIn + "/" + total + " in", "", "", round2(tot.ord), round2(tot.ot1), round2(tot.ot2), round2(tot.hr), ""]])
      .setFontWeight("bold").setBackground("#EDE7F6");
    sheet.getRange(trow + 2, 1).setValue("Refreshed " + Utilities.formatDate(new Date(), tz, "EEE d MMM, h:mm a") + "  ·  rebuilds on every submission")
      .setFontColor("#999").setFontSize(10);
    sheet.setFrozenRows(5);
    sheet.setColumnWidth(1, 150); sheet.setColumnWidth(2, 110); sheet.setColumnWidth(9, 170);
    return { fortnight: range, in: nIn, partial: nPart, notIn: nOut };
  } catch (e) {
    return { error: String(e) };
  }
}

// ---------------------------------------------------------------------------
// Server-side draft persistence
// ---------------------------------------------------------------------------

/**
 * Creates the "Drafts" sheet if it doesn't exist
 */
function ensureDraftsSheet(ss) {
  var sheet = ss.getSheetByName(DRAFTS_SHEET);
  if (sheet) return sheet;
  sheet = ss.insertSheet(DRAFTS_SHEET);
  sheet.getRange(1, 1, 1, 5).setValues([["Email", "WeekEnding", "Prefix", "DraftJSON", "LastSaved"]]);
  sheet.getRange(1, 1, 1, 5)
    .setFontWeight("bold")
    .setBackground("#6B3FA0")
    .setFontColor("#FFFFFF");
  sheet.setFrozenRows(1);
  return sheet;
}

/**
 * Finds the row number for a draft matching email + weekEnding + prefix.
 * Returns -1 if not found.
 */
function findDraftRow(sheet, email, weekEnding, prefix) {
  if (sheet.getLastRow() < 2) return -1;
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues();
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]).toLowerCase().trim() === email &&
        normaliseWeekEnding(data[i][1]) === weekEnding &&
        String(data[i][2]) === prefix) {
      return i + 2;
    }
  }
  return -1;
}

/**
 * Saves a draft to the Drafts sheet (upsert by email + weekEnding + prefix)
 */
function saveDraftToSheet(formData) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ensureDraftsSheet(ss);
  var email = (formData.email || "").toLowerCase().trim();
  var weekEnding = formData.weekEnding || "";
  var prefix = formData.prefix || "w1";
  var draft = formData.draft || {};
  var draftJson = JSON.stringify(draft);

  // Append-only history of every save received (records what the client sent,
  // even when the guard below skips the upsert). Never throws.
  appendDraftHistory(email, weekEnding, prefix, draftJson);

  var row = findDraftRow(sheet, email, weekEnding, prefix);

  // Empty-draft guard: a blank incoming draft must never overwrite a populated
  // saved one (the May failure mode). Empty-over-empty and populated-over-anything
  // still write normally.
  if (row > 0 && isDraftEmpty(draft)) {
    var existing = null;
    try { existing = JSON.parse(sheet.getRange(row, 4).getValue()); } catch (e) {}
    if (existing && !isDraftEmpty(existing)) {
      return ContentService
        .createTextOutput(JSON.stringify({ success: true, skipped: "empty-draft-guard" }))
        .setMimeType(ContentService.MimeType.JSON);
    }
  }

  if (row > 0) {
    sheet.getRange(row, 4).setValue(draftJson);
    sheet.getRange(row, 5).setValue(new Date());
  } else {
    sheet.appendRow([email, weekEnding, prefix, draftJson, new Date()]);
  }

  return ContentService
    .createTextOutput(JSON.stringify({ success: true }))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Loads a draft from the Drafts sheet. Returns the parsed draft object or null.
 */
function loadDraftFromSheet(email, weekEnding, prefix) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(DRAFTS_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return null;

  var row = findDraftRow(sheet, email, weekEnding, prefix);
  if (row < 0) return null;

  var json = sheet.getRange(row, 4).getValue();
  try { return JSON.parse(json); } catch(e) { return null; }
}

/**
 * Clears a draft from the Drafts sheet
 */
function clearDraftFromSheet(formData) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(DRAFTS_SHEET);

  if (sheet && sheet.getLastRow() >= 2) {
    var email = (formData.email || "").toLowerCase().trim();
    var weekEnding = formData.weekEnding || "";
    var prefix = formData.prefix || "w1";

    var row = findDraftRow(sheet, email, weekEnding, prefix);
    if (row > 0) {
      sheet.deleteRow(row);
    }
  }

  return ContentService
    .createTextOutput(JSON.stringify({ success: true }))
    .setMimeType(ContentService.MimeType.JSON);
}

// ---------------------------------------------------------------------------
// Submission Log + Draft History (diagnostic backbone)
// ---------------------------------------------------------------------------

/**
 * Creates the "Submission Log" sheet if it doesn't exist.
 * Append-only audit of every submission POST and its outcome.
 */
function ensureSubmissionLogSheet(ss) {
  var sheet = ss.getSheetByName(SUBMISSION_LOG_SHEET);
  if (sheet) return sheet;
  sheet = ss.insertSheet(SUBMISSION_LOG_SHEET);
  sheet.getRange(1, 1, 1, 5).setValues([["Timestamp", "Email", "Action", "Raw Payload", "Result"]]);
  sheet.getRange(1, 1, 1, 5)
    .setFontWeight("bold")
    .setBackground("#6B3FA0")
    .setFontColor("#FFFFFF");
  sheet.setFrozenRows(1);
  return sheet;
}

/**
 * Creates the "Draft History" sheet if it doesn't exist.
 * Append-only — every draft save is recorded and never updated or deleted.
 */
function ensureDraftHistorySheet(ss) {
  var sheet = ss.getSheetByName(DRAFT_HISTORY_SHEET);
  if (sheet) return sheet;
  sheet = ss.insertSheet(DRAFT_HISTORY_SHEET);
  sheet.getRange(1, 1, 1, 5).setValues([["Timestamp", "Email", "Week Ending", "Prefix", "Raw Draft JSON"]]);
  sheet.getRange(1, 1, 1, 5)
    .setFontWeight("bold")
    .setBackground("#6B3FA0")
    .setFontColor("#FFFFFF");
  sheet.setFrozenRows(1);
  return sheet;
}

/**
 * Appends a row to the Submission Log capturing the raw payload BEFORE processing.
 * Returns the row number (for a later result update), or -1 on any failure.
 * Logging must never block or fail a submission.
 */
function logSubmission(email, action, rawPayload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ensureSubmissionLogSheet(ss);
    sheet.appendRow([new Date(), email, action, rawPayload, "RECEIVED"]);
    return sheet.getLastRow();
  } catch (e) {
    return -1;
  }
}

/**
 * Updates the Result cell of a previously-logged submission row.
 * No-op on an invalid row. Never throws.
 */
function updateSubmissionLogResult(row, result) {
  if (!row || row < 2) return;
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SUBMISSION_LOG_SHEET);
    if (sheet && row <= sheet.getLastRow()) {
      sheet.getRange(row, 5).setValue(result);
    }
  } catch (e) {}
}

/**
 * Appends a row to the append-only Draft History. Never throws.
 */
function appendDraftHistory(email, weekEnding, prefix, draftJson) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ensureDraftHistorySheet(ss);
    sheet.appendRow([new Date(), email, weekEnding, prefix, draftJson]);
  } catch (e) {}
}

/**
 * Returns true if a draft has no usable hours: all 7 days blank (no start/end
 * times) and no high-risk hours. Notes alone don't count as data worth keeping.
 * Day fields match collectDraftData() in index.html: startH/startM/endH/endM.
 */
function isDraftEmpty(draft) {
  if (!draft) return true;
  for (var i = 0; i < DAYS.length; i++) {
    var d = draft[DAYS[i]];
    if (d && (d.startH || d.startM || d.endH || d.endM)) return false;
  }
  var hr = parseFloat(draft.highRiskHours);
  if (hr && hr > 0) return false;
  return true;
}

// ---------------------------------------------------------------------------
// Resilient settings (Script Properties survive sheet deletion)
// ---------------------------------------------------------------------------

/**
 * Gets the fortnight cycle start date.
 * Reads from Sheet first, falls back to Script Properties if sheet is missing.
 * Always syncs to Script Properties so they stay current.
 */
function getCycleStart() {
  var props = PropertiesService.getScriptProperties();

  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var settingsSheet = ensureSettingsSheet(ss);
    var val = settingsSheet.getRange("B1").getValue();
    if (val) {
      var d = new Date(val);
      // Sync to Script Properties as backup
      props.setProperty("cycleStart", Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd"));
      return d;
    }
  } catch(e) {
    // Sheet may be inaccessible — fall through to backup
  }

  // Fallback: read from Script Properties
  var backup = props.getProperty("cycleStart");
  if (backup) return new Date(backup + "T00:00:00");

  // Last resort hardcoded fallback
  return new Date("2026-03-13T00:00:00");
}

// ---------------------------------------------------------------------------
// Automated backup
// ---------------------------------------------------------------------------

/**
 * Copies all submission data to a backup spreadsheet.
 * Run manually or set up a daily time-driven trigger:
 *   Triggers → Add Trigger → dailyBackup → Time-driven → Day timer → 2am-3am
 */
function dailyBackup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var props = PropertiesService.getScriptProperties();

  // Get or create backup spreadsheet
  var backupId = props.getProperty("backupSheetId");
  var backup;

  if (backupId) {
    try { backup = SpreadsheetApp.openById(backupId); } catch(e) { backup = null; }
  }

  if (!backup) {
    backup = SpreadsheetApp.create("Perfection Timesheets BACKUP — " + ss.getName());
    props.setProperty("backupSheetId", backup.getId());
    // Move to same folder as source
    var sourceFile = DriveApp.getFileById(ss.getId());
    var folders = sourceFile.getParents();
    if (folders.hasNext()) {
      var folder = folders.next();
      DriveApp.getFileById(backup.getId()).moveTo(folder);
    }
  }

  // Copy each important sheet
  var sheetsToCopy = [
    SHEET_NAME, STAFF_SHEET, SETTINGS_SHEET, SUMMARY_SHEET, FORTNIGHT_SHEET,
    DRAFTS_SHEET, DRAFT_HISTORY_SHEET, SUBMISSION_LOG_SHEET
  ];
  for (var i = 0; i < sheetsToCopy.length; i++) {
    var source = ss.getSheetByName(sheetsToCopy[i]);
    if (!source) continue;

    var target = backup.getSheetByName(sheetsToCopy[i]);
    if (target) {
      target.clearContents();
      target.clearFormats();
    } else {
      target = backup.insertSheet(sheetsToCopy[i]);
    }

    var data = source.getDataRange();
    if (data.getNumRows() > 0) {
      target.getRange(1, 1, data.getNumRows(), data.getNumColumns()).setValues(data.getValues());
    }
  }

  // Timestamp the backup
  var logSheet = backup.getSheetByName("Backup Log");
  if (!logSheet) {
    logSheet = backup.insertSheet("Backup Log");
    logSheet.getRange("A1").setValue("Timestamp").setFontWeight("bold");
    logSheet.getRange("B1").setValue("Rows Backed Up").setFontWeight("bold");
  }
  var responses = ss.getSheetByName(SHEET_NAME);
  var rowCount = responses ? responses.getLastRow() - 1 : 0;
  logSheet.appendRow([new Date(), rowCount]);

  // Clean up default Sheet1 if it exists
  var sheet1 = backup.getSheetByName("Sheet1");
  if (sheet1 && backup.getSheets().length > 1) {
    try { backup.deleteSheet(sheet1); } catch(e) {}
  }
}

/**
 * Freezes the Pay Summary and Fortnight Summary into dated, STATIC backup tabs
 * in the PRE-W16 layout (e.g. "Pay Summary (pre-W16 2026-06-06)") — an "at the
 * time" record of what payroll saw before the OT split existed.
 *
 * To stay faithful regardless of when it runs, it drops the W16-added OT-split
 * columns from the copy. W16 only ADDED those columns; every other value is
 * unchanged, so removing them reconstructs the exact pre-W16 view even if the
 * live tabs have already been rebuilt with the split.
 *
 * The snapshots are plain copies and are never rebuilt (updatePaySummary /
 * updateFortnightSummary only touch the canonical tabs). Non-destructive: a
 * same-named tab gets a "#n" suffix rather than being overwritten.
 */
function snapshotSummaries(tag) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  tag = tag || ("pre-W16 " + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd"));
  var made = [];
  [SUMMARY_SHEET, FORTNIGHT_SHEET].forEach(function(name) {
    var src = ss.getSheetByName(name);
    if (!src) return;
    var base = name + " (" + tag + ")";
    var snapName = base, i = 2;
    while (ss.getSheetByName(snapName)) { snapName = base + " #" + (i++); }
    var copy = src.copyTo(ss).setName(snapName);   // static copy of values + formatting

    // Strip the W16-added OT-split columns so the snapshot is the pre-W16 layout.
    var hdr = copy.getRange(1, 1, 1, copy.getLastColumn()).getValues()[0];
    for (var c = hdr.length - 1; c >= 0; c--) {     // right-to-left: indexes stay valid
      var h = String(hdr[c]);
      if (h.indexOf("OT 1.5x") !== -1 || h.indexOf("OT 2x") !== -1) copy.deleteColumn(c + 1);
    }
    made.push(snapName);
  });
  return made;
}

// ---------------------------------------------------------------------------
// Silent ops monitor (G) — health-pings the live URL, emails admin on drift.
// Staff never see this. Set up as a time-driven trigger (~3x/day) at deploy.
// ---------------------------------------------------------------------------

/**
 * Returns the comma-separated admin recipients for monitor alerts.
 * Reads Settings!B7, falls back to Script Property "monitorRecipients".
 * Returns "" if unconfigured (monitor then logs instead of emailing a guess).
 */
function getMonitorRecipients() {
  var props = PropertiesService.getScriptProperties();
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var settingsSheet = ensureSettingsSheet(ss);
    var val = settingsSheet.getRange("B7").getValue();
    if (val && String(val).indexOf("@") !== -1) {
      var recips = String(val).trim();
      props.setProperty("monitorRecipients", recips);
      return recips;
    }
  } catch (e) {}
  return props.getProperty("monitorRecipients") || "";
}

/**
 * Health-pings the LIVE /exec URL (the exact string staff hit, stored in the
 * Script Property "execUrl" at deploy) and emails admin if it isn't healthy.
 * Pinging the literal staff URL is deliberate — it catches the May failure
 * mode where the deployed URL drifted from the one baked into index.html.
 * Time-driven trigger, ~3x/day. Never disrupts staff.
 */
function monitorDeployment() {
  var props = PropertiesService.getScriptProperties();
  var url = props.getProperty("execUrl");
  var admin = getMonitorRecipients();

  if (!url) {
    Logger.log("monitorDeployment: Script Property 'execUrl' not set — cannot health-check.");
    if (admin) {
      MailApp.sendEmail({
        to: admin,
        subject: "[Timesheet monitor] Not configured — execUrl missing",
        body: "Set the Script Property 'execUrl' to the live /exec URL (the one in " +
              "index.html) so the health check can run.",
        name: "Perfection Services Timesheets Monitor"
      });
    }
    return;
  }

  var healthUrl = url + (url.indexOf("?") === -1 ? "?" : "&") + "action=health";
  var ok = false, detail = "";
  try {
    var resp = UrlFetchApp.fetch(healthUrl, { muteHttpExceptions: true, followRedirects: true });
    var code = resp.getResponseCode();
    var text = resp.getContentText() || "";
    if (code === 200) {
      try {
        var json = JSON.parse(text);
        ok = !!(json && json.ok === true);
        detail = "HTTP 200, ok=" + (json && json.ok);
      } catch (e) {
        detail = "HTTP 200 but non-JSON body (login/redirect page?): " + text.substring(0, 200);
      }
    } else {
      detail = "HTTP " + code + ": " + text.substring(0, 200);
    }
  } catch (e) {
    detail = "fetch failed: " + e.message;
  }

  if (!ok) {
    Logger.log("monitorDeployment FAILED: " + detail);
    if (admin) {
      MailApp.sendEmail({
        to: admin,
        subject: "[Timesheet monitor] Health check FAILED",
        body: "The live timesheet endpoint did not return a healthy response — staff " +
              "submissions may be failing.\n\n" +
              "URL:    " + healthUrl + "\n" +
              "Detail: " + detail + "\n\n" +
              "Check the deployment /exec URL matches index.html, and that the web app " +
              "is deployed with access set to Anyone.",
        name: "Perfection Services Timesheets Monitor"
      });
    }
  }
}

// ---------------------------------------------------------------------------
// Setup
// ---------------------------------------------------------------------------

/**
 * Run once to create all required sheets
 */
function initialSetup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // Create response sheet if needed
  if (!ss.getSheetByName(SHEET_NAME)) {
    createResponseSheet(ss);
  }

  // Create staff list if needed
  let staff = ss.getSheetByName(STAFF_SHEET);
  if (!staff) {
    staff = ss.insertSheet(STAFF_SHEET);
    staff.getRange("A1").setValue("Staff Names").setFontWeight("bold");
    staff.setColumnWidth(1, 200);
  }

  // Create settings sheet
  ensureSettingsSheet(ss);

  // Build summary sheets
  updatePaySummary(ss);
  updateFortnightSummary(ss);

  SpreadsheetApp.getUi().alert(
    "Setup complete! Add staff names to the Staff List tab, " +
    "set your fortnight cycle start in Settings, then deploy as web app."
  );
}
