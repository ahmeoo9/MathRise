/**
 * MathRise Academy — Demo Registration Backend
 * Google Apps Script Web App + Google Sheets
 *
 * SETUP:
 * 1. Create/open your Google Sheet and copy its spreadsheet ID.
 * 2. In Apps Script, add this file as Code.gs.
 * 3. Set the Script Property SHEET_ID to your spreadsheet ID:
 *    Project Settings → Script Properties → Add property → SHEET_ID.
 * 4. Run setupRegistrationsSheet() once and authorize.
 * 5. Deploy → New deployment → Web app → Execute as: Me
 *    Access: Anyone (or the access setting appropriate for your intended audience).
 * 6. Copy the deployed /exec URL into MATHRISE_CONFIG.GOOGLE_SCRIPT_URL in the HTML.
 */

const SHEET_NAME = "Registrations";
const HEADERS = [
  "Timestamp",
  "Student Name",
  "Parent / Guardian Name",
  "WhatsApp Number",
  "Email",
  "Academic Level",
  "Selected Batch",
  "Preferred Learning Time",
  "Learning Goal",
  "Additional Message",
  "Source",
  "Registration Status"
];

/** Create the registration worksheet and header row. Run once during setup. */
function setupRegistrationsSheet() {
  const spreadsheetId = PropertiesService.getScriptProperties().getProperty("SHEET_ID");
  if (!spreadsheetId) {
    throw new Error("Missing SHEET_ID. Add it under Apps Script Project Settings → Script Properties.");
  }

  const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
  let sheet = spreadsheet.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = spreadsheet.insertSheet(SHEET_NAME);

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
  } else {
    const currentHeaders = sheet.getRange(1, 1, 1, HEADERS.length).getValues()[0];
    const matches = HEADERS.every((header, index) => currentHeaders[index] === header);
    if (!matches) {
      throw new Error(
        "The existing Registrations header row differs from the expected headers. " +
        "Please back up your data, then correct row 1 or use a new sheet."
      );
    }
  }

  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, HEADERS.length)
    .setFontWeight("bold")
    .setBackground("#102a56")
    .setFontColor("#ffffff");
  sheet.autoResizeColumns(1, HEADERS.length);
  return "MathRise Academy registration sheet is ready.";
}

/** Compatibility wrapper if an older setup guide mentions setupMathRise(). */
function setupMathRise() {
  return setupRegistrationsSheet();
}

/** Optional GET endpoint for a simple deployment health check. */
function doGet() {
  return ContentService
    .createTextOutput(JSON.stringify({
      success: true,
      message: "MathRise Academy registration endpoint is online."
    }))
    .setMimeType(ContentService.MimeType.JSON);
}

/** Receive JSON form data from the website and save it to Google Sheets. */
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ success: false, message: "No registration data received." });
    }

    const data = JSON.parse(e.postData.contents);
    const validation = validateRegistration(data);
    if (!validation.success) {
      return jsonResponse({ success: false, message: validation.message });
    }

    const spreadsheetId = PropertiesService.getScriptProperties().getProperty("SHEET_ID");
    if (!spreadsheetId) {
      throw new Error("Backend configuration is incomplete: SHEET_ID is missing.");
    }

    const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
    let sheet = spreadsheet.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = spreadsheet.insertSheet(SHEET_NAME);
      sheet.appendRow(HEADERS);
      sheet.setFrozenRows(1);
    }

    // Lock prevents simultaneous requests from writing over one another.
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      sheet.appendRow([
        new Date(),
        cleanCell(data.studentName),
        cleanCell(data.parentName),
        cleanCell(data.phone),
        cleanCell(data.email),
        cleanCell(data.academicLevel),
        cleanCell(data.selectedBatch),
        cleanCell(data.preferredTime),
        cleanCell(data.learningGoal),
        cleanCell(data.message),
        cleanCell(data.source || "MathRise Academy Website"),
        cleanCell(data.registrationStatus || "New Demo Request")
      ]);
    } finally {
      lock.releaseLock();
    }

    return jsonResponse({ success: true, message: "Registration saved successfully." });
  } catch (error) {
    console.error("MathRise registration error:", error);
    return jsonResponse({
      success: false,
      message: "Unable to save registration at this time. Please try again later."
    });
  }
}

/** Server-side validation; frontend validation alone is not trusted. */
function validateRegistration(data) {
  if (!data || typeof data !== "object") {
    return { success: false, message: "Invalid registration details." };
  }

  const required = ["studentName", "phone", "academicLevel", "selectedBatch"];
  for (const field of required) {
    if (!String(data[field] || "").trim()) {
      return { success: false, message: "Please complete all required fields." };
    }
  }

  const studentName = String(data.studentName).trim();
  const phone = String(data.phone).trim();
  const email = String(data.email || "").trim();

  if (studentName.length > 120) {
    return { success: false, message: "Student name is too long." };
  }

  const phoneDigits = phone.replace(/\D/g, "");
  if (phoneDigits.length < 8 || phoneDigits.length > 15) {
    return { success: false, message: "Please provide a valid WhatsApp mobile number." };
  }

  if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    return { success: false, message: "Please provide a valid email address." };
  }

  const validLevels = ["SSC Class 10", "Intermediate 1st Year", "Intermediate 2nd Year"];
  const validBatches = [
    "SSC Excellence",
    "SSC Concept Builder",
    "Intermediate Achievers",
    "Intermediate Concept Mastery"
  ];

  if (!validLevels.includes(String(data.academicLevel))) {
    return { success: false, message: "Please select a valid academic level." };
  }

  if (!validBatches.includes(String(data.selectedBatch))) {
    return { success: false, message: "Please select a valid program or batch." };
  }

  // Prevent excessively large free-text submissions.
  const limits = {
    parentName: 120,
    preferredTime: 80,
    learningGoal: 300,
    message: 1500,
    source: 150,
    registrationStatus: 100
  };
  for (const field in limits) {
    if (String(data[field] || "").length > limits[field]) {
      return { success: false, message: "One or more form fields exceed the allowed length." };
    }
  }

  return { success: true };
}

/** Mitigate spreadsheet formula injection and trim incoming values. */
function cleanCell(value) {
  let text = String(value == null ? "" : value).trim();
  if (/^[=+\-@]/.test(text)) text = "'" + text;
  return text;
}

/** Return a JSON response to the website. */
function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
