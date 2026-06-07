// ============================================================
// CyberKhana Hiring — Google Apps Script
// Paste this entire code into your Apps Script editor
// ============================================================

function doPost(e) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var data = JSON.parse(e.postData.contents);

    // Add headers if the sheet is empty
    if (sheet.getLastRow() === 0) {
      sheet.appendRow([
        "Timestamp",
        "Name",
        "Student / Graduated",
        "University",
        "Stage (Year)",
        "Field of Study",
        "Phone Number",
        "Contact",
        "Role Applied For",
        "Why Should We Choose You?"
      ]);

      // Bold the header row
      sheet.getRange(1, 1, 1, 10).setFontWeight("bold");
    }

    // Append the application data
    sheet.appendRow([
      data.timestamp || new Date().toISOString(),
      data.name,
      data.status,
      data.university,
      data.stage,
      data.study,
      data.phone,
      data.contact,
      data.role,
      data.why
    ]);

    // Auto-resize columns for readability
    sheet.autoResizeColumns(1, 10);

    return ContentService
      .createTextOutput(JSON.stringify({ status: "success" }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// Optional: Run this manually once to set up the sheet with headers
function setupSheet() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  sheet.clear();
  sheet.appendRow([
    "Timestamp",
    "Name",
    "Student / Graduated",
    "University",
    "Stage (Year)",
    "Field of Study",
    "Phone Number",
    "Contact",
    "Role Applied For",
    "Why Should We Choose You?"
  ]);
  sheet.getRange(1, 1, 1, 10).setFontWeight("bold");
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, 10);
  sheet.setColumnWidth(10, 400); // Make the "Why" column wider
}
