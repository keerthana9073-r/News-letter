const NOTIFICATION_EMAIL = "nammaweb@gmail.com";
const SHEET_NAME = "Subscribers";

function doPost(e) {
  try {
    const name = String((e.parameter && e.parameter.name) || "").trim();
    const email = String((e.parameter && e.parameter.email) || "").trim().toLowerCase();

    if (!name || !email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      return jsonResponse({ success: false, message: "Please enter a valid name and email address." });
    }

    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = spreadsheet.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = spreadsheet.insertSheet(SHEET_NAME);
      sheet.appendRow(["Name", "Email", "Subscribed At"]);
    }

    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      const existingEmails = sheet.getRange(2, 2, lastRow - 1, 1).getValues().flat()
        .map(value => String(value).trim().toLowerCase());
      if (existingEmails.includes(email)) {
        return jsonResponse({ success: true, message: "This email is already subscribed. Thank you!" });
      }
    }

    sheet.appendRow([name, email, new Date()]);
    MailApp.sendEmail({
      to: NOTIFICATION_EMAIL,
      subject: "New Nammaweb Newsletter Subscriber",
      body: "A new person subscribed to the Nammaweb newsletter.\n\nName: " + name + "\nEmail: " + email + "\nSubscribed at: " + new Date()
    });

    return jsonResponse({ success: true, message: "Thank you for subscribing! You are now on the Nammaweb newsletter list." });
  } catch (error) {
    return jsonResponse({ success: false, message: "We couldn't process your subscription. Please try again later." });
  }
}

function doGet() {
  return ContentService.createTextOutput("Nammaweb Newsletter subscription service is running.");
}

function jsonResponse(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
