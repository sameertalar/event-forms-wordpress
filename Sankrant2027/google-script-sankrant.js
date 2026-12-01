function doPost(e) {
  try {
    if (!e || !e.parameter) {
      return jsonResponse({ result: "error", error: "No form data was submitted." });
    }

    var data = e.parameter;
    var contactName = String(data.contactName || "").trim();
    var email = String(data.email || "").trim();
    var phone = String(data.phone || "").trim();
    var women = parseCount(data.women);
    var men = parseCount(data.men);
    var kids = parseCount(data.kids);
    var borenahaan = String(data.borenahaan || "").trim().toLowerCase();
    var borenahaanParticipants = String(data.borenahaanParticipants || "").trim();

    if (!contactName || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || !phone) {
      return jsonResponse({ result: "error", error: "Contact name, a valid email address, and phone number are required." });
    }
    if (women === null || men === null || kids === null) {
      return jsonResponse({ result: "error", error: "Participant counts must be non-negative whole numbers." });
    }
    if (borenahaan !== "yes" && borenahaan !== "no") {
      return jsonResponse({ result: "error", error: "Please select yes or no for Boranhana participation." });
    }
    if (borenahaan === "yes" && !borenahaanParticipants) {
      return jsonResponse({ result: "error", error: "Names and ages are required for Boranhana participants." });
    }
    if (borenahaan === "no") {
      borenahaanParticipants = "";
    }

    var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    var sheets = spreadsheet.getSheets();
    if (sheets.length === 0) {
      return jsonResponse({ result: "error", error: "The spreadsheet does not contain a sheet." });
    }

    var sheet = sheets[0];
    if (sheet.getLastRow() === 0) {
      sheet.appendRow([
        "Timestamp",
        "Contact Name",
        "Email Address",
        "Phone Number",
        "Women#",
        "Men#",
        "Kids#",
        "borenahaan?",
        "Borenahaan Participants"
      ]);
    }

    sheet.appendRow([
      new Date(),
      contactName,
      email,
      phone,
      women,
      men,
      kids,
      borenahaan,
      borenahaanParticipants
    ]);

    var emailSent = false;
    var emailError = "";
    try {
      var emailOptions = {
        to: email,
        subject: "Sankrant 2027 Registration Confirmation",
        body: "Thank you for registering for Sankrant 2027. Your registration has been saved.",
        htmlBody: buildConfirmationEmail(contactName, phone, women, men, kids, borenahaan, borenahaanParticipants)
      };
      var emailTeam = String(data.emailTeam || "").trim();
      if (emailTeam) {
        emailOptions.bcc = emailTeam;
      }
      MailApp.sendEmail(emailOptions);
      emailSent = true;
    } catch (mailError) {
      emailError = String(mailError);
    }

    return jsonResponse({
      result: "success",
      emailSent: emailSent,
      emailError: emailError
    });
  } catch (error) {
    return jsonResponse({ result: "error", error: String(error) });
  }
}

function parseCount(value) {
  var text = String(value === undefined || value === null ? "" : value).trim();
  if (!/^\d+$/.test(text)) {
    return null;
  }

  var count = Number(text);
  return isFinite(count) ? count : null;
}

function buildConfirmationEmail(contactName, phone, women, men, kids, borenahaan, participants) {
  var participationDetails = borenahaan === "yes"
    ? "<li><strong>Boranhana participants:</strong> " + escapeHtml(participants) + "</li>"
    : "<li><strong>Boranhana participation:</strong> No</li>";

  return "<div style='font-family:Arial,sans-serif;font-size:14px;color:#333;line-height:1.6;'>" +
    "<p>Hello " + escapeHtml(contactName) + ",</p>" +
    "<p>Thank you for registering for Sankrant 2027. Your details have been saved:</p>" +
    "<ul>" +
    "<li><strong>Phone Number:</strong> " + escapeHtml(phone) + "</li>" +
    "<li><strong>Women:</strong> " + women + "</li>" +
    "<li><strong>Men:</strong> " + men + "</li>" +
    "<li><strong>Children:</strong> " + kids + "</li>" +
    participationDetails +
    "</ul>" +
    "<p>Regards,<br><span style='font-style:italic;color:#555;'>MSMI Committee</span></p>" +
    "</div>";
}

function escapeHtml(value) {
  return String(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function jsonResponse(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
