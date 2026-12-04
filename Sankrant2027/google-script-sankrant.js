function doPost(e) {
  try {
    if (!e || !e.parameter) {
      return jsonResponse({ result: "error", error: "No form data was submitted." });
    }

    var data = e.parameter;
    var contactName = String(data.contactName || "").trim();
    var email = String(data.email || "").trim();
    var phone = String(data.phone || "").trim();
    var women = data.women;
    var men = data.men;
    var kids = data.kids;
    var borenahaan = String(data.borenahaan || "").trim().toLowerCase();
    var borenahaanParticipants = String(data.borenahaanParticipants || "").trim();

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
        subject: "Sankrant 2027 Registration Confirmation - " + contactName,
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

function buildConfirmationEmail(contactName, phone, women, men, kids, borenahaan, participants) {
  var participationDetails = borenahaan === "yes"
    ? "<li><strong>Boranhana participants:</strong> " + escapeHtml(participants) + "</li>"
    : "<li><strong>Boranhana participation:</strong> No</li>";

  return "<div style='font-family:Arial,sans-serif;font-size:14px;color:#333;line-height:1.6;'>" +
    "<p>Hello " + escapeHtml(contactName) + ",</p>" +
    "<p>Thank you for registering for Sankrant 2027. Your details have been saved.</p>" +
    "<p>We are excited to celebrate Makar Sankranti with you!</p>" +
    "<ul>" +
    "<li><strong>Number of Participants:</strong>" +
    "<ul>" +
    "<li><strong>Women:</strong> " + women + "</li>" +
    "<li><strong>Men:</strong> " + men + "</li>" +
    "<li><strong>Children:</strong> " + kids + "</li>" +
    "</ul>" +
    "</li>" +
    "<li><strong>Phone Number:</strong> " + escapeHtml(phone) + "</li>" +
    participationDetails +
    "</ul>" +
    "<div style='margin:24px 0;padding:14px;background-color:#FFF5E6;border:2px solid #E58422;border-top:6px solid #CC0000;border-radius:12px;text-align:center;'>" +
    "<p style='margin:0 0 12px;color:#7A0000;font-weight:bold;text-transform:uppercase;'>Support Our Celebration</p>" +
    "<p style='margin:0 0 14px;text-align:left;'>Our Makar Sankranti celebration is free and open to everyone! To help cover the costs of festive food, <em>vaan</em>, traditional activities, and event arrangements, we warmly welcome voluntary contributions. Every contribution, big or small, helps us make this celebration special for our community. You can contribute via Zelle at <strong style='color:#CC0000;'>msmi.indianapolis@gmail.com</strong>—thank you for your generosity and continued support! 🙏</p>" +
    "<a href='https://enroll.zellepay.com/qr-codes?data=ewogICJ0b2tlbiIgOiAibXNtaS5pbmRpYW5hcG9saXNAZ21haWwuY29tIiwKICAiYWN0aW9uIiA6ICJwYXltZW50IiwKICAibmFtZSIgOiAiTUFIQVJBU0hUUkEgU05FSEEgTUFOREFMIE9GIElORElBTkEgQ09SUCIKfQ==' title='Click or Scan to Donate via Zelle' style='display:inline-block;text-decoration:none;color:#E58422;font-weight:bold;'>" +
    "<img src='https://msmionline.org/wp-content/uploads/2026/12/Zelle_QR_Code.jpeg' alt='Zelle QR Code for Maharashtra Sneha Mandal of Indiana' width='150' style='display:block;width:150px;height:auto;margin:0 auto;border-radius:6px;border:0;' />" +
    "<span style='display:block;margin-top:6px;text-transform:uppercase;font-size:12px;'>Scan or Click to Pay</span>" +
    "</a>" +
    "</div>" +
    "<p><strong>For questions, please contact:</strong></p>" +
    "<ul>" +
    "<li><strong>Smita Kulkarni:</strong> (425) 970-2752</li>" +
    "<li><strong>Ashwini Kapale:</strong> (317) 712-6817</li>" +
    "<li><strong>Yogini Dharmadhikari:</strong> (812) 499-7086</li>" +
    "<li><strong>Monica Ghag:</strong> (406) 916-9298</li>" +
    "</ul>" +
    "<p>Regards,<br><span style='font-style:italic;color:#555;'>MSMI Committee</span></p>" +
    "<p style='margin-top:24px;padding:14px;background-color:#FFF3B0;border:1px solid #FFD111;border-radius:8px;text-align:center;color:#B23B00;font-size:18px;font-weight:bold;'>तिळगुळ घ्या, गोड गोड बोला!</p>" +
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
