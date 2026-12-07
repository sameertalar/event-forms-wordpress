var EVENT_DATE_TIME = "Sat 16th January 2027, 2-5 pm";
var EVENT_VENUE = "Hamilton East Public Library - Fishers";
var EVENT_ADDRESS = "5 Municipal Dr, Fishers, IN 46038";

function doPost(e) {
  try {
    if (!e || !e.parameter) {
      return jsonResponse({ result: "error", error: "No form data was submitted." });
    }

    var data = e.parameter;
    var contactName = String(data.contactName || "").trim();
    var email = String(data.email || "").trim();
    var emailTeam = String(data.emailTeam || "").trim();
    var phone = String(data.phone || "").trim();
    var women = data.women;
    var kids = data.kids;
    var borenahaan = String(data.borenahaan || "").trim().toLowerCase();
    var borenahaanParticipants = String(data.borenahaanParticipants || "").trim();
    var emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
    var hasParticipantCount = (women === "" || /^\d{1,3}$/.test(String(women))) &&
      (kids === "" || /^\d{1,3}$/.test(String(kids))) &&
      (String(women || "").trim() !== "" || String(kids || "").trim() !== "");

    if (!contactName ||
        contactName.length > 100 ||
        /[<>]/.test(contactName) ||
        /https?:\/\/|www\./i.test(contactName) ||
        /[\r\n]/.test(contactName) ||
        !emailRegex.test(email) ||
        email.length > 254 ||
        !/^[+\d().\-\s]{7,40}$/.test(phone) ||
        phone.replace(/\D/g, "").length < 7 ||
        !hasParticipantCount ||
        (borenahaan !== "yes" && borenahaan !== "no") ||
        (borenahaan === "yes" && (!borenahaanParticipants ||
          borenahaanParticipants.length > 500 ||
          /[<>]/.test(borenahaanParticipants) ||
          /https?:\/\/|www\./i.test(borenahaanParticipants)))) {
      return jsonResponse({ result: "error", error: "Please check your form details and try again." });
    }

    var captchaResult = verifyTurnstileToken(String(data["cf-turnstile-response"] || "").trim(), "sankrant-registration");
    if (!captchaResult.success) {
      return jsonResponse({ result: "error", error: captchaResult.error });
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
    var headers = [
      "Timestamp",
      "Contact Name",
      "Email Address",
      "Phone Number",
      "Women#",
      "Kids#",
      "borenahaan?",
      "Borenahaan Participants"
    ];
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(headers);
    } else {
      var currentHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
      var menColumnIndex = currentHeaders.indexOf("Men#");
      if (menColumnIndex >= 0) {
        sheet.deleteColumn(menColumnIndex + 1);
      }
      if (String(currentHeaders[0] || "").trim() === "Timestamp") {
        sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      }
    }

    sheet.appendRow([
      new Date(),
      contactName,
      email,
      phone,
      women,
      kids,
      borenahaan,
      borenahaanParticipants
    ]);

    var emailSent = false;
    var emailError = "";
    try {
      var emailOptions = {
        to: email,
        subject: "Sankrant 2027 Registration Confirmation - " + contactName.replace(/[\r\n]/g, " "),
        body: buildConfirmationTextEmail(contactName, phone, women, kids, borenahaan, borenahaanParticipants),
        htmlBody: buildConfirmationEmail(contactName, phone, women, kids, borenahaan, borenahaanParticipants)
      };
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

function buildConfirmationTextEmail(contactName, phone, women, kids, borenahaan, participants) {
  var participationDetails = borenahaan === "yes"
    ? "Boranhana participants: " + participants
    : "Boranhana participation: No";

  return "Hello " + contactName + ",\n\n" +
    "Thank you for registering for Sankrant 2027. Your details have been saved.\n\n" +
    "Date & Time: " + EVENT_DATE_TIME + "\n" +
    "Venue: " + EVENT_VENUE + "\n" +
    EVENT_ADDRESS + "\n\n" +
    "Registration details:\n" +
    "Women: " + women + "\n" +
    "Children: " + kids + "\n" +
    "Phone Number: " + phone + "\n" +
    participationDetails + "\n\n" +
    " While the ladies and kids enjoy the celebrations,accompanying dads are welcome to relax and socialize in the East Meeting Room during the event.\n\n" +
    "For sponsorship inquiries, contact either:\n" +
    "- msmi.indianapolis@gmail.com\n" +
    "- Monica Ghag: (406) 916-9298\n\n" +
    "Regards,\nMSMI Committee";
}

function buildConfirmationEmail(contactName, phone, women, kids, borenahaan, participants) {
  var participationDetails = borenahaan === "yes"
    ? "<li><strong>Boranhana participants:</strong> " + escapeHtml(participants) + "</li>"
    : "<li><strong>Boranhana participation:</strong> No</li>";

  return "<div style='font-family:Arial,sans-serif;font-size:14px;color:#333;line-height:1.6;'>" +
    "<p>Hello " + escapeHtml(contactName) + ",</p>" +
    "<p>Thank you for registering for Sankrant 2027. Your details have been saved.</p>" +
    "<p>We are excited to celebrate Makar Sankranti with you!</p>" +
    "<p><strong>Date &amp; Time:</strong> " + EVENT_DATE_TIME + "<br>" +
    "<strong>Venue:</strong> " + EVENT_VENUE + "<br>" +
    EVENT_ADDRESS + "</p>" +
    "<ul>" +
    "<li><strong>Number of Participants:</strong>" +
    "<ul>" +
    "<li><strong>Women:</strong> " + women + "</li>" +
    "<li><strong>Children:</strong> " + kids + "</li>" +
    "</ul>" +
    "</li>" +
    "<li><strong>Phone Number:</strong> " + escapeHtml(phone) + "</li>" +
    participationDetails +
    "</ul>" +
    "<p> While the ladies and kids enjoy the celebrations,  <strong>accompanying dads</strong> are welcome to relax and socialize in the East Meeting Room during the event.</p>" +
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
    "<div style='margin:16px 0;text-align:center;'>" +
    "<p style='margin:0 0 8px;font-weight:bold;'>Diamond Sponsor</p>" +
    "<img src='https://msmionline.org/wp-content/uploads/2026/10/Fusion2026-768x768.jpg' alt='Diamond Sponsor Fusion9' width='120' style='display:block;width:120px;height:auto;margin:0 auto;border:0;' />" +
    "</div>" +
    "<table role='presentation' width='100%' cellspacing='0' cellpadding='0' border='0' style='max-width:600px;margin:16px auto 0 auto;font-family:Arial,Helvetica,sans-serif;border-collapse:separate;border-spacing:0;'>" +
    "<tr><td style='background-color:#5c1926;color:#ffd166;font-size:12px;font-weight:bold;letter-spacing:1.5px;text-transform:uppercase;padding:8px 20px;border-radius:6px 6px 0 0;border-bottom:3px solid #d97706;'>✨ Partner With MSMI</td></tr>" +
    "<tr><td style='background-color:#fff8f0;border:1px solid #f2c99b;border-top:none;border-radius:0 0 6px 6px;padding:18px 20px;'>" +
    "<table role='presentation' width='100%' cellspacing='0' cellpadding='0' border='0'>" +
    "<tr><td style='font-size:17px;font-weight:bold;color:#5c1926;padding-bottom:6px;'>Promote Your Business with MSMI!</td></tr>" +
    "<tr><td style='font-size:14px;line-height:1.5;color:#333333;padding-bottom:12px;'>MSMI is actively welcoming new sponsors and business partners for our upcoming events.</td></tr>" +
    "<tr><td style='font-size:14px;line-height:1.5;color:#333333;padding-bottom:6px;'>For sponsorship inquiries, contact either:</td></tr>" +
    "<tr><td style='font-size:14px;line-height:1.5;color:#333333;'>" +
    "<ul style='margin:0;padding-left:20px;'>" +
    "<li><a href='mailto:msmi.indianapolis@gmail.com?subject=MSMI%20Sponsorship%20Inquiry' style='color:#b45309;font-weight:bold;text-decoration:underline;'>msmi.indianapolis@gmail.com</a></li>" +
    "<li><strong>Monica Ghag</strong> - <a href='tel:+14069169298' style='color:#b45309;font-weight:bold;text-decoration:underline;'>(406) 916-9298</a></li>" +
    "</ul></td></tr>" +
    "</table></td></tr></table>" +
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

function verifyTurnstileToken(token, expectedAction) {
  var secret = PropertiesService.getScriptProperties().getProperty("TURNSTILE_SECRET_KEY");
  if (!secret) {
    return { success: false, error: "CAPTCHA verification is not configured. Please contact the MSMI Committee." };
  }
  if (!token || token.length > 2048) {
    return { success: false, error: "Please complete the CAPTCHA and try again." };
  }

  var response = UrlFetchApp.fetch("https://challenges.cloudflare.com/turnstile/v0/siteverify", {
    method: "post",
    payload: {
      secret: secret,
      response: token
    },
    muteHttpExceptions: true
  });
  if (response.getResponseCode() !== 200) {
    return { success: false, error: "CAPTCHA verification failed. Please try again." };
  }

  var verification = JSON.parse(response.getContentText());
  return verification.success === true &&
    verification.action === expectedAction &&
    verification.hostname === "msmionline.org"
    ? { success: true, error: "" }
    : { success: false, error: "CAPTCHA verification failed. Please refresh the page and try again." };
}

function authorizeUrlFetch() {
  UrlFetchApp.fetch("https://www.google.com");
}
