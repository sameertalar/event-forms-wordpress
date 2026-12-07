var MEMBERSHIP_TYPES = {
  ANNUAL_INDIVIDUAL: "Annual 2027 Individual",
  LIFETIME_INDIVIDUAL: "Lifetime Individual",
  LIFETIME_FAMILY: "Lifetime Family"
};

function generateMemberId(membershipType, fullName) {
  var typeCode = "";

  if (membershipType === MEMBERSHIP_TYPES.ANNUAL_INDIVIDUAL) {
    typeCode = "IA";
  } else if (membershipType === MEMBERSHIP_TYPES.LIFETIME_INDIVIDUAL) {
    typeCode = "IL";
  } else if (membershipType === MEMBERSHIP_TYPES.LIFETIME_FAMILY) {
    typeCode = "FL";
  } else {
    typeCode = "XX";
  }

  var randomDigits = ("0000" + Math.floor(Math.random() * 10000)).slice(-4);
  return typeCode + "27" + randomDigits;
}

function doPost(e) {
  try {
    if (!e || !e.parameter) {
      return ContentService.createTextOutput(JSON.stringify({"result": "error", "error": "No form data was submitted."}))
                           .setMimeType(ContentService.MimeType.JSON);
    }

    var targetGid = 0; 
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheets = ss.getSheets();
    var sheet = null;
    
    for (var i = 0; i < sheets.length; i++) {
      if (sheets[i].getSheetId() === targetGid) {
        sheet = sheets[i];
        break;
      }
    }
    
    
    if (!sheet) {
      return ContentService.createTextOutput(JSON.stringify({"result": "error", "error": "Tab with ID " + targetGid + " not found."}))
                           .setMimeType(ContentService.MimeType.JSON);
    }

    var data = e.parameter;
    
    var timestamp = new Date();
    var membershipType = String(data.membershipType || "").trim();
    var fullName = String(data.fullName || "").trim();
    var phone = String(data.phone || "").trim();
    var email = String(data.email || "").trim();
    var homeAddress = String(data.homeAddress || "").trim();
    var paymentMode = String(data.paymentMode || "").trim();
    var spouseName = String(data.spouseName || "").trim();
    var spousePhone = String(data.spousePhone || "").trim();
    var spouseEmail = String(data.spouseEmail || "").trim();
    var emailTeam = String(data.emailTeam || "").trim();
    var isFamilyMembership = membershipType === MEMBERSHIP_TYPES.LIFETIME_FAMILY;

    if ([MEMBERSHIP_TYPES.ANNUAL_INDIVIDUAL, MEMBERSHIP_TYPES.LIFETIME_INDIVIDUAL, MEMBERSHIP_TYPES.LIFETIME_FAMILY].indexOf(membershipType) === -1 ||
        (paymentMode !== "Zelle" && paymentMode !== "Check") ||
        !isValidEmail(email) ||
        !isSafeFormText(fullName, 100) ||
        !isValidPhone(phone) ||
        !isSafeFormText(homeAddress, 300) ||
        (isFamilyMembership && (!isSafeFormText(spouseName, 100) || !isValidPhone(spousePhone))) ||
        (spouseEmail && !isValidEmail(spouseEmail))) {
      return ContentService.createTextOutput(JSON.stringify({"result": "error", "error": "Please check your form details and try again."}))
                           .setMimeType(ContentService.MimeType.JSON);
    }

    var captchaResult = verifyTurnstileToken(String(data["cf-turnstile-response"] || "").trim(), "membership-signup");
    if (!captchaResult.success) {
      return ContentService.createTextOutput(JSON.stringify({"result": "error", "error": captchaResult.error}))
                           .setMimeType(ContentService.MimeType.JSON);
    }

    var memberId = generateMemberId(membershipType, fullName);
    
    // Append fields to Sheet matching your column order
    var rowValues = [
      timestamp,
      membershipType,
      fullName,
      phone,
      email,
      homeAddress,
      spouseName,
      spousePhone,
      spouseEmail,
      paymentMode,
      memberId
    ];

    sheet.appendRow(rowValues);
    var lastRow = sheet.getLastRow();
    sheet.getRange(lastRow, 10).setValue(paymentMode); // Column J
    sheet.getRange(lastRow, 11).setValue(memberId); // Column K
    
    // Send HTML Confirmation Email with CC Configuration
    if (email !== "") {
      var subject = "MSMI Membership 2027 Registration Confirmation - " + fullName;
      
      // Conditionally build spouse details block for Family Lifetime
      var spouseHtml = "";
      if (isFamilyMembership) {
        spouseHtml = "<li style='margin-bottom: 5px;'><strong>Spouse Full Name:</strong> " + escapeHtml(spouseName) + "</li>" +
                     "<li style='margin-bottom: 5px;'><strong>Spouse Phone Number:</strong> " + escapeHtml(spousePhone) + "</li>" +
                     "<li style='margin-bottom: 5px;'><strong>Spouse Email Address:</strong> " + (spouseEmail ? escapeHtml(spouseEmail) : "N/A") + "</li>" ;
                    
      }

      // Tailored payment instructions based on selected dropdown option
      var paymentInstructions = "";
      if (paymentMode === "Zelle") {
        paymentInstructions = "<div style='background-color:#FFF3B0;border:1px solid #FFD111;border-radius:6px;padding:12px 14px;margin:15px 0;'><p style='margin:0;'><strong style='color:#664D00;'>Payment Instructions (Zelle)</strong><br>Please send your payment via Zelle to <strong>msmi.indianapolis@gmail.com</strong>.<br><br><strong>Important:</strong> Membership IDs are valid only upon payment confirmation. Payment must be completed within 24 hours of form submission.</p></div>";
      } else if (paymentMode === "Check") {
        paymentInstructions = "<div style='background-color:#FFF3B0;border:1px solid #FFD111;border-radius:6px;padding:12px 14px;margin:15px 0;'><p style='margin:0;'><strong style='color:#664D00;'>Payment Instructions (Check)</strong><br>Please make your check payable to <strong>Maharashtra Sneha Mandal of Indiana</strong>.<br><br><strong>Important:</strong> Membership IDs are valid only upon payment confirmation. Payment must be completed within 24 hours of form submission.</p></div>";
      }

      // Annual membership validity notice
      var annualMembershipNotice = "";
      if (membershipType === MEMBERSHIP_TYPES.ANNUAL_INDIVIDUAL) {
        annualMembershipNotice =
          "<div style='background-color:#EAF4FF;border:1px solid #B6D5F2;border-radius:6px;padding:12px 14px;margin:15px 0;'>" +
          "<p style='margin:0;'>All annual memberships purchased or renewed now will be valid for the full 2027 calendar year " +
          "(Jan 1 – Dec 31, 2027), regardless of the payment date.</p>" +
          "</div>";
      }


      var htmlBody = "<div style='font-family: Arial, sans-serif; line-height: 1.6; font-size: 14px; color: #333333;'>" +
                     "<p>Hello " + escapeHtml(fullName) + ",</p>" +
                     "<p>Thank you for registering for <strong>MSMI Membership 2027</strong>! Here is a summary of your details:</p>" +
                     "<h3 style='margin:15px 0 8px 0;'>Membership Type: " + escapeHtml(membershipType) + "</h3>" +
                     "<ul style='padding-left: 20px; margin: 15px 0;'>" +
                      
                       "<li style='margin-bottom: 5px;'><strong>Primary Member:</strong> " + escapeHtml(fullName) + "</li>" +
                        "<li style='margin-bottom: 5px;'><strong>Member ID:</strong> " + escapeHtml(memberId) + "</li>" +
                       "<li style='margin-bottom: 5px;'><strong>Phone Number:</strong> " + escapeHtml(phone) + "</li>" +
                       "<li style='margin-bottom: 5px;'><strong>Email Address:</strong> " + escapeHtml(email) + "</li>" +
                       "<li style='margin-bottom: 5px;'><strong>Home Address:</strong> " + escapeHtml(homeAddress) + "</li>" +
                       spouseHtml +
                       "<li style='margin-bottom: 5px;'><strong>Payment Method:</strong> " + escapeHtml(paymentMode) + "</li>" +
                     "</ul>" +
                      annualMembershipNotice +
                     paymentInstructions +
                     "<p>If you have any questions, please reply to this email or contact us at <a href='mailto:msmi.indianapolis@gmail.com'>msmi.indianapolis@gmail.com</a>.</p>" +
                     "<p>Regards,<br>" +
                     "<span style='font-style: italic; color: #555555;'>MSMI Committee 2027</span></p>" +
                     "<div style='margin:16px 0;text-align:center;'>" +
                     "<p style='margin:0 0 8px;font-weight:bold;'>Diamond Sponsor</p>" +
                     "<img src='https://msmionline.org/wp-content/uploads/2026/10/Fusion2026-768x768.jpg' alt='Diamond Sponsor' width='120' style='display:block;width:120px;height:auto;margin:0 auto;border:0;' />" +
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
                      
      // Send email to the member, CC the spouse when provided, and BCC committee members
      var emailOptions = {
        to: email,
        bcc: emailTeam,
        subject: subject,
        htmlBody: htmlBody
      };

      if (spouseEmail) {
        emailOptions.cc = spouseEmail;
      }

      MailApp.sendEmail(emailOptions);
    }
    
    return ContentService.createTextOutput(JSON.stringify({"result": "success"}))
                         .setMimeType(ContentService.MimeType.JSON);
                         
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({"result": "error", "error": error.toString()}))
                         .setMimeType(ContentService.MimeType.JSON);
  }
}

function isValidEmail(value) {
  return value.length <= 254 && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(value);
}

function isValidPhone(value) {
  return value.length <= 40 &&
    /^[+\d().\-\s]+$/.test(value) &&
    value.replace(/\D/g, "").length >= 7;
}

function isSafeFormText(value, maxLength) {
  return value.length > 0 &&
    value.length <= maxLength &&
    !/[<>]/.test(value) &&
    !/https?:\/\/|www\./i.test(value) &&
    !/[\r\n]/.test(value);
}

function escapeHtml(value) {
  return String(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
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