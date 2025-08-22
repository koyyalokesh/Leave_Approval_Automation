
/**
 * Convert "dd/MM/yyyy" string to Date object
 */
function parseFormDate(dateStr) {
  const parts = dateStr.split("/"); // ["26","08","2025"]
  const day = parseInt(parts[0], 10);
  const month = parseInt(parts[1], 10) - 1; // Month is 0-based
  const year = parseInt(parts[2], 10);
  return new Date(year, month, day);
}

/**
 * Triggered on form submission.
 */
function onFormSubmit(e) {
  const sheet = e.range.getSheet();
  const row = e.range.getRow();

  // Columns (adjust if your sheet structure changes)
  const requesterNameCol = 2;
  const requesterEmailCol = 3;
  const leaveTypeCol = 4;
  const fromDateCol = 5;
  const toDateCol = 6;
  const requestIdCol = 8;
  const statusCol = 9;
  const decisionTimestampCol = 10;
  const approverNameCol = 11;
  const approverCommentsCol = 12;

  const values = e.values;
  const requesterName = values[requesterNameCol - 1];
  const requesterEmail = values[requesterEmailCol - 1];
  const leaveType = values[leaveTypeCol - 1];
  const fromDateRaw = values[fromDateCol - 1];
  const toDateRaw = values[toDateCol - 1];

  // Parse dates correctly
  const fromDate = parseFormDate(fromDateRaw);
  const toDate = parseFormDate(toDateRaw);

  Logger.log("RAW From Date: " + fromDateRaw);
  Logger.log("RAW To Date: " + toDateRaw);
  Logger.log("Parsed From Date: " + fromDate);
  Logger.log("Parsed To Date: " + toDate);
  Logger.log("Leave Type: " + leaveType);

  // Generate unique Request ID
  const requestId = "LEAVE-" + Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyyMMdd-HHmmss");
  sheet.getRange(row, requestIdCol).setValue(requestId);

  // Calculate total days
  const totalDays = calculateTotalDays(fromDate, toDate);

  let status;
  let approverName;
  let approverComments = "";

  const today = new Date();
  const diffDays = Math.ceil((fromDate.getTime() - today.getTime()) / (1000 * 60 * 60 * 24));

  // ===== Routing & Approval Logic =====
  if (leaveType === "Sick") {
    if (totalDays <= 1) {
      status = "Approved";
      approverName = "Auto";
      approverComments = "Auto-approved for sick leave.";
      // notify managers
      notifyManagersTelegram(
      `✅ *Auto-Approved*\nRequest ID: ${requestId}\nRequester: ${requesterName}\nType: Sick (1 day)`
       );
    } else {
      status = "Pending";
      approverName = "Manager B";
    }
  } else if (leaveType === "Casual") {
    if (totalDays > 1 && diffDays < 7) {
      status = "Rejected";
      approverName = "Auto";
      approverComments = "Too short notice. Casual leave requires 7 days notice.";
      // notify managers
      notifyManagersTelegram(
      `❌ *Auto-Rejected*\nRequest ID: ${requestId}\nRequester: ${requesterName}\nType: Casual (${totalDays} days)\nReason: <7 days notice`
      );
    } else if (totalDays === 1) {
      status = "Pending";
      approverName = "Manager A";
    } else {
      status = "Pending";
      approverName = "Manager B";
    }
  } else {
    status = "Pending";
    approverName = "Manager B";
  }

  // Update sheet
  sheet.getRange(row, statusCol).setValue(status);
  sheet.getRange(row, approverNameCol).setValue(approverName);
  sheet.getRange(row, approverCommentsCol).setValue(approverComments);

  if (status === "Approved" || status === "Rejected") {
    sheet.getRange(row, decisionTimestampCol).setValue(new Date());
    sendEmailNotification(requesterEmail, requestId, status, approverComments);
  } else if (status === "Pending") {
    sendApprovalRequestToTelegram({
      requesterName,
      leaveType,
      fromDate,
      tillDate: toDate,
      uniqueId: requestId
    });
  }
}

/**
 * Triggered on spreadsheet edit.
 */
function onEdit(e) {
  const sheet = e.source.getActiveSheet();
  const row = e.range.getRow();
  const col = e.range.getColumn();

  const statusCol = 9;
  const decisionTimestampCol = 10;
  const approverNameCol = 11;
  const approverCommentsCol = 12;
  const requesterEmailCol = 3;
  const requestIdCol = 8;

  if (col === statusCol && row > 1) {
    const status = sheet.getRange(row, statusCol).getValue();
    const currentApprover = sheet.getRange(row, approverNameCol).getValue();

    if ((status === "Approved" || status === "Rejected") && (currentApprover === "Manager A" || currentApprover === "Manager B")) {
      sheet.getRange(row, decisionTimestampCol).setValue(new Date());
      const requesterEmail = sheet.getRange(row, requesterEmailCol).getValue();
      const requestId = sheet.getRange(row, requestIdCol).getValue();
      const comments = sheet.getRange(row, approverCommentsCol).getValue();
      sendEmailNotification(requesterEmail, requestId, status, comments);
    }
  }
}

/**
 * Calculates leave days including adjacent weekends for single-day leaves.
 */
function calculateTotalDays(fromDate, toDate) {
  const diffTime = toDate.getTime() - fromDate.getTime();
  const diffDays = diffTime / (1000 * 60 * 60 * 24);

  if (diffDays === 0) {
    const dayOfWeek = fromDate.getDay(); // 0=Sun, 1=Mon, ..., 6=Sat
    if (dayOfWeek === 5 || dayOfWeek === 1) return 3; // Friday or Monday rule
    return 1;
  }

  return Math.round(diffDays) + 1;
}

/**
 * Send email notification.
 */
function sendEmailNotification(toEmail, requestId, status, comments) {
  if (!toEmail) {
    Logger.log("No recipient email for request ID: " + requestId);
    return;
  }
  const subject = `Leave Request ${status}`;
  let body = `Your leave request (ID: ${requestId}) has been ${status}.\n\n`;
  if (status === "Rejected" && comments) body += `Reason: ${comments}`;
  MailApp.sendEmail({ to: toEmail, subject, body });
}

/**
 * Sends the approval request with buttons to Telegram.
 */
function sendApprovalRequestToTelegram(requestDetails) {
  const { requesterName, leaveType, fromDate, tillDate, uniqueId } = requestDetails;
  const url = `https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/sendMessage`;

  const messageText = `*New Leave Request*\n\n` +
                      `*Requester:* ${requesterName}\n` +
                      `*Leave Type:* ${leaveType}\n` +
                      `*From:* ${Utilities.formatDate(fromDate, "Asia/Kolkata", "MMM dd, yyyy")}\n` +
                      `*To:* ${Utilities.formatDate(tillDate, "Asia/Kolkata", "MMM dd, yyyy")}\n` +
                      `*Request ID:* ${uniqueId}`;

  const payload = {
    chat_id: TELEGRAM_CHAT_ID,
    text: messageText,
    parse_mode: "Markdown",
    reply_markup: {
      inline_keyboard: [
        [
          { text: "✅ Approve", callback_data: `approve_${uniqueId}` },
          { text: "❌ Reject", callback_data: `reject_${uniqueId}` }
        ]
      ]
    }
  };

  const options = {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(payload)
  };

  try {
    UrlFetchApp.fetch(url, options);
    Logger.log("Approval request sent to Telegram.");
  } catch (e) {
    Logger.log(`Failed to send message to Telegram: ${e.message}`);
  }
}



/**
 * Webhook for Telegram button callbacks.
 */
/**
 * Main webhook endpoint for Telegram.
 */
function doPost(e) {
  Logger.log("doPost function triggered");

  try {
    if (!e.postData || !e.postData.contents) {
      Logger.log("No postData.contents found in request.");
      return ContentService.createTextOutput("No payload received");
    }

    const contents = JSON.parse(e.postData.contents);
    Logger.log("Incoming Telegram payload: " + JSON.stringify(contents));

    if (contents.callback_query) {
      const callback = contents.callback_query;
      Logger.log("Callback data received: " + callback.data);

      const parts = callback.data.split("_");
      if (parts.length < 2) {
        Logger.log("Invalid callback data format: " + callback.data);
        return ContentService.createTextOutput("Invalid callback data");
      }

      const decision = parts[0];
      const requestId = parts.slice(1).join("_"); // in case requestId has underscores
      const approverName = callback.from.first_name + 
        (callback.from.last_name ? " " + callback.from.last_name : "");

      Logger.log(`Processing requestId: ${requestId} with decision: ${decision} by ${approverName}`);

      // Process approval/rejection
      processApprovalDecision(requestId, decision, approverName);
      Logger.log(`processApprovalDecision executed for requestId: ${requestId}`);

      // Respond to Telegram to remove the loading state
      try {
        const answerPayload = {
          callback_query_id: callback.id,
          text: `You have ${decision.toUpperCase()} request ${requestId}`
        };
        UrlFetchApp.fetch(`https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/answerCallbackQuery`, {
          method: "post",
          contentType: "application/json",
          payload: JSON.stringify(answerPayload)
        });
        Logger.log("AnswerCallbackQuery sent successfully");
      } catch (err) {
        Logger.log("Error sending answerCallbackQuery: " + err.message);
      }

      // Update Telegram message text
      try {
        const editPayload = {
          chat_id: callback.message.chat.id,
          message_id: callback.message.message_id,
          text: `Request ${requestId} has been *${decision.toUpperCase()}* by ${approverName}`,
          parse_mode: "Markdown"
        };
        UrlFetchApp.fetch(`https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/editMessageText`, {
          method: "post",
          contentType: "application/json",
          payload: JSON.stringify(editPayload)
        });
        Logger.log("editMessageText sent successfully");
      } catch (err) {
        Logger.log("Error editing Telegram message: " + err.message);
      }

    } else {
      Logger.log("No callback_query found in payload.");
    }

    return ContentService.createTextOutput("OK");

  } catch (err) {
    Logger.log("Error in doPost: " + err.message);
    return ContentService.createTextOutput("Error: " + err.message);
  }
}


/**
 * Updates the sheet and emails the requester.
 */
function processApprovalDecision(requestId, decision, approverName) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    Logger.log("Sheet not found: " + SHEET_NAME);
    return;
  }

  const data = sheet.getDataRange().getValues();
  Logger.log(`Looking for Request ID: "${requestId}"`);

  let found = false;

  for (let i = 1; i < data.length; i++) {
    const sheetRequestId = String(data[i][7]).trim(); // Column H = index 7
    Logger.log(`Checking sheet row ${i + 1}: "${sheetRequestId}"`);

    if (sheetRequestId === requestId) {
      found = true;

      // Update Status, Timestamp, Approver
      sheet.getRange(i + 1, 9).setValue(decision.charAt(0).toUpperCase() + decision.slice(1));
      sheet.getRange(i + 1, 10).setValue(new Date());
      sheet.getRange(i + 1, 11).setValue(approverName);

      // Calculate time taken for decision
      const requestTime = new Date(data[i][0]);
      const diffSec = (new Date() - requestTime) / 1000;
      const hh = Math.floor(diffSec / 3600);
      const mm = Math.floor((diffSec % 3600) / 60);
      const ssVal = Math.floor(diffSec % 60);
      const formatted = `${hh}:${mm.toString().padStart(2, '0')}:${ssVal.toString().padStart(2, '0')}`;
      sheet.getRange(i + 1, 13).setValue(formatted);

      // Send email
      const requesterEmail = data[i][2];
      const requesterName = data[i][1];

      try {
        if (requesterEmail) {
          MailApp.sendEmail(
            requesterEmail,
            `Leave Request ${requestId} ${decision.charAt(0).toUpperCase() + decision.slice(1)}`,
            `Hello ${requesterName},\n\nYour leave request (${requestId}) has been ${decision.charAt(0).toUpperCase() + decision.slice(1)} by ${approverName}.\n\nThank you.`
          );
          Logger.log(`Email sent to ${requesterEmail}`);
        } else {
          Logger.log(`No email found for request ${requestId}`);
        }
      } catch (err) {
        Logger.log(`Error sending email for request ${requestId}: ${err.message}`);
      }

      Logger.log(`Updated request ${requestId}: ${decision}`);
      break;
    }
  }

  if (!found) {
    Logger.log(`Request ID ${requestId} not found in the sheet.`);
  }
}


/**
 * Notify managers on Telegram when a leave is auto-approved or auto-rejected
 */
function notifyManagersTelegram(message) {
  const url = `https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/sendMessage`;
  const payload = {
    chat_id: TELEGRAM_CHAT_ID, // your manager group chat ID
    text: message,
    parse_mode: "Markdown"
  };

  try {
    UrlFetchApp.fetch(url, {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify(payload)
    });
    Logger.log("Manager notification sent to Telegram.");
  } catch (e) {
    Logger.log("Failed to send manager notification: " + e.message);
  }
}


