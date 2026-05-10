/*

Based on script provided at
https://developers.google.com/apps-script/samples/automations/mail-merge

Copyright 2022 Martin Hawksey

Licensed under the Apache License, Version 2.0 (the "License");
you may not use this file except in compliance with the License.
You may obtain a copy of the License at

    https://www.apache.org/licenses/LICENSE-2.0

Unless required by applicable law or agreed to in writing, software
distributed under the License is distributed on an "AS IS" BASIS,
WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
See the License for the specific language governing permissions and
limitations under the License.
*/

/**
 * @OnlyCurrentDoc
 */

/**
 * Default column names — can be overridden per-spreadsheet via Settings.
 */
const DEFAULT_RECIPIENT_COL = "Recipient";
const DEFAULT_EMAIL_SENT_COL = "Email Sent";

/**
 * Returns the configured column names for this spreadsheet,
 * falling back to defaults if not set.
 */
function getColumnSettings_() {
  const props = PropertiesService.getDocumentProperties();
  return {
    recipientCol: props.getProperty("recipientCol") || DEFAULT_RECIPIENT_COL,
    emailSentCol: props.getProperty("emailSentCol") || DEFAULT_EMAIL_SENT_COL,
  };
}

/**
 * Creates the menu item "Mail Merge" for user to run scripts on drop-down.
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu("Mail Merge")
    .addItem("Send Test Email", "showDraftPickerTest")
    .addItem("Create Drafts", "showDraftPickerDrafts")
    .addItem("Send Emails", "showDraftPickerSend")
    .addSeparator()
    .addItem("Settings", "showSettings")
    .addToUi();
}

// ──────────────────────────────────────────────
// Draft picker entry points
// ──────────────────────────────────────────────

function showDraftPickerTest() { showDraftPicker_("test"); }
function showDraftPickerDrafts() { showDraftPicker_("drafts"); }
function showDraftPickerSend() { showDraftPicker_("send"); }

/**
 * Shows a prompt listing recent template drafts for the user to pick from,
 * then routes to the appropriate action.
 */
function showDraftPicker_(mode) {
  const ui = SpreadsheetApp.getUi();
  const drafts = GmailApp.getDrafts();
  // Only show drafts that have no recipients (To field empty) — these are templates
  const templates = drafts.filter((d) => {
    const to = d.getMessage().getTo();
    return !to || to.trim() === "";
  }).slice(0, 10);

  if (templates.length === 0) {
    ui.alert("No template drafts found. Create a draft with no recipients to use as a template.");
    return;
  }

  const subjects = templates.map((d) => d.getMessage().getSubject() || "(no subject)");
  const list = subjects.map((s, i) => (i + 1) + ". " + s).join("\n");

  const response = ui.prompt(
    "Mail Merge — Select Template",
    "Enter the number of the draft to use:\n\n" + list,
    ui.ButtonSet.OK_CANCEL,
  );

  if (response.getSelectedButton() !== ui.Button.OK) return;

  const choice = parseInt(response.getResponseText(), 10);
  if (isNaN(choice) || choice < 1 || choice > subjects.length) {
    ui.alert("Invalid selection.");
    return;
  }

  const subject = subjects[choice - 1];
  if (mode === "test") {
    sendTestEmail(subject);
  } else if (mode === "drafts") {
    createDrafts(subject);
  } else {
    sendEmails(subject);
  }
}

// ──────────────────────────────────────────────
// Settings
// ──────────────────────────────────────────────

function showSettings() {
  const ui = SpreadsheetApp.getUi();
  const settings = getColumnSettings_();

  const recipientResponse = ui.prompt(
    "Settings — Recipient Column",
    "Column name for email addresses (currently: \"" + settings.recipientCol + "\").\n\nLeave blank to keep current value.",
    ui.ButtonSet.OK_CANCEL,
  );
  if (recipientResponse.getSelectedButton() !== ui.Button.OK) return;

  const statusResponse = ui.prompt(
    "Settings — Status Column",
    "Column name for send status (currently: \"" + settings.emailSentCol + "\").\n\nLeave blank to keep current value.",
    ui.ButtonSet.OK_CANCEL,
  );
  if (statusResponse.getSelectedButton() !== ui.Button.OK) return;

  const props = PropertiesService.getDocumentProperties();
  const newRecipient = recipientResponse.getResponseText().trim();
  const newStatus = statusResponse.getResponseText().trim();

  if (newRecipient) props.setProperty("recipientCol", newRecipient);
  if (newStatus) props.setProperty("emailSentCol", newStatus);

  const final = getColumnSettings_();
  ui.alert("Settings Saved",
    "Recipient column: \"" + final.recipientCol + "\"\nStatus column: \"" + final.emailSentCol + "\"",
    ui.ButtonSet.OK);
}

// ──────────────────────────────────────────────
// Shared helpers
// ──────────────────────────────────────────────

/**
 * Parse a recipient cell value into an array of email addresses.
 * Splits on commas, semicolons, and whitespace.
 * Returns { valid: [...], invalid: [...] }
 */
function parseRecipients_(cellValue) {
  const raw = String(cellValue || "").trim();
  if (!raw) return { valid: [], invalid: [] };
  const tokens = raw.split(/[,;\s]+/).filter((t) => t !== "");
  const valid = [];
  const invalid = [];
  tokens.forEach((t) => {
    if (/^[^\s@<>]+@[^\s@<>]+\.[^\s@<>]+$/.test(t)) {
      valid.push(t);
    } else {
      invalid.push(t);
    }
  });
  return { valid, invalid };
}

/**
 * Get a Gmail draft message by matching the subject line.
 * @param {string} subject_line to search for draft message
 * @return {object} containing the subject, plain and html message body, from, attachments
 */
function getGmailTemplateFromDrafts_(subject_line) {
  try {
    const drafts = GmailApp.getDrafts();
    const draft = drafts.filter(
      (d) => d.getMessage().getSubject() === subject_line,
    )[0];
    const msg = draft.getMessage();

    // Handles inline images and attachments so they can be included in the merge
    // Based on https://stackoverflow.com/a/65813881/1027723
    const allInlineImages = draft.getMessage().getAttachments({
      includeInlineImages: true,
      includeAttachments: false,
    });
    const attachments = draft
      .getMessage()
      .getAttachments({ includeInlineImages: false });
    const htmlBody = msg.getBody();

    // Creates an inline image object with the image name as key
    const img_obj = allInlineImages.reduce((obj, i) => {
      obj[i.getName()] = i;
      return obj;
    }, {});

    // Regexp searches for all img string positions with cid
    const imgexp = /<img.*?src="cid:(.*?)".*?alt="(.*?)"[^\>]+>/g;
    const matches = [...htmlBody.matchAll(imgexp)];

    const inlineImagesObj = {};
    for (const match of matches) {
      inlineImagesObj[match[1]] = img_obj[match[2]];
    }

    return {
      message: {
        subject: subject_line,
        text: msg.getPlainBody(),
        html: htmlBody,
      },
      from: msg.getFrom(),
      attachments: attachments,
      inlineImages: inlineImagesObj,
    };
  } catch (e) {
    throw new Error("Oops - can't find Gmail draft");
  }
}

/**
 * Fill template string with data object.
 * @param {object} template object containing {{}} markers which are replaced with data
 * @param {object} data object used to replace {{}} markers
 * @return {object} message replaced with data
 */
function fillInTemplateFromObject_(template, data) {
  let template_string = JSON.stringify(template);
  template_string = template_string.replace(/{{[^{}]+}}/g, (key) => {
    return escapeData_(data[key.replace(/[{}]+/g, "")] || "");
  });
  return JSON.parse(template_string);
}

/**
 * Escape cell data to make JSON safe.
 * @param {string} str to escape JSON special characters from
 * @return {string} escaped string
 */
function escapeData_(str) {
  return str
    .replace(/[\\]/g, "\\\\")
    .replace(/[\"]/g, '\\"')
    .replace(/[\/]/g, "\\/")
    .replace(/[\b]/g, "\\b")
    .replace(/[\f]/g, "\\f")
    .replace(/[\n]/g, "\\n")
    .replace(/[\r]/g, "\\r")
    .replace(/[\t]/g, "\\t");
}

/**
 * Loads template, reads sheet, validates columns and placeholders,
 * and returns everything needed for sending/drafting.
 */
function loadMergeData_(subjectLine, sheet) {
  if (!subjectLine) {
    throw new Error("No draft subject line provided.");
  }
  sheet = sheet || SpreadsheetApp.getActiveSheet();

  const settings = getColumnSettings_();
  const recipientCol = settings.recipientCol;
  const emailSentCol = settings.emailSentCol;

  const emailTemplate = getGmailTemplateFromDrafts_(subjectLine);

  // Extract sender name from the draft's From field
  const fromHeader = emailTemplate.from || "";
  const nameMatch = fromHeader.match(/^([^<]+)</);
  const senderName = nameMatch ? nameMatch[1].trim() : "";

  const dataRange = sheet.getDataRange();
  const data = dataRange.getDisplayValues();
  const heads = data.shift();

  const emailSentColIdx = heads.indexOf(emailSentCol);
  const recipientColIdx = heads.indexOf(recipientCol);

  if (recipientColIdx === -1) {
    throw new Error('Missing required column "' + recipientCol + '". Found columns: ' + heads.join(', '));
  }
  if (emailSentColIdx === -1) {
    throw new Error('Missing required column "' + emailSentCol + '". Found columns: ' + heads.join(', '));
  }

  // Check that all placeholders in the template have matching columns
  const templateText = emailTemplate.message.subject + " " +
    emailTemplate.message.text + " " + emailTemplate.message.html;
  const placeholders = [...new Set(
    (templateText.match(/{{[^{}]+}}/g) || []).map((p) => p.replace(/[{}]+/g, "")),
  )];
  const missingColumns = placeholders.filter((p) => !heads.includes(p));
  if (missingColumns.length > 0) {
    throw new Error(
      "Template has placeholders without matching columns: " +
        missingColumns.map((c) => "{{" + c + "}}").join(", ") +
        ". Available columns: " + heads.join(", "),
    );
  }

  // Convert 2d array into object array
  const obj = data.map((r) =>
    heads.reduce((o, k, i) => {
      o[k] = r[i] || "";
      return o;
    }, {}),
  );

  return { emailTemplate, senderName, heads, obj, emailSentColIdx, recipientCol, emailSentCol, sheet };
}

// ──────────────────────────────────────────────
// Mode: Send Test Email
// ──────────────────────────────────────────────

function sendTestEmail(subjectLine) {
  const ui = SpreadsheetApp.getUi();
  const mergeData = loadMergeData_(subjectLine);
  const { emailTemplate, senderName, obj } = mergeData;

  if (obj.length === 0) {
    ui.alert("No data rows found in the sheet.");
    return;
  }

  // Prompt for row number
  const rowResponse = ui.prompt(
    "Test Email — Select Row",
    "Which data row to use for test data? (1 to " + obj.length + ")",
    ui.ButtonSet.OK_CANCEL,
  );
  if (rowResponse.getSelectedButton() !== ui.Button.OK) return;

  const rowNum = parseInt(rowResponse.getResponseText(), 10);
  if (isNaN(rowNum) || rowNum < 1 || rowNum > obj.length) {
    ui.alert("Invalid row number.");
    return;
  }

  // Prompt for test email address
  const emailResponse = ui.prompt(
    "Test Email — Recipient",
    "Enter the email address to send the test to:",
    ui.ButtonSet.OK_CANCEL,
  );
  if (emailResponse.getSelectedButton() !== ui.Button.OK) return;

  const testRecipients = parseRecipients_(emailResponse.getResponseText());
  if (testRecipients.invalid.length > 0) {
    ui.alert("Invalid email address: " + testRecipients.invalid.join(", "));
    return;
  }
  if (testRecipients.valid.length === 0) {
    ui.alert("No email address provided.");
    return;
  }

  const row = obj[rowNum - 1];
  const msgObj = fillInTemplateFromObject_(emailTemplate.message, row);
  const toAddress = testRecipients.valid.join(",");

  GmailApp.sendEmail(toAddress, "[TEST] " + msgObj.subject, msgObj.text, {
    htmlBody: msgObj.html,
    name: senderName,
    attachments: emailTemplate.attachments,
    inlineImages: emailTemplate.inlineImages,
  });

  ui.alert("Test Email Sent", "Test email sent to " + toAddress + " using data from row " + rowNum + ".", ui.ButtonSet.OK);
}

// ──────────────────────────────────────────────
// Mode: Create Drafts
// ──────────────────────────────────────────────

function createDrafts(subjectLine) {
  const ui = SpreadsheetApp.getUi();
  const mergeData = loadMergeData_(subjectLine);
  const { emailTemplate, senderName, obj, emailSentColIdx, recipientCol, emailSentCol, sheet } = mergeData;

  const pendingCount = obj.filter((row) => row[emailSentCol] === "").length;

  if (pendingCount === 0) {
    ui.alert("No drafts to create. All rows already have a value in the \"" + emailSentCol + "\" column.");
    return;
  }

  const confirm = ui.alert(
    "Confirm Create Drafts",
    "About to create " + pendingCount + " draft(s). Continue?",
    ui.ButtonSet.YES_NO,
  );
  if (confirm !== ui.Button.YES) return;

  const out = [];
  let draftCount = 0;
  let errorCount = 0;

  obj.forEach((row) => {
    if (row[emailSentCol] === "") {
      try {
        const recipients = parseRecipients_(row[recipientCol]);
        if (recipients.invalid.length > 0) {
          throw new Error("Invalid email address(es): " + recipients.invalid.join(", "));
        }
        if (recipients.valid.length === 0) {
          throw new Error("No email address provided");
        }

        const msgObj = fillInTemplateFromObject_(emailTemplate.message, row);
        const toAddress = recipients.valid.join(",");

        GmailApp.createDraft(toAddress, msgObj.subject, msgObj.text, {
          htmlBody: msgObj.html,
          name: senderName,
          attachments: emailTemplate.attachments,
          inlineImages: emailTemplate.inlineImages,
        });

        out.push(["Draft created " + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm")]);
        draftCount++;
      } catch (e) {
        out.push([e.message]);
        errorCount++;
      }
    } else {
      out.push([row[emailSentCol]]);
    }
  });

  sheet.getRange(2, emailSentColIdx + 1, out.length).setValues(out);

  let summary = draftCount + " draft(s) created.";
  if (errorCount > 0) {
    summary += "\n" + errorCount + " error(s) — see the \"" + emailSentCol + "\" column for details.";
  }
  ui.alert("Create Drafts Complete", summary, ui.ButtonSet.OK);
}

// ──────────────────────────────────────────────
// Mode: Send Emails
// ──────────────────────────────────────────────

function sendEmails(subjectLine) {
  const ui = SpreadsheetApp.getUi();
  const mergeData = loadMergeData_(subjectLine);
  const { emailTemplate, senderName, obj, emailSentColIdx, recipientCol, emailSentCol, sheet } = mergeData;

  const pendingCount = obj.filter((row) => row[emailSentCol] === "").length;

  if (pendingCount === 0) {
    ui.alert("No emails to send. All rows already have a value in the \"" + emailSentCol + "\" column.");
    return;
  }

  const confirm = ui.alert(
    "Confirm Send",
    "About to send " + pendingCount + " email(s). Continue?",
    ui.ButtonSet.YES_NO,
  );
  if (confirm !== ui.Button.YES) return;

  const out = [];
  let sentCount = 0;
  let errorCount = 0;

  obj.forEach((row) => {
    if (row[emailSentCol] === "") {
      try {
        const recipients = parseRecipients_(row[recipientCol]);
        if (recipients.invalid.length > 0) {
          throw new Error("Invalid email address(es): " + recipients.invalid.join(", "));
        }
        if (recipients.valid.length === 0) {
          throw new Error("No email address provided");
        }

        const msgObj = fillInTemplateFromObject_(emailTemplate.message, row);
        const toAddress = recipients.valid.join(",");

        GmailApp.sendEmail(toAddress, msgObj.subject, msgObj.text, {
          htmlBody: msgObj.html,
          name: senderName,
          attachments: emailTemplate.attachments,
          inlineImages: emailTemplate.inlineImages,
        });

        out.push([new Date()]);
        sentCount++;
      } catch (e) {
        out.push([e.message]);
        errorCount++;
      }
    } else {
      out.push([row[emailSentCol]]);
    }
  });

  sheet.getRange(2, emailSentColIdx + 1, out.length).setValues(out);

  let summary = sentCount + " email(s) sent successfully.";
  if (errorCount > 0) {
    summary += "\n" + errorCount + " error(s) — see the \"" + emailSentCol + "\" column for details.";
  }
  ui.alert("Mail Merge Complete", summary, ui.ButtonSet.OK);
}
