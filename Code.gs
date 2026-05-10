// To learn how to use this script, refer to the documentation:
// https://developers.google.com/apps-script/samples/automations/mail-merge

/*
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
 * Change these to match the column names you are using for email
 * recipient addresses and email sent column.
 */
const RECIPIENT_COL = "Email address";
const EMAIL_SENT_COL = "Save the date sent?";

/**
 * Creates the menu item "Mail Merge" for user to run scripts on drop-down.
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu("Mail Merge").addItem("Send Emails", "showDraftPicker").addToUi();
}

/**
 * Shows a prompt listing recent drafts for the user to pick from.
 */
function showDraftPicker() {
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

  sendEmails(subjects[choice - 1]);
}

/**
 * Sends emails from sheet data.
 * @param {string} subjectLine (optional) for the email draft message
 * @param {Sheet} sheet to read data from
 */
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

function sendEmails(subjectLine, sheet = SpreadsheetApp.getActiveSheet()) {
  if (!subjectLine) {
    throw new Error("No draft subject line provided.");
  }
  const processedSubjectLine = subjectLine;

  // Gets the draft Gmail message to use as a template
  const emailTemplate = getGmailTemplateFromDrafts_(processedSubjectLine);

  // Extract sender name from the draft's From field (e.g. "Jane Doe <jane@example.com>")
  const fromHeader = emailTemplate.from || "";
  const nameMatch = fromHeader.match(/^([^<]+)</);
  const senderName = nameMatch ? nameMatch[1].trim() : "";

  // Gets the data from the passed sheet
  const dataRange = sheet.getDataRange();
  // Fetches displayed values for each row in the Range HT Andrew Roberts
  // https://mashe.hawksey.info/2020/04/a-bulk-email-mail-merge-with-gmail-and-google-sheets-solution-evolution-using-v8/#comment-187490
  // @see https://developers.google.com/apps-script/reference/spreadsheet/range#getdisplayvalues
  const data = dataRange.getDisplayValues();

  // Assumes row 1 contains our column headings
  const heads = data.shift();

  // Gets the index of the column named 'Email Status' (Assumes header names are unique)
  // @see http://ramblings.mcpher.com/Home/excelquirks/gooscript/arrayfunctions
  const emailSentColIdx = heads.indexOf(EMAIL_SENT_COL);
  const recipientColIdx = heads.indexOf(RECIPIENT_COL);

  if (recipientColIdx === -1) {
    throw new Error('Missing required column "' + RECIPIENT_COL + '". Found columns: ' + heads.join(', '));
  }
  if (emailSentColIdx === -1) {
    throw new Error('Missing required column "' + EMAIL_SENT_COL + '". Found columns: ' + heads.join(', '));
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

  // Converts 2d array into an object array
  // See https://stackoverflow.com/a/22917499/1027723
  // For a pretty version, see https://mashe.hawksey.info/?p=17869/#comment-184945
  const obj = data.map((r) =>
    heads.reduce((o, k, i) => {
      o[k] = r[i] || "";
      return o;
    }, {}),
  );

  // Count how many emails will be sent (rows without a sent status)
  const ui = SpreadsheetApp.getUi();
  const pendingCount = obj.filter((row) => row[EMAIL_SENT_COL] === "").length;

  if (pendingCount === 0) {
    ui.alert("No emails to send. All rows already have a value in the \"" + EMAIL_SENT_COL + "\" column.");
    return;
  }

  const confirm = ui.alert(
    "Confirm Send",
    "About to send " + pendingCount + " email(s). Continue?",
    ui.ButtonSet.YES_NO,
  );
  if (confirm !== ui.Button.YES) return;

  // Creates an array to record sent emails
  const out = [];
  let sentCount = 0;
  let errorCount = 0;

  // Loops through all the rows of data
  obj.forEach((row, rowIdx) => {
    // Only sends emails if email_sent cell is blank and not hidden by a filter
    if (row[EMAIL_SENT_COL] === "") {
      try {
        const recipients = parseRecipients_(row[RECIPIENT_COL]);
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
        // Edits cell to record email sent date
        out.push([new Date()]);
        sentCount++;
      } catch (e) {
        // modify cell to record error
        out.push([e.message]);
        errorCount++;
      }
    } else {
      out.push([row[EMAIL_SENT_COL]]);
    }
  });

  // Updates the sheet with new data
  sheet.getRange(2, emailSentColIdx + 1, out.length).setValues(out);

  // Show summary
  let summary = sentCount + " email(s) sent successfully.";
  if (errorCount > 0) {
    summary += "\n" + errorCount + " error(s) — see the \"" + EMAIL_SENT_COL + "\" column for details.";
  }
  ui.alert("Mail Merge Complete", summary, ui.ButtonSet.OK);

  /**
   * Get a Gmail draft message by matching the subject line.
   * @param {string} subject_line to search for draft message
   * @return {object} containing the subject, plain and html message body and attachments
   */
  function getGmailTemplateFromDrafts_(subject_line) {
    try {
      // get drafts
      const drafts = GmailApp.getDrafts();
      // filter the drafts that match subject line
      const draft = drafts.filter(subjectFilter_(subject_line))[0];
      // get the message object
      const msg = draft.getMessage();

      // Handles inline images and attachments so they can be included in the merge
      // Based on https://stackoverflow.com/a/65813881/1027723
      // Gets all attachments and inline image attachments
      const allInlineImages = draft.getMessage().getAttachments({
        includeInlineImages: true,
        includeAttachments: false,
      });
      const attachments = draft
        .getMessage()
        .getAttachments({ includeInlineImages: false });
      const htmlBody = msg.getBody();

      // Creates an inline image object with the image name as key
      // (can't rely on image index as array based on insert order)
      const img_obj = allInlineImages.reduce((obj, i) => {
        obj[i.getName()] = i;
        return obj;
      }, {});

      //Regexp searches for all img string positions with cid
      const imgexp = /<img.*?src="cid:(.*?)".*?alt="(.*?)"[^\>]+>/g;
      const matches = [...htmlBody.matchAll(imgexp)];

      //Initiates the allInlineImages object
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

    /**
     * Filter draft objects with the matching subject linemessage by matching the subject line.
     * @param {string} subject_line to search for draft message
     * @return {object} GmailDraft object
     */
    function subjectFilter_(subject_line) {
      return (element) => {
        if (element.getMessage().getSubject() === subject_line) {
          return element;
        }
      };
    }
  }

  /**
   * Fill template string with data object
   * @see https://stackoverflow.com/a/378000/1027723
   * @param {string} template string containing {{}} markers which are replaced with data
   * @param {object} data object used to replace {{}} markers
   * @return {object} message replaced with data
   */
  function fillInTemplateFromObject_(template, data) {
    // We have two templates one for plain text and the html body
    // Stringifing the object means we can do a global replace
    let template_string = JSON.stringify(template);

    // Token replacement
    template_string = template_string.replace(/{{[^{}]+}}/g, (key) => {
      return escapeData_(data[key.replace(/[{}]+/g, "")] || "");
    });
    return JSON.parse(template_string);
  }

  /**
   * Escape cell data to make JSON safe
   * @see https://stackoverflow.com/a/9204218/1027723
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
}
