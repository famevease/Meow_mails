const EMAIL_SENT_COL = "Email Sent";

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Meow Mails")
    .addItem("Open Meow Mails box", "showDialog")
    .addItem("Check Quota", "checkQuota")
    .addToUi();
}

function showDialog() {
  const html = HtmlService.createHtmlOutputFromFile('index')
    .setWidth(400)
    .setHeight(500);
  SpreadsheetApp.getUi().showModalDialog(html, 'Meow Mails');
}

function checkQuota() {
  const ui = SpreadsheetApp.getUi();
  
  try {
    const quota = MailApp.getRemainingDailyQuota();
  
    ui.alert(
      "Quota check", 
      `You remaining quota: ${quota} email`, 
      ui.ButtonSet.OK
    );
  } catch (err) {
    ui.alert("Error", "Can't check quota: " + err.message, ui.ButtonSet.OK);
  }
}

function getGmailDrafts() {
  return GmailApp.getDrafts().map(draft => ({
    id: draft.getId(),
    subject: draft.getMessage().getSubject() || "(No draft found)"
  }));
}

function getSheetHeaders() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const lastCol = sheet.getLastColumn();
  return lastCol === 0 ? [] : sheet.getRange(1, 1, 1, lastCol).getValues()[0];
}

function sendEmails(subjectLine, sheet, recipientColName) {
  if (!subjectLine) return;

  const emailTemplate = getGmailTemplateFromDrafts_(subjectLine);
  const dataRange = sheet.getDataRange();
  const data = dataRange.getDisplayValues();
  const heads = data.shift() || []; 

  let emailSentColIdx = heads.indexOf(EMAIL_SENT_COL);
  if (emailSentColIdx === -1) {
    emailSentColIdx = heads.length;
    heads.push(EMAIL_SENT_COL);
    sheet.getRange(1, emailSentColIdx + 1).setValue(EMAIL_SENT_COL);
  }

  const obj = data.map(r => heads.reduce((o, k, i) => { 
    o[k] = r[i] || ""; 
    return o; 
  }, {}));

  const out = [];

  obj.forEach(row => {
    if (row[EMAIL_SENT_COL] === "" && row[recipientColName]) {
      try {
        const msgObj = fillInTemplateFromObject_(emailTemplate.message, row);
        GmailApp.sendEmail(row[recipientColName], msgObj.subject, msgObj.text, {
          htmlBody: msgObj.html,
          attachments: emailTemplate.attachments,
          inlineImages: emailTemplate.inlineImages,
        });
        out.push([new Date()]);
      } catch (e) {
        out.push([e.message]);
      }
    } else {
      out.push([row[EMAIL_SENT_COL]]);
    }
  });

  if (out.length > 0) {
    sheet.getRange(2, emailSentColIdx + 1, out.length).setValues(out);
  }
}

function getGmailTemplateFromDrafts_(subject_line) {
  const draft = GmailApp.getDrafts().find(d => d.getMessage().getSubject() === subject_line);
  if (!draft) throw new Error("Oops - can't find Gmail draft");

  const msg = draft.getMessage();
  const allInlineImages = msg.getAttachments({ includeInlineImages: true, includeAttachments: false });
  const attachments = msg.getAttachments({ includeInlineImages: false });
  const htmlBody = msg.getBody();

  const img_obj = allInlineImages.reduce((obj, i) => { 
    obj[i.getName()] = i; 
    return obj; 
  }, {});
  
  const matches = [...htmlBody.matchAll(/<img.*?src="cid:(.*?)".*?alt="(.*?)"[^\>]+>/g)];
  const inlineImagesObj = {};
  matches.forEach(match => inlineImagesObj[match[1]] = img_obj[match[2]]);

  return {
    message: { subject: subject_line, text: msg.getPlainBody(), html: htmlBody },
    attachments: attachments,
    inlineImages: inlineImagesObj,
  };
}

function fillInTemplateFromObject_(template, data) {
  let template_string = JSON.stringify(template);
  template_string = template_string.replace(/{{[^{}]+}}/g, key => escapeData_(data[key.replace(/[{}]+/g, "")] || ""));
  return JSON.parse(template_string);
}


function setScheduleData(draftId, dateTimeString, recipientCol) {
  const scheduledTime = new Date(dateTimeString);
  if (scheduledTime <= new Date()) throw new Error("Date Input must be filled");
  
  const props = PropertiesService.getUserProperties();
  props.setProperty('MEOW_DRAFT_ID', draftId);
  props.setProperty('MEOW_SHEET_NAME', SpreadsheetApp.getActiveSheet().getName());
  props.setProperty('MEOW_RECIPIENT_COL', recipientCol); 
  
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'executeScheduledSend') ScriptApp.deleteTrigger(t);
  });
  
  ScriptApp.newTrigger('executeScheduledSend').timeBased().at(scheduledTime).create();
  
  const formattedTime = Utilities.formatDate(scheduledTime, Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");
  return `Success! Mails will be sent at: ${formattedTime}`;
}

function executeScheduledSend() {
  const props = PropertiesService.getUserProperties();
  const draftId = props.getProperty('MEOW_DRAFT_ID');
  const sheetName = props.getProperty('MEOW_SHEET_NAME');
  const recipientCol = props.getProperty('MEOW_RECIPIENT_COL');
  
  if (!draftId) return; 
  
  try {
    const draft = GmailApp.getDraft(draftId);
    if (draft) {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const sheet = ss.getSheetByName(sheetName) || ss.getSheets()[0];
      sendEmails(draft.getMessage().getSubject(), sheet, recipientCol); 
    }
  } finally {
    props.deleteProperty('MEOW_DRAFT_ID');
    props.deleteProperty('MEOW_SHEET_NAME');
    props.deleteProperty('MEOW_RECIPIENT_COL');
  }
}

function executeFastSend(draftId, recipientCol) {
  if (!draftId) throw new Error("Error: No draft found");
  
  const draft = GmailApp.getDraft(draftId);
  if (!draft) throw new Error("Error: Draft not exist or deleted");
  
  const subject = draft.getMessage().getSubject();
  const sheet = SpreadsheetApp.getActiveSheet();
  sendEmails(subject, sheet, recipientCol);
  
  return "Fast Sent Success";
}

function escapeData_(str) {
  return str.replace(/[\\]/g, "\\\\")
            .replace(/[\"]/g, '\\"')
            .replace(/[\/]/g, "\\/")
            .replace(/[\b]/g, "\\b")
            .replace(/[\f]/g, "\\f")
            .replace(/[\n]/g, "\\n")
            .replace(/[\r]/g, "\\r")
            .replace(/[\t]/g, "\\t");
}