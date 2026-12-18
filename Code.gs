// Park Pilot script. Paste all of this into Apps Script, replacing everything there.

var BRAND = "Park Pilot";
var OWNER_EMAIL = "TheParkPilot@gmail.com";
var SHEET_NAME = "Submissions";
var MODEL = "claude-sonnet-5-5";
var HEADERS = ["Received", "Status", "Name", "Email", "Phone", "Best contact", "Marketing OK",
  "Budget feel", "Earliest arrival", "Latest departure", "Ideal nights", "Adults", "Children", "Ages",
  "Full answers", "Plan sent to client"];
var COL = { status: 2, name: 3, email: 4, summary: 15, plan: 16 };
var EMAIL_RE = /^\S+@\S+\.\S+$/;

function doPost(e) {
  var data = JSON.parse(e.postData.contents);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (data.type === "contact") {
      handleContact_(data);
    } else {
      var a = data.answers || {};
      var sh = getSheet_();
      sh.appendRow([new Date(), "Queued", a.name || "", String(a.email || "").trim(), a.phone || "", a.contact || "",
        a.optIn ? "Yes" : "No", a.budget || "", a.start || "", a.end || "", a.ideal || "",
        a.adults || "", a.kids || "", a.ages || "", data.summary || "", ""]);
      scheduleProcessing_();
    }
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
}

// Contact form: logs the message and emails it to you right away.
function handleContact_(d) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName("Contact messages");
  if (!sh) {
    sh = ss.insertSheet("Contact messages");
    sh.appendRow(["Received", "Name", "Email", "Phone", "Topic", "Message"]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 6).setFontWeight("bold");
  }
  var email = String(d.email || "").trim();
  sh.appendRow([new Date(), d.name || "", email, d.phone || "", d.topic || "", d.message || ""]);
  var msg = {
    to: OWNER_EMAIL,
    subject: BRAND + " message from " + (d.name || "a visitor") + ": " + (d.topic || "General"),
    body: "From: " + (d.name || "") + "\nEmail: " + email + "\nPhone: " + (d.phone || "") +
      "\nTopic: " + (d.topic || "") + "\n\n" + (d.message || "") + "\n\nReply to this email to answer them directly."
  };
  if (EMAIL_RE.test(email)) msg.replyTo = email;
  MailApp.sendEmail(msg);
}

// Runs a few seconds after each submission so the client's browser isn't kept waiting.
function processQueue() {
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(1000)) return;
  var more = false;
  try {
    var sh = getSheet_();
    var rows = sh.getDataRange().getValues();
    var key = PropertiesService.getScriptProperties().getProperty("ANTHROPIC_API_KEY");
    for (var r = 1; r < rows.length; r++) {
      if (rows[r][COL.status - 1] !== "Queued") continue;
      var name = String(rows[r][COL.name - 1]);
      var email = String(rows[r][COL.email - 1]);
      var summary = String(rows[r][COL.summary - 1]);
      sh.getRange(r + 1, COL.status).setValue("Working");
      var plan = "";
      if (key) {
        try { plan = writePlan_(key, summary); } catch (err) { console.error(err); }
      }
      var first = name.split(" ")[0] || "there";
      if (plan) {
        sendClient_(email, "Your " + BRAND + " trip plan", plan);
      } else {
        sendClient_(email, "Your " + BRAND + " pre-flight check is in",
          "Hi " + first + ",\n\nThanks for completing your pre-flight check. Your Pilot is building three versions of your " +
          "Walt Disney World trip (budget, moderate and best vacation ever) and will email them to you soon.\n\n" +
          "Have a question in the meantime? Just reply to this email to reach your Pilot.\n\n" + BRAND);
      }
      MailApp.sendEmail({
        to: OWNER_EMAIL,
        subject: "New " + BRAND + " pre-flight check: " + name,
        body: summary + "\n\n---\n" + (plan ? "Trip plan emailed to the client:\n\n" + plan :
          "No plan was generated automatically (no API key set, or the request failed). The client got a confirmation email; send their plan yourself.")
      });
      sh.getRange(r + 1, COL.status).setValue("Sent");
      sh.getRange(r + 1, COL.plan).setValue(plan ? "Yes, automatic" : "No, confirmation only");
    }
    var statuses = sh.getRange(1, COL.status, sh.getLastRow(), 1).getValues();
    for (var i = 0; i < statuses.length; i++) { if (statuses[i][0] === "Queued") more = true; }
  } finally {
    lock.releaseLock();
  }
  if (more) scheduleProcessing_(); else clearTriggers_();
}

function writePlan_(key, summary) {
  var system = [
    "You are a trip planner for " + BRAND + ", an independent Walt Disney World trip planning service that is not affiliated with Disney.",
    "From the client's pre-flight check answers, write three versions of their trip: Budget, Moderate and Best vacation ever.",
    "Use the daily crowd levels provided to pick the best dates inside their window; prefer lower-crowd days for park days.",
    "Match their answers closely: party, ages, length range, day pattern, flights, hotel location and tier, beds, amenities, parks, park and rest days, Park Hopper, Lightning Lane, ride intensity, pace, midday break, favorite characters, must-dos, dining style and budget, dietary needs, transport and extras.",
    "For each version give: dates and number of nights, a named Disney World resort and why it fits, a short day-by-day plan with the parks, rides, character meets and food for each day, and an estimated total for the whole party.",
    "Start with a 3-line comparison of the three versions. End with a short list of things to confirm before booking.",
    "All prices are estimates: say 'about' and never present a price as a quote. Do not invent exact prices you are unsure of; give rounded ranges.",
    "Write as a friendly plain-text email addressed to the client by first name. No markdown: no #, *, or tables. Use short headings in capitals and simple dashes for lists. Keep it under 900 words.",
    "Sign off as 'Your Pilot at " + BRAND + "' and say they can reply to this email to talk with their Pilot."
  ].join("\n");
  var res = UrlFetchApp.fetch("https://api.anthropic.com/v1/messages", {
    method: "post",
    contentType: "application/json",
    headers: { "x-api-key": key, "anthropic-version": "2023-06-01" },
    payload: JSON.stringify({ model: MODEL, max_tokens: 3000, system: system, messages: [{ role: "user", content: summary }] }),
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) throw new Error("Claude API " + res.getResponseCode() + ": " + res.getContentText());
  var out = JSON.parse(res.getContentText());
  var text = [];
  var parts = out.content || [];
  for (var i = 0; i < parts.length; i++) { if (parts[i].type === "text") text.push(parts[i].text); }
  return text.join("\n").replace(/^\s+|\s+$/g, "");
}

function sendClient_(to, subject, body) {
  if (!EMAIL_RE.test(to)) return;
  MailApp.sendEmail({ to: to, subject: subject, body: body, name: BRAND, replyTo: OWNER_EMAIL });
}

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold");
  }
  return sh;
}

function scheduleProcessing_() {
  clearTriggers_();
  ScriptApp.newTrigger("processQueue").timeBased().after(5 * 1000).create();
}

function clearTriggers_() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "processQueue") ScriptApp.deleteTrigger(triggers[i]);
  }
}

// Run this once from the editor to grant permissions and send yourself a test email.
function testSetup() {
  getSheet_();
  MailApp.sendEmail(OWNER_EMAIL, BRAND + " is connected", "Your Park Pilot sheet and email are set up.");
}
