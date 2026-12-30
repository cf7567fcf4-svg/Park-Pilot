// Park Pilot script. Paste all of this into Apps Script, replacing everything there.
// Settings you can change are in this first block.

var BRAND = "Park Pilot";
var OWNER_EMAIL = "TheParkPilot@gmail.com";
var VOICE_NUMBER = ""; // Your Google Voice number, for example "+13135551234"
var SITE_URL = "https://cf7567fcf4-svg.github.io/Park-Pilot/";
var MODEL = "claude-sonnet-5-5";
var SESSION_DAYS = 30;

var SHEET_NAME = "Submissions";
var MEMBERS_SHEET = "Members";
var INTEREST_SHEET = "Interest list";
var HEADERS = ["Received", "Status", "Name", "Email", "Phone", "Best contact", "Marketing OK",
  "Budget feel", "Earliest arrival", "Latest departure", "Ideal nights", "Adults", "Children", "Ages",
  "Full answers", "Plan sent to client", "Member email"];
var COL = { status: 2, name: 3, email: 4, summary: 15, plan: 16 };
var EMAIL_RE = /^\S+@\S+\.\S+$/;

// ---------- Web requests from the site ----------

function doPost(e) {
  var data = {};
  try { data = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: "bad_request" }); }
  try {
    if (data.type === "interest") return json_(handleInterest_(data));
    if (data.type === "contact") { handleContact_(data); return json_({ ok: true }); }
    if (data.type === "sendCode") return json_(sendCode_(data.email));
    if (data.type === "verify") return json_(verifyCode_(data.email, data.code));
    if (data.type === "session") return json_(checkSession_(data.token));
    if (data.type === "logout") { endSession_(data.token); return json_({ ok: true }); }
    return json_(handlePlanner_(data));
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: "server" });
  }
}

function doGet() {
  return json_({ ok: true, service: BRAND });
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function clean_(email) {
  return String(email || "").trim().toLowerCase();
}

// ---------- Login with a 6-digit email code ----------

function sendCode_(email) {
  email = clean_(email);
  if (!EMAIL_RE.test(email)) return { ok: false, error: "email" };
  var cache = CacheService.getScriptCache();
  var sent = Number(cache.get("sent_" + email) || 0);
  if (sent >= 5) return { ok: false, error: "too_many" };
  if (!isMember_(email, true)) return { ok: false, error: "not_member" };
  var code = String(Math.floor(100000 + Math.random() * 900000));
  cache.put("code_" + email, code, 600);
  cache.put("tries_" + email, "0", 600);
  cache.put("sent_" + email, String(sent + 1), 3600);
  MailApp.sendEmail({
    to: email,
    subject: "Your " + BRAND + " login code: " + code,
    body: "Your " + BRAND + " login code is " + code + ".\n\nIt works for 10 minutes. If you didn't ask for it, you can ignore this email.\n\n" + BRAND,
    name: BRAND,
    replyTo: OWNER_EMAIL
  });
  return { ok: true };
}

function verifyCode_(email, code) {
  email = clean_(email);
  var cache = CacheService.getScriptCache();
  var tries = Number(cache.get("tries_" + email) || 0);
  if (tries >= 5) return { ok: false, error: "too_many" };
  var expected = cache.get("code_" + email);
  if (!expected || String(code || "").trim() !== expected) {
    cache.put("tries_" + email, String(tries + 1), 600);
    return { ok: false, error: expected ? "wrong_code" : "expired" };
  }
  cache.remove("code_" + email);
  var token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, "");
  var props = PropertiesService.getScriptProperties();
  props.setProperty("sess_" + token, JSON.stringify({ email: email, exp: Date.now() + SESSION_DAYS * 86400000 }));
  cleanSessions_();
  return { ok: true, token: token, email: email };
}

function sessionEmail_(token) {
  if (!token || !/^[\w-]{20,}$/.test(token)) return "";
  var raw = PropertiesService.getScriptProperties().getProperty("sess_" + token);
  if (!raw) return "";
  var s = JSON.parse(raw);
  if (s.exp < Date.now()) { endSession_(token); return ""; }
  return s.email;
}

function checkSession_(token) {
  var email = sessionEmail_(token);
  if (!email) return { ok: false, error: "login" };
  if (!isMember_(email, false)) return { ok: false, error: "not_member" };
  return { ok: true, email: email, voice: VOICE_NUMBER };
}

function endSession_(token) {
  if (token) PropertiesService.getScriptProperties().deleteProperty("sess_" + token);
}

function cleanSessions_() {
  var props = PropertiesService.getScriptProperties();
  var all = props.getProperties();
  for (var k in all) {
    if (k.indexOf("sess_") !== 0) continue;
    try { if (JSON.parse(all[k]).exp < Date.now()) props.deleteProperty(k); } catch (err) { props.deleteProperty(k); }
  }
}

// ---------- Membership: Members tab first, then Stripe ----------

function isMember_(email, fresh) {
  var cache = CacheService.getScriptCache();
  var cached = cache.get("member_" + email);
  if (cached && !fresh) return cached === "yes";
  var result = inMembersSheet_(email) || hasStripeSubscription_(email);
  cache.put("member_" + email, result ? "yes" : "no", 3600);
  return result;
}

// Add an email to the Members tab (column A) to give someone access without Stripe, like yourself or a tester.
function inMembersSheet_(email) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(MEMBERS_SHEET);
  if (!sh || sh.getLastRow() < 2) return false;
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
  for (var i = 0; i < rows.length; i++) {
    var status = String(rows[i][1] || "Active").toLowerCase();
    if (clean_(rows[i][0]) === email && status !== "inactive") return true;
  }
  return false;
}

function hasStripeSubscription_(email) {
  var key = PropertiesService.getScriptProperties().getProperty("STRIPE_SECRET_KEY");
  if (!key) return false;
  var opts = { headers: { Authorization: "Bearer " + key }, muteHttpExceptions: true };
  var res = UrlFetchApp.fetch("https://api.stripe.com/v1/customers?limit=10&email=" + encodeURIComponent(email), opts);
  if (res.getResponseCode() !== 200) { console.error("Stripe " + res.getContentText()); return false; }
  var customers = JSON.parse(res.getContentText()).data || [];
  for (var i = 0; i < customers.length; i++) {
    var subs = UrlFetchApp.fetch("https://api.stripe.com/v1/subscriptions?status=all&limit=20&customer=" + customers[i].id, opts);
    if (subs.getResponseCode() !== 200) continue;
    var list = JSON.parse(subs.getContentText()).data || [];
    for (var j = 0; j < list.length; j++) {
      if (list[j].status === "active" || list[j].status === "trialing") return true;
    }
  }
  return false;
}

// ---------- Trip Planner (members only) ----------

function handlePlanner_(data) {
  var member = sessionEmail_(data.token);
  if (!member || !isMember_(member, false)) return { ok: false, error: "login" };
  var a = data.answers || {};
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    getSheet_().appendRow([new Date(), "Queued", a.name || "", String(a.email || "").trim(), a.phone || "", a.contact || "",
      a.optIn ? "Yes" : "No", a.budget || "", a.start || "", a.end || "", a.ideal || "",
      a.adults || "", a.kids || "", a.ages || "", data.summary || "", "", member].map(cell_));
    scheduleProcessing_();
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

// Runs a few seconds after each submission so the member isn't kept waiting.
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
        sendClient_(email, "We have your " + BRAND + " Trip Planner answers",
          "Hi " + first + ",\n\nThanks for filling out the Trip Planner. Your Pilot is building three versions of your " +
          "Walt Disney World trip (budget, moderate and best vacation ever) and will email them to you soon.\n\n" +
          "Have a question in the meantime? Text your Pilot from the members area, or reply to this email.\n\n" + BRAND);
      }
      MailApp.sendEmail({
        to: OWNER_EMAIL,
        subject: "New " + BRAND + " Trip Planner answers: " + name,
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
    "From the member's Trip Planner answers, write three versions of their trip: Budget, Moderate and Best vacation ever.",
    "Use the daily crowd levels provided to pick the best dates inside their window; prefer lower-crowd days for park days.",
    "Match their answers closely: party, ages, length range, day pattern, flights, hotel location and tier, beds, amenities, parks, park and rest days, Park Hopper, Lightning Lane, ride intensity, pace, midday break, favorite characters, must-dos, dining style and budget, dietary needs, transport and extras.",
    "For each version give: dates and number of nights, a named Disney World resort and why it fits, a short day-by-day plan with the parks, rides, character meets and food for each day, and an estimated total for the whole party.",
    "Start with a 3-line comparison of the three versions. End with a short list of things to confirm before booking.",
    "All prices are estimates: say 'about' and never present a price as a quote. Do not invent exact prices you are unsure of; give rounded ranges.",
    "Write as a friendly plain-text email addressed to the member by first name. No markdown: no #, *, or tables. Use short headings in capitals and simple dashes for lists. Keep it under 900 words.",
    "Sign off as 'Your Pilot at " + BRAND + "' and say they can text their Pilot from the members area with any questions."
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

// ---------- Contact form (public) ----------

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
  sh.appendRow([new Date(), d.name || "", email, d.phone || "", d.topic || "", d.message || ""].map(cell_));
  var msg = {
    to: OWNER_EMAIL,
    subject: BRAND + " message from " + (d.name || "a visitor") + ": " + (d.topic || "General"),
    body: "From: " + (d.name || "") + "\nEmail: " + email + "\nPhone: " + (d.phone || "") +
      "\nTopic: " + (d.topic || "") + "\n\n" + (d.message || "") + "\n\nReply to this email to answer them directly."
  };
  if (EMAIL_RE.test(email)) msg.replyTo = email;
  MailApp.sendEmail(msg);
}

// ---------- Coming soon sign-ups (public) ----------
// Each sign-up is saved on the "Interest list" tab, gets the thank-you email below, and sends you a notice.
// Column E shows "Sent", or "Waiting" if Gmail's daily limit was reached. Waiting ones go out after the next sign-up,
// or run sendWaitingThanks from the editor.

var INTEREST_HEADERS = ["Received", "First name", "Email", "When they're going", "Thank-you email"];

function handleInterest_(d) {
  if (d.website) return { ok: true, interest: true, emailed: false }; // hidden field that only spam bots fill in
  var email = clean_(d.email);
  if (!/^[^\s@<>,;"]+@[^\s@<>,;"]+\.[^\s@<>,;"]+$/.test(email) || email.length > 200) return { ok: false, error: "email" };
  var name = firstName_(d.name);
  var when = String(d.when || "Not sure yet").slice(0, 60);
  var emailed = false;
  var total = 0;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = getInterestSheet_();
    var last = sh.getLastRow();
    if (last > 1) {
      var emails = sh.getRange(2, 3, last - 1, 1).getValues();
      for (var i = 0; i < emails.length; i++) {
        if (clean_(emails[i][0]) === email) return { ok: true, interest: true, already: true };
      }
    }
    sh.appendRow([new Date(), name, email, when, "Waiting"].map(cell_));
    SpreadsheetApp.flush();
    total = sh.getLastRow() - 1;
    sendWaitingThanks();
    emailed = sh.getRange(total + 1, 5).getValue() === "Sent";
  } finally {
    lock.releaseLock();
  }
  try {
    // Keep the last 20 emails of the day for thank-yous and login codes. The sheet always has everyone.
    if (MailApp.getRemainingDailyQuota() > 20) {
      MailApp.sendEmail({
        to: OWNER_EMAIL,
        subject: "New Park Pilot sign-up: " + (name || email),
        body: "Name: " + (name || "not given") + "\nEmail: " + email + "\nGoing: " + when +
          "\n\nThat makes " + total + " on your interest list.\n\nReply to this email to write to them directly.",
        replyTo: email
      });
    }
  } catch (err) { console.error(err); }
  return { ok: true, interest: true, emailed: emailed };
}

function sendWaitingThanks() {
  var sh = getInterestSheet_();
  if (sh.getLastRow() < 2) return;
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues();
  for (var i = rows.length - 1; i >= 0; i--) {
    if (rows[i][4] !== "Waiting") continue;
    if (MailApp.getRemainingDailyQuota() < 1) return;
    try {
      sendThanks_(String(rows[i][2]), String(rows[i][1]));
      sh.getRange(i + 2, 5).setValue("Sent");
    } catch (err) { console.error(err); }
  }
}

function sendThanks_(to, name) {
  MailApp.sendEmail({
    to: to,
    subject: "You're on the list for The Park Pilot",
    body: thanksText_(name),
    htmlBody: thanksHtml_(name),
    name: "The Park Pilot",
    replyTo: OWNER_EMAIL
  });
}

// The words of the thank-you email. Change them here and both the plain and designed versions update.
function thanksWords_(name) {
  return {
    title: "You're on the list",
    paragraphs: [
      "Hi " + (name || "there") + ",",
      "Thanks for signing up for The Park Pilot. We're coming soon, and we'll email you the day we open.",
      "Here's what is landing soon: You tell us how your crew likes to vacation, and we send back three versions of your Walt Disney World trip: budget, moderate and best vacation ever. Then you have a real person to text with questions, before you go and while you're in the park.",
      "Already have dates in mind? Reply to this email and tell us when you're going and who's coming along. We'd love to hear about it."
    ],
    signoff: "See you at rope drop,",
    from: "Your Pilot at The Park Pilot",
    fine: "You're getting this because you signed up at The Park Pilot. If that wasn't you, or you'd like to come off the list, reply and say so. " +
      "The Park Pilot is an independent trip planning service and is not affiliated with Disney."
  };
}

function thanksText_(name) {
  var w = thanksWords_(name);
  return w.paragraphs.join("\n\n") + "\n\n" + w.signoff + "\n" + w.from + "\n\n---\n" + w.fine;
}

function thanksHtml_(name) {
  var w = thanksWords_(name);
  var font = "font-family:Jost,'Avenir Next',Avenir,'Century Gothic',Helvetica,Arial,sans-serif;";
  var p = "";
  for (var i = 0; i < w.paragraphs.length; i++) {
    p += '<p style="margin:0 0 18px;' + font + 'font-size:18px;line-height:1.5;color:#0f1a56">' + html_(w.paragraphs[i]) + "</p>";
  }
  return '<!DOCTYPE html><html><head><meta name="viewport" content="width=device-width, initial-scale=1"></head><body style="margin:0;padding:0;background:#e9efff">' +
    '<div style="display:none;max-height:0;overflow:hidden">We\'re coming soon, and you\'ll hear from us the day we open.</div>' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#e9efff"><tr><td align="center" style="padding:24px 12px">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:600px;background:#ffffff">' +
    '<tr><td style="background:#2448d8;padding:24px 28px 26px"><table role="presentation" cellpadding="0" cellspacing="0" style="margin:0 0 16px"><tr>' +
    '<td style="padding-right:12px"><img src="' + SITE_URL + 'logo-email.png" width="60" height="60" alt="" style="display:block;border:0"></td>' +
    '<td style="' + font + 'font-size:22px;font-weight:600;color:#ffffff">The Park Pilot</td></tr></table>' +
    '<h1 style="margin:0;' + font + 'font-size:40px;line-height:1.05;font-weight:600;color:#ffffff">' + html_(w.title) + "</h1></td></tr>" +
    '<tr><td style="background:#2448d8;font-size:0;line-height:0"><img src="' + SITE_URL + 'skyline.png" width="600" alt="" style="display:block;width:100%;height:auto;border:0"></td></tr>' +
    '<tr><td style="padding:30px 28px 12px">' + p +
    '<p style="margin:0 0 18px;' + font + 'font-size:18px;line-height:1.5;color:#0f1a56">' + html_(w.signoff) + "<br><strong>" + html_(w.from) + "</strong></p></td></tr>" +
    '<tr><td style="background:#0f1a56;padding:20px 28px"><p style="margin:0;' + font + 'font-size:14px;line-height:1.5;color:#dbe4ff">' + html_(w.fine) + "</p></td></tr>" +
    "</table></td></tr></table></body></html>";
}

function getInterestSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(INTEREST_SHEET);
  if (!sh) sh = ss.insertSheet(INTEREST_SHEET);
  if (sh.getLastRow() === 0) {
    sh.appendRow(INTEREST_HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, INTEREST_HEADERS.length).setFontWeight("bold");
  }
  return sh;
}

// Letters only, so nobody can use the name box to put a link or message in our emails.
function firstName_(s) {
  var word = String(s || "").trim().split(/\s+/)[0] || "";
  if (/[.:\/@\d]/.test(word)) return "";
  return word.replace(/[<>&"=+]/g, "").slice(0, 30);
}

function html_(s) {
  return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

// ---------- Helpers ----------

// Text that starts with = + - or @ would be read as a formula by Google Sheets, so mark it as plain text.
function cell_(x) {
  return typeof x === "string" && /^[=+\-@]/.test(x) ? "'" + x : x;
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

// Run this once from the editor: it creates the tabs, adds you as a member and emails you the thank-you your sign-ups will get.
function testSetup() {
  getSheet_();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var m = ss.getSheetByName(MEMBERS_SHEET);
  if (!m) {
    m = ss.insertSheet(MEMBERS_SHEET);
    m.appendRow(["Email", "Status (Active or Inactive)", "Notes"]);
    m.setFrozenRows(1);
    m.getRange(1, 1, 1, 3).setFontWeight("bold");
    m.appendRow([OWNER_EMAIL, "Active", "Owner"]);
  }
  getInterestSheet_();
  sendThanks_(OWNER_EMAIL, "Pilot");
}
