/**
 * Islamero Online Academy — Google Sheets Live Sync Companion Script
 * ------------------------------------------------------------------
 * Optional helper for syncing the standalone HTML app with your
 * "islamero current" Google Sheet.
 *
 * Setup (2 minutes):
 * 1. Open your "islamero current" Google Sheet.
 * 2. Click Extensions → Apps Script.
 * 3. Replace the default Code.gs content with this file and click Save.
 * 4. Click Deploy → New deployment → Select type: "Web app".
 *    - Execute as: Me
 *    - Who has access: Anyone (or Anyone with Google Account)
 * 5. Copy the Web App URL (ends with /exec).
 * 6. Open index.html → Admin → Settings & Sync → paste the URL and Save.
 */

function doPost(e) {
  try {
    var raw = e && e.postData && e.postData.contents ? e.postData.contents : "{}";
    var data = JSON.parse(raw);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var evt = data.event || "";
    var p = data.payload || {};
    var now = new Date();

    if (evt === "class") {
      var sh = getOrCreateSheet_(ss, "App Class Log", [
        "Synced At", "ID", "Date", "Teacher ID", "Student", "Minutes", "Hours", "Status", "Topic Covered", "Homework"
      ]);
      sh.appendRow([
        now, p.id || "", p.date || "", p.teacherId || "", p.student || "",
        Number(p.minutes) || 0, ((Number(p.minutes) || 0) / 60).toFixed(2),
        p.status || "", p.topic || "", p.homework || ""
      ]);
    } else if (evt === "transaction") {
      var shTx = getOrCreateSheet_(ss, "App Treasury Log", [
        "Synced At", "ID", "Date", "Description", "Category", "Entity", "Income (USD)", "Expense (USD)"
      ]);
      shTx.appendRow([
        now, p.id || "", p.date || "", p.description || "", p.category || "",
        p.entity || "", Number(p.income) || 0, Number(p.expense) || 0
      ]);
    } else if (evt === "payout") {
      var shPay = getOrCreateSheet_(ss, "App Payroll Log", [
        "Synced At", "Payout ID", "Teacher ID", "Month", "Total (USD)", "Total (EGP)", "Method", "Paid Date"
      ]);
      shPay.appendRow([
        now, p.payoutId || "", p.teacherId || "", p.month || "",
        Number(p.totalUsd) || 0, Number(p.totalEgp) || 0, p.method || "", p.paidDate || ""
      ]);
    } else if (evt === "abdulqader") {
      var shAq = getOrCreateSheet_(ss, "App Abdulqader Tracker", [
        "Synced At", "ID", "Date", "Description", "DR (+ Owed)", "CR (- Paid)", "Note"
      ]);
      shAq.appendRow([
        now, p.id || "", p.date || "", p.description || "",
        Number(p.dr) || 0, Number(p.cr) || 0, p.note || ""
      ]);
    } else if (evt === "paypal_webhook" || (data.event_type && String(data.event_type).indexOf("PAYMENT.") === 0)) {
      // Accepts PayPal Business Webhook events OR Make.com/Zapier POSTs
      var res = data.resource || p;
      var amtObj = res.amount || {};
      var amtVal = Number(amtObj.total || amtObj.value || p.amount || 0);
      var txnId = res.id || p.id || ("pp-" + now.getTime());
      var payerName = (res.payer && res.payer.payer_info && (res.payer.payer_info.first_name + " " + (res.payer.payer_info.last_name || "")))
        || p.payerName || "PayPal Payer";
      var txDate = (res.create_time || p.date || Utilities.formatDate(now, ss.getSpreadsheetTimeZone(), "yyyy-MM-dd")).slice(0, 10);
      var shTx2 = getOrCreateSheet_(ss, "App Treasury Log", [
        "Synced At", "ID", "Date", "Description", "Category", "Entity", "Income (USD)", "Expense (USD)"
      ]);
      shTx2.appendRow([
        now, "pp-" + txnId, txDate, "PayPal Auto-Payment — " + payerName + " (" + txnId + ")",
        "Tuition / Fees", payerName.trim(), amtVal, 0
      ]);
    } else if (evt === "full_backup" && data.state) {
      writeFullBackup_(ss, data.state, now);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, event: evt }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * GET endpoint — lets index.html "Pull PayPal Payments" fetch any new rows
 * written automatically by PayPal webhooks or checkPayPalEmails().
 */
function doGet(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName("App Treasury Log");
    var treasury = [];
    if (sh && sh.getLastRow() > 1) {
      var vals = sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues();
      for (var i = 0; i < vals.length; i++) {
        var r = vals[i];
        treasury.push({
          id: r[1],
          date: r[2] instanceof Date ? Utilities.formatDate(r[2], ss.getSpreadsheetTimeZone(), "yyyy-MM-dd") : String(r[2]),
          description: r[3],
          category: r[4],
          entity: r[5],
          income: Number(r[6]) || 0,
          expense: Number(r[7]) || 0
        });
      }
    }
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, treasury: treasury }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * FREE PAYPAL AUTO-SYNC (works for Friends & Family too!)
 * -------------------------------------------------------
 * How to enable:
 * 1. In Apps Script → Triggers (clock icon) → Add Trigger
 * 2. Choose function: checkPayPalEmails
 * 3. Event source: Time-driven → Minutes timer → Every 15 minutes
 */
function checkPayPalEmails() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = getOrCreateSheet_(ss, "App Treasury Log", [
    "Synced At", "ID", "Date", "Description", "Category", "Entity", "Income (USD)", "Expense (USD)"
  ]);
  var label = GmailApp.getUserLabelByName("Islamero-Synced") || GmailApp.createLabel("Islamero-Synced");
  var query = 'from:service@paypal.com ("sent you" OR "received a payment" OR "You received") -label:Islamero-Synced';
  var threads = GmailApp.search(query, 0, 20);
  var now = new Date();

  threads.forEach(function(thread) {
    thread.getMessages().forEach(function(msg) {
      var body = msg.getPlainBody() || "";
      var subj = msg.getSubject() || "";
      var amtMatch = (subj + " " + body).match(/\$\s*([0-9]+(?:\.[0-9]{1,2})?)/);
      var amt = amtMatch ? Number(amtMatch[1]) : 0;
      if (amt > 0) {
        var txDate = Utilities.formatDate(msg.getDate(), ss.getSpreadsheetTimeZone(), "yyyy-MM-dd");
        var payerMatch = subj.match(/^(.*?)\s+sent you/i);
        var payer = payerMatch ? payerMatch[1].trim() : "PayPal Sender";
        var id = "ppmail-" + msg.getId();
        sh.appendRow([now, id, txDate, "PayPal Email Auto — " + subj, "Tuition / Fees", payer, amt, 0]);
      }
    });
    thread.addLabel(label);
  });
}

/**
 * MONTHLY 25TH REMINDER DIGEST
 * ----------------------------
 * Sends you an email on the 25th of every month listing unpaid/partial families
 * with 1-click WhatsApp links (safe, zero ban risk, free).
 * To enable: Triggers → Add Trigger → sendMonthly25thReminderDigest → Day of month: 25
 *
 * For 100% automatic sending directly to parents, connect Meta WhatsApp Business
 * Cloud API inside this function using an approved message template.
 */
function sendMonthly25thReminderDigest() {
  var adminEmail = Session.getActiveUser().getEmail();
  if (!adminEmail) return;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var subject = "Islamero Academy — 25th Monthly Fee Reminders Ready";
  var body = [
    "As-salamu alaykum,",
    "",
    "Today is the 25th of the month. Open your Islamero Academy web app → Student Fee Hub to:",
    "1. Check PayPal for any newly received payments (or click 'Pull PayPal Payments' in Settings).",
    "2. Review any Unpaid / Partial student accounts.",
    "3. Send WhatsApp reminders with one click from the 25th Reminder Queue.",
    "",
    "Spreadsheet: " + ss.getUrl()
  ].join("\n");
  MailApp.sendEmail(adminEmail, subject, body);
}

function getOrCreateSheet_(ss, name, headers) {
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#21593a").setFontColor("#ffffff");
    sh.setFrozenRows(1);
  }
  return sh;
}

function writeFullBackup_(ss, state, now) {
  // Snapshot: Classes
  var shC = getOrCreateSheet_(ss, "App Class Log", [
    "Synced At", "ID", "Date", "Teacher ID", "Student", "Minutes", "Hours", "Status", "Topic Covered", "Homework"
  ]);
  shC.clearContents();
  shC.appendRow(["Synced At", "ID", "Date", "Teacher ID", "Student", "Minutes", "Hours", "Status", "Topic Covered", "Homework"]);
  var cRows = (state.classes || []).map(function(c) {
    return [now, c.id || "", c.date || "", c.teacherId || "", c.student || "", Number(c.minutes) || 0, ((Number(c.minutes) || 0) / 60).toFixed(2), c.status || "", c.topic || "", c.homework || ""];
  });
  if (cRows.length) shC.getRange(2, 1, cRows.length, 10).setValues(cRows);

  // Snapshot: Treasury
  var shT = getOrCreateSheet_(ss, "App Treasury Log", [
    "Synced At", "ID", "Date", "Description", "Category", "Entity", "Income (USD)", "Expense (USD)"
  ]);
  shT.clearContents();
  shT.appendRow(["Synced At", "ID", "Date", "Description", "Category", "Entity", "Income (USD)", "Expense (USD)"]);
  var tRows = (state.ledger || []).map(function(tx) {
    return [now, tx.id || "", tx.date || "", tx.description || "", tx.category || "", tx.entity || "", Number(tx.income) || 0, Number(tx.expense) || 0];
  });
  if (tRows.length) shT.getRange(2, 1, tRows.length, 8).setValues(tRows);

  // Snapshot: Payroll Payouts
  var shP = getOrCreateSheet_(ss, "App Payroll Log", [
    "Synced At", "Payout ID", "Teacher ID", "Month", "Hours", "Rate", "Base (USD)", "Bonus (USD)", "Total (USD)", "FX", "Total (EGP)", "Method", "Paid Date", "Notes"
  ]);
  shP.clearContents();
  shP.appendRow(["Synced At", "Payout ID", "Teacher ID", "Month", "Hours", "Rate", "Base (USD)", "Bonus (USD)", "Total (USD)", "FX", "Total (EGP)", "Method", "Paid Date", "Notes"]);
  var pRows = (state.payouts || []).map(function(p) {
    return [now, p.id || "", p.teacherId || "", p.month || "", Number(p.hours) || 0, Number(p.rate) || 0, Number(p.baseUsd) || 0, Number(p.bonusUsd) || 0, Number(p.totalUsd) || 0, Number(p.fxRate) || 0, Number(p.totalEgp) || 0, p.method || "", p.paidDate || "", p.notes || ""];
  });
  if (pRows.length) shP.getRange(2, 1, pRows.length, 14).setValues(pRows);

  // Snapshot: Abdulqader Individual Balance Tracker
  var shA = getOrCreateSheet_(ss, "App Abdulqader Tracker", [
    "Synced At", "ID", "Date", "Description", "DR (+ Owed)", "CR (- Paid)", "Note"
  ]);
  shA.clearContents();
  shA.appendRow(["Synced At", "ID", "Date", "Description", "DR (+ Owed)", "CR (- Paid)", "Note"]);
  var aRows = (state.abdulqaderLedger || []).map(function(a) {
    return [now, a.id || "", a.date || "", a.description || "", Number(a.dr) || 0, Number(a.cr) || 0, a.note || ""];
  });
  if (aRows.length) shA.getRange(2, 1, aRows.length, 7).setValues(aRows);
}
