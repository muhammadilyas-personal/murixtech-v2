/**
 * Murix Tech contact form backend (Google Apps Script, bound to a Google Sheet).
 *
 * What it does
 *  1. Receives the website form (name, email, message).
 *  2. Saves each request as a row in the "Requests" sheet (this is the admin record).
 *  3. Emails the visitor a confirmation with a PDF acknowledgement attached.
 *  4. Emails the admin a notification.
 *  5. Adds a "Murix Tech" menu: type a reply in the Reply column, select the row,
 *     choose "Send reply to selected row" -> the visitor gets the reply by email with a PDF copy.
 */

var ADMIN_EMAIL = 'murixtech12@gmail.com';
var COMPANY = 'Murix Tech';
var SHEET_NAME = 'Requests';
var TZ = 'Asia/Karachi';
var SCAN_SHEET = 'Scans';
var SCAN_HEADERS = ['Received', 'Ref', 'Name', 'Email', 'Country', 'Designation', 'File', 'Platform', 'Size', 'Items found', 'Status'];
var FREE_MAIL = /^(gmail|googlemail|yahoo|ymail|rocketmail|hotmail|outlook|live|msn|icloud|me|mac|aol|proton|protonmail|pm|gmx|mail|yandex|zoho|qq|163|126|sina|rediffmail|inbox|fastmail|hey|tutanota|tuta|mailinator|guerrillamail|tempmail|10minutemail|yopmail|trashmail|sharklasers|getnada|dispostable)\./i;
var REPORT_CSS = 'body{font-family:Arial,sans-serif;font-size:12px;color:#111}h3{font-size:18px;margin:0}h4{font-size:14px;margin:18px 0 6px;border-bottom:1px solid #ddd;padding-bottom:3px}table{width:100%;border-collapse:collapse;font-size:11px}th,td{text-align:left;padding:5px 6px;border-bottom:1px solid #ddd;vertical-align:top}th{color:#666;font-size:10px;text-transform:uppercase}.rp-head{border-bottom:4px solid #C62828;padding-bottom:8px;margin-bottom:12px}.rp-tiles div{display:inline-block;width:22%;margin-right:1%;border:1px solid #ddd;padding:8px;vertical-align:top}.rp-tiles b{display:block;font-size:20px}.rp-tiles span{font-size:10px;color:#666}.sp{border:1px solid #bbb;padding:1px 6px;font-size:10px}.sp.bad{background:#C62828;color:#fff}.sp.warn{background:#fff3e0;color:#8a5200}.rp-mut,.rp-meta{color:#666;font-size:11px}';
var HEADERS = ['Received', 'Ref', 'Name', 'Email', 'Message', 'Status', 'Reply', 'Replied'];

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sh.setColumnWidth(5, 380);
    sh.setColumnWidth(7, 380);
  }
  return sh;
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/\r/g, '').trim().slice(0, max);
}

// Stops spreadsheet formula injection from visitor text.
function sheetSafe_(v) {
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function esc_(v) {
  return String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\n/g, '<br>');
}

function reply_(ok) {
  return ContentService.createTextOutput(JSON.stringify({ ok: ok })).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  var p = (e && e.parameter) || {};
  if (p.type === 'scan') return handleScan_(p);
  if (p.type === 'export') return handleExport_(p);
  var name = clean_(p.name, 100);
  var email = clean_(p.email, 150);
  var msg = clean_(p.message, 3000);
  if (!name || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email) || !msg) return reply_(false);

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  var ref;
  try {
    var sh = getSheet_();
    ref = 'MX-' + Utilities.formatDate(new Date(), TZ, 'yyMMdd') + '-' + ('000' + sh.getLastRow()).slice(-3);
    sh.appendRow([new Date(), ref, sheetSafe_(name), sheetSafe_(email), sheetSafe_(msg), 'New', '', '']);
  } finally {
    lock.releaseLock();
  }

  try {
    var html = '<p>Dear ' + esc_(name) + ',</p>' +
      '<p>Thank you for contacting ' + COMPANY + '. We have received your request and a member of our team will respond by email.</p>' +
      '<p><b>Reference:</b> ' + ref + '</p>' +
      '<p><b>Your message</b></p><p>' + esc_(msg) + '</p>';
    var pdf = makePdf_('Request received', ref, html);
    MailApp.sendEmail({
      to: email,
      subject: COMPANY + ': we received your request (' + ref + ')',
      htmlBody: html + '<p>A PDF copy is attached for your records.</p><p>Kind regards,<br>' + COMPANY + '</p>',
      attachments: [pdf],
      name: COMPANY,
      replyTo: ADMIN_EMAIL
    });
    MailApp.sendEmail(ADMIN_EMAIL, 'New website request ' + ref,
      'Name: ' + name + '\nEmail: ' + email + '\n\n' + msg + '\n\nOpen the Requests sheet to reply.');
  } catch (err) {
    // The request is already saved; mail problems must not lose it.
  }
  return reply_(true);
}

function makePdf_(title, ref, innerHtml) {
  var date = Utilities.formatDate(new Date(), TZ, 'd MMMM yyyy');
  var html = '<html><body style="font-family:Arial,sans-serif;font-size:12px;color:#111;padding:24px">' +
    '<div style="border-bottom:4px solid #C62828;padding-bottom:8px;margin-bottom:18px">' +
    '<span style="font-size:22px;font-weight:bold">muriX Tech.</span></div>' +
    '<h2 style="margin:0 0 4px">' + esc_(title) + '</h2>' +
    '<p style="color:#666;margin:0 0 18px">' + esc_(ref) + ' &middot; ' + date + '</p>' +
    innerHtml +
    '<p style="margin-top:28px;color:#666;font-size:11px">' + COMPANY + ' &middot; ' + ADMIN_EMAIL + '</p>' +
    '</body></html>';
  return HtmlService.createHtmlOutput(html).getBlob().getAs('application/pdf').setName(ref + '.pdf');
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu(COMPANY)
    .addItem('Send reply to selected row', 'sendReply')
    .addToUi();
}

function sendReply() {
  var ui = SpreadsheetApp.getUi();
  var sh = SpreadsheetApp.getActiveSheet();
  var row = sh.getActiveRange().getRow();
  if (sh.getName() !== SHEET_NAME || row < 2) {
    ui.alert('Select a request row on the Requests sheet first.');
    return;
  }
  var v = sh.getRange(row, 1, 1, HEADERS.length).getValues()[0];
  var ref = v[1], name = v[2], email = v[3], message = v[4], replyText = String(v[6]).trim();
  if (!replyText) {
    ui.alert('Type your reply in the Reply column for this row first.');
    return;
  }
  var html = '<p>Dear ' + esc_(name) + ',</p><p>' + esc_(replyText) + '</p>' +
    '<p>Kind regards,<br>' + COMPANY + '</p>';
  var pdf = makePdf_('Reply to your request', ref,
    '<p>Dear ' + esc_(name) + ',</p><p>' + esc_(replyText) + '</p>' +
    '<hr><p style="color:#666"><b>Your original message</b><br>' + esc_(message) + '</p>');
  MailApp.sendEmail({
    to: email,
    subject: 'Re: your request to ' + COMPANY + ' (' + ref + ')',
    htmlBody: html + '<p>A PDF copy is attached.</p>',
    attachments: [pdf],
    name: COMPANY,
    replyTo: ADMIN_EMAIL
  });
  sh.getRange(row, 6).setValue('Replied');
  sh.getRange(row, 8).setValue(new Date());
  ui.alert('Reply sent to ' + email);
}


// ---- SDK Scan leads: the visitor never sees the report; it is emailed to the admin as a PDF ----
function cleanReport_(html) {
  return String(html || '').slice(0, 250000)
    .replace(/<\/?(script|iframe|object|embed|form|link|meta|style|img|a)\b[^>]*>/gi, '')
    .replace(/\son\w+\s*=\s*("[^"]*"|'[^']*')/gi, '');
}

function handleScan_(p) {
  var name = clean_(p.name, 100), email = clean_(p.email, 150), country = clean_(p.country, 60),
      role = clean_(p.designation, 100), file = clean_(p.file, 150), platform = clean_(p.platform, 20),
      size = clean_(p.size, 30), found = clean_(p.found, 6);
  var domain = email.split('@')[1] || '';
  if (name.length < 2 || !/^[^@\s]+@([a-z0-9-]+\.)+[a-z]{2,}$/i.test(email) || FREE_MAIL.test(domain) || !country || role.length < 2) {
    return reply_(false);
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  var ref;
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName(SCAN_SHEET) || ss.insertSheet(SCAN_SHEET);
    if (sh.getLastRow() === 0) {
      sh.appendRow(SCAN_HEADERS);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, SCAN_HEADERS.length).setFontWeight('bold');
    }
    ref = 'SC-' + Utilities.formatDate(new Date(), TZ, 'yyMMdd') + '-' + ('000' + sh.getLastRow()).slice(-3);
    sh.appendRow([new Date(), ref, sheetSafe_(name), sheetSafe_(email), sheetSafe_(country), sheetSafe_(role),
      sheetSafe_(file), platform, size, found, 'Report sent to admin']);
  } finally {
    lock.releaseLock();
  }
  try {
    var body = '<style>' + REPORT_CSS + '</style>' + cleanReport_(p.reportHtml);
    var pdfHtml = '<html><head><style>' + REPORT_CSS + '</style></head><body style="padding:24px">' + cleanReport_(p.reportHtml) +
      '<p class="rp-mut" style="margin-top:20px">Prepared for ' + esc_(name) + ', ' + esc_(role) + ', ' + esc_(email) + ' (' + esc_(country) + ')</p></body></html>';
    var pdf = HtmlService.createHtmlOutput(pdfHtml).getBlob().getAs('application/pdf').setName(ref + '-sdk-report.pdf');
    MailApp.sendEmail({
      to: ADMIN_EMAIL,
      subject: 'SDK scan lead ' + ref + ': ' + name + ' (' + domain + ')',
      htmlBody: '<p><b>New SDK scan</b></p><p>Name: ' + esc_(name) + '<br>Email: ' + esc_(email) + '<br>Country: ' + esc_(country) +
        '<br>Designation: ' + esc_(role) + '<br>File: ' + esc_(file) + ' (' + esc_(size) + ', ' + esc_(platform) + ')</p>' +
        '<p>The full report is attached as a PDF. Reply to this email to answer the visitor.</p><hr>' + body,
      attachments: [pdf],
      name: COMPANY,
      replyTo: email
    });
  } catch (err) {
    // Lead is already saved in the Scans sheet.
  }
  return reply_(true);
}


// ---- Visitor downloaded the PDF: log it and tell the admin to verify the payment ----
function handleExport_(p) {
  var f = ['name', 'email', 'country', 'designation', 'company', 'website', 'city', 'reference', 'file'];
  var v = {};
  f.forEach(function (k) { v[k] = clean_(p[k], 150); });
  var domain = v.email.split('@')[1] || '';
  if (v.name.length < 2 || !/^[^@\s]+@([a-z0-9-]+\.)+[a-z]{2,}$/i.test(v.email) || FREE_MAIL.test(domain) || v.company.length < 2 || v.reference.length < 4) {
    return reply_(false);
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName('Exports') || ss.insertSheet('Exports');
    if (sh.getLastRow() === 0) {
      sh.appendRow(['Received', 'Name', 'Email', 'Designation', 'Company', 'Website', 'City', 'Country', 'File', 'Payment reference', 'Payment checked']);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, 11).setFontWeight('bold');
    }
    sh.appendRow([new Date(), sheetSafe_(v.name), sheetSafe_(v.email), sheetSafe_(v.designation), sheetSafe_(v.company),
      sheetSafe_(v.website), sheetSafe_(v.city), sheetSafe_(v.country), sheetSafe_(v.file), sheetSafe_(v.reference), '']);
  } finally {
    lock.releaseLock();
  }
  try {
    MailApp.sendEmail({
      to: ADMIN_EMAIL,
      subject: 'Report downloaded: verify payment (' + v.company + ')',
      htmlBody: '<p><b>A visitor exported the full PDF report.</b> Please check the payment in your bank account.</p>' +
        '<p>Name: ' + esc_(v.name) + '<br>Designation: ' + esc_(v.designation) + '<br>Email: ' + esc_(v.email) +
        '<br>Company: ' + esc_(v.company) + '<br>Website: ' + esc_(v.website) + '<br>City: ' + esc_(v.city) + ', ' + esc_(v.country) +
        '<br>File scanned: ' + esc_(v.file) + '<br><b>Payment reference: ' + esc_(v.reference) + '</b></p>',
      name: COMPANY,
      replyTo: v.email
    });
  } catch (err) {}
  return reply_(true);
}
