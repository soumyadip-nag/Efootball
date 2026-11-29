/**
 * Fight Club — Google Form registration with UPI QR payment.
 *
 * What it does
 *  1. setup() builds the registration Google Form (rules, a UPI QR code with ₹50 preset,
 *     player fields, UTR field), links it to THIS Google Sheet, and installs the triggers.
 *     The script must be attached to the Sheet (Extensions → Apps Script) so the
 *     "Fight Club" menu can appear — Google doesn't allow menus from standalone scripts.
 *  2. Each form submission lands in the Sheet with Status = "Pending" (duplicates are flagged).
 *  3. An organiser checks the UTR in the UPI app and sets Status to "Verified".
 *     Only then is a place assigned and the confirmation email sent (lobby, match time,
 *     tournament structure). An entry counts ONLY when it is Verified.
 *  4. When the 8th player is verified, the form closes and every player gets the
 *     all-teams email (Bcc, names + eFootball IDs only).
 *
 * Run this from the organisers' Google account (fc.Fight.Club.eFootball@gmail.com),
 * because emails are sent from the account that runs the script.
 * See apps-script/README.md for step-by-step setup.
 */

// ===================== CONFIG — edit before running setup() =====================
const CONFIG = {
  UPI_ID: 'soumyadipnag56@okaxis',  // UPI ID that receives the entry fee
  PAYEE_NAME: 'Fight Club',          // sent in the QR; most UPI apps show the bank-registered name instead
  PAYEE_LABEL: 'the Fight Club admin', // how the form refers to the person receiving payments (no personal names)
  ENTRY_FEE: 50,                     // rupees
  MAX_PLAYERS: 8,
  ORGANISER_PHONE: '+91 78905 37644',
  CONTACT_EMAIL: 'fc.Fight.Club.eFootball@gmail.com',
  WEBSITE_URL: '',                   // e.g. https://fightclub.example — optional, used in emails
  TIMEZONE: 'Asia/Kolkata',
};
// ================================================================================

const STATUS = {
  PENDING: 'Pending',
  VERIFIED: 'Verified',
  REJECTED: 'Rejected',
  DUPLICATE: 'Duplicate - check',
  FULL: 'Full - refund needed',
};

// Columns the script adds to the right of the form's own response columns
const EXTRA_COLS = ['Status', 'Place', 'Lobby', 'Match time', 'Email sent', 'Notes'];

// Form question titles (also used to find columns in the Sheet — don't rename one without the other)
const Q = {
  NAME: 'Full name',
  EMAIL: 'Email address',
  PHONE: 'Phone number (WhatsApp)',
  EFID: 'eFootball ID',
  UTR: 'UPI transaction ID (UTR / reference number)',
  PAID_FROM: 'Name or UPI ID you paid from',
  AGREE: 'Rules agreement',
};

// The fixed 8-player lobby schedule (IST)
const SCHEDULE = [
  ['3:40 PM', 'Check-in opens'],
  ['3:55 PM', 'Final check-in cut-off (not checked in = forfeit, no refund)'],
  ['4:00 – 4:20 PM', 'Lobby 1 matches: Place 1 vs Place 2, Place 3 vs Place 4'],
  ['4:20 – 4:40 PM', 'Lobby 1 final'],
  ['4:40 – 5:00 PM', 'Lobby 2 matches: Place 5 vs Place 6, Place 7 vs Place 8'],
  ['5:00 – 5:20 PM', 'Lobby 2 final'],
  ['5:20 – 5:40 PM', 'Grand final'],
];

// ------------------------------------------------------------------ setup

/** Run once (from the Sheet's Fight Club menu, or the editor). Creates the form, links it to this Sheet, installs triggers. */
function setup() {
  if (CONFIG.UPI_ID.indexOf('REPLACE_ME') === 0) {
    throw new Error('Set CONFIG.UPI_ID at the top of the script before running setup().');
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('This script must be attached to a Google Sheet (open the Sheet → Extensions → Apps Script).');
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('FORM_ID')) {
    showSetupResult_('Setup already ran.', FormApp.openById(props.getProperty('FORM_ID')), ss);
    return;
  }

  const form = FormApp.create('Fight Club — Saturday eFootball Tournament Registration');
  form.setDescription(formDescription_());
  form.setCollectEmail(false);          // we ask for email as a normal question (no Google sign-in needed)
  form.setAllowResponseEdits(false);
  form.setLimitOneResponsePerUser(false);
  form.setConfirmationMessage(
    'Thanks! Your details and payment reference have been received.\n\n' +
    'Your entry is NOT confirmed yet. An organiser will check your payment, and you will get a ' +
    'confirmation email with your lobby and match time once it is verified.\n\n' +
    'If your payment cannot be found, we will contact you. Questions: ' + CONFIG.CONTACT_EMAIL);

  // Step 1 — payment
  form.addSectionHeaderItem()
    .setTitle('Step 1 — Pay ₹' + CONFIG.ENTRY_FEE + ' by UPI')
    .setHelpText(step1Help_());
  try {
    form.addImageItem()
      .setTitle('Scan to pay ₹' + CONFIG.ENTRY_FEE)
      .setImage(qrBlob_())
      .setAlignment(FormApp.Alignment.CENTER)
      .setWidth(300);
  } catch (err) {
    Logger.log('Could not add QR image (' + err + '). Add it manually: Form → Add image → upload a QR for ' + upiLink_());
  }

  // Step 2 — player details
  form.addPageBreakItem().setTitle('Step 2 — Your details');
  form.addTextItem().setTitle(Q.NAME).setRequired(true);
  form.addTextItem().setTitle(Q.EMAIL).setRequired(true)
    .setHelpText('Your confirmation and fixture will be sent here.')
    .setValidation(FormApp.createTextValidation().requireTextIsEmail().build());
  form.addTextItem().setTitle(Q.PHONE).setRequired(true)
    .setHelpText('10-digit Indian mobile number.')
    .setValidation(FormApp.createTextValidation()
      .requireTextMatchesPattern('^(\\+91[\\- ]?)?[6-9][0-9]{9}$')
      .setHelpText('Enter a valid 10-digit Indian mobile number.').build());
  form.addTextItem().setTitle(Q.EFID).setRequired(true)
    .setHelpText('The eFootball account you will play with. It must match in-game.');

  // Step 3 — payment proof + rules
  form.addPageBreakItem().setTitle('Step 3 — Payment details & rules');
  form.addTextItem().setTitle(Q.UTR).setRequired(true)
    .setHelpText('12-digit number shown in your UPI app after paying (called UTR, UPI Ref No. or Transaction ID).')
    .setValidation(FormApp.createTextValidation()
      .requireTextMatchesPattern('^[0-9]{12}$')
      .setHelpText('The UTR is exactly 12 digits.').build());
  form.addTextItem().setTitle(Q.PAID_FROM).setRequired(true)
    .setHelpText('So we can match your payment, e.g. "Rahul Das" or "rahul@okaxis".');
  form.addCheckboxItem().setTitle(Q.AGREE).setRequired(true)
    .setChoiceValues(['I have read and agree to the tournament rules, including: max team strength 3250, ' +
      'no 0 GP tricks, check-in by 3:55 PM, and the entry fee is non-refundable unless the tournament is ' +
      'cancelled or there is a problem on the organisers\' side.']);

  // Link responses to this Sheet
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  SpreadsheetApp.flush();

  props.setProperties({ FORM_ID: form.getId(), SHEET_ID: ss.getId() });

  // Installable triggers (simple triggers can't send email). The menu uses the simple onOpen() below.
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('onFormSubmitHandler').forSpreadsheet(ss).onFormSubmit().create();
  ScriptApp.newTrigger('onEditHandler').forSpreadsheet(ss).onEdit().create();

  // Add the extra columns once the response sheet exists
  Utilities.sleep(2000);
  ensureExtraColumns_();

  showSetupResult_('Setup complete!', form, ss);
}

function showSetupResult_(title, form, ss) {
  const url = form.getPublishedUrl();
  let short = url;
  try { short = form.shortenFormUrl(url); } catch (e) { /* keep long URL */ }
  const msg = 'Registration form (share this): ' + short + '\n\nForm editor: ' + form.getEditUrl() + '\n\nResponses: this Sheet (' + ss.getUrl() + ')' +
    '\n\nReload this Sheet to see the full Fight Club menu.';
  Logger.log(title + '\n' + msg);
  writeLinksTab_(ss, short, url, form.getEditUrl());
  try { SpreadsheetApp.getUi().alert(title, msg, SpreadsheetApp.getUi().ButtonSet.OK); } catch (e) { /* run from editor: see the log */ }
}

/** Keep the links in a "Links" tab so they're never lost. */
function writeLinksTab_(ss, short, url, editUrl) {
  const sh = ss.getSheetByName('Links') || ss.insertSheet('Links');
  sh.clear();
  sh.getRange(1, 1, 5, 2).setValues([
    ['Registration form (share this)', short],
    ['Registration form (full link)', url],
    ['Form editor (organisers only)', editUrl],
    ['UPI ID receiving payments', CONFIG.UPI_ID],
    ['UPI payment link in the QR', upiLink_()],
  ]);
  sh.getRange(1, 1, 5, 1).setFontWeight('bold');
  sh.autoResizeColumns(1, 2);
}

/** Menu: show the form link again (and repair anything setup didn't finish). */
function menuShowLinks() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('FORM_ID')) { setup(); return; }
  const form = form_();
  try { ensureExtraColumns_(); } catch (e) { Logger.log('ensureExtraColumns_: ' + e); }
  const names = ScriptApp.getProjectTriggers().map(function (t) { return t.getHandlerFunction(); });
  if (names.indexOf('onFormSubmitHandler') === -1) ScriptApp.newTrigger('onFormSubmitHandler').forSpreadsheet(ss).onFormSubmit().create();
  if (names.indexOf('onEditHandler') === -1) ScriptApp.newTrigger('onEditHandler').forSpreadsheet(ss).onEdit().create();
  showSetupResult_('Fight Club registration links', form, ss);
}

// ------------------------------------------------------------------ triggers

/** Simple trigger: adds the Fight Club menu whenever the Sheet is opened. */
function onOpen() {
  const menu = SpreadsheetApp.getUi().createMenu('Fight Club');
  if (!PropertiesService.getScriptProperties().getProperty('FORM_ID')) {
    menu.addItem('Set up registration form', 'setup').addToUi();
    return;
  }
  menu
    .addItem('Show form link', 'menuShowLinks')
    .addItem('Refresh QR code in form', 'menuRefreshQr')
    .addItem('Update form text (rules, prizes, payment)', 'menuUpdateFormText')
    .addSeparator()
    .addItem('Send all-teams email now', 'menuSendAllTeams')
    .addItem('Resend confirmation to selected row', 'menuResendConfirmation')
    .addSeparator()
    .addItem('Open registrations', 'menuOpenForm')
    .addItem('Close registrations', 'menuCloseForm')
    .addSeparator()
    .addItem('Start new week (archive & reset)', 'menuNewWeek')
    .addToUi();
}

/** New response: mark Pending, flag duplicates. No email is sent until payment is verified. */
function onFormSubmitHandler(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = responseSheet_();
    ensureExtraColumns_();
    const row = e && e.range ? e.range.getRow() : sheet.getLastRow();
    const c = cols_(sheet);
    const rec = readRow_(sheet, row, c);

    const dup = findDuplicate_(sheet, c, row, rec);
    if (dup) {
      setCell_(sheet, row, c, 'Status', STATUS.DUPLICATE);
      setCell_(sheet, row, c, 'Notes', dup);
    } else {
      setCell_(sheet, row, c, 'Status', STATUS.PENDING);
    }
  } finally {
    lock.releaseLock();
  }
}

/** Organiser changed a Status cell → act on Verified / Rejected. */
function onEditHandler(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (sheet.getSheetId() !== responseSheet_().getSheetId()) return;
  const c = cols_(sheet);
  if (e.range.getColumn() !== c['Status'] || e.range.getNumRows() !== 1) return;
  const row = e.range.getRow();
  if (row < 2) return;

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const status = String(e.range.getValue()).trim();
    if (status === STATUS.VERIFIED) verifyRow_(sheet, row, c);
    else if (status === STATUS.REJECTED) rejectRow_(sheet, row, c);
  } finally {
    lock.releaseLock();
  }
}

// ------------------------------------------------------------------ verification

function verifyRow_(sheet, row, c) {
  const rec = readRow_(sheet, row, c);
  if (rec['Place']) return; // already placed — don't re-number or re-email

  const verifiedCount = countPlaced_(sheet, c);
  if (verifiedCount >= CONFIG.MAX_PLAYERS) {
    setCell_(sheet, row, c, 'Status', STATUS.FULL);
    setCell_(sheet, row, c, 'Notes', 'Tournament already had ' + CONFIG.MAX_PLAYERS + ' verified players. Refund ₹' + CONFIG.ENTRY_FEE + '.');
    sendFullEmail_(rec);
    return;
  }

  const place = verifiedCount + 1;
  const lobby = place <= 4 ? 1 : 2;
  const time = lobby === 1 ? '4:00 PM IST' : '4:40 PM IST';
  setCell_(sheet, row, c, 'Place', place);
  setCell_(sheet, row, c, 'Lobby', 'Lobby ' + lobby);
  setCell_(sheet, row, c, 'Match time', time);

  sendConfirmationEmail_(rec, place, lobby, time);
  setCell_(sheet, row, c, 'Email sent', Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd MMM yyyy HH:mm'));

  if (place === CONFIG.MAX_PLAYERS) {
    form_().setAcceptingResponses(false);
    sendAllTeamsEmail_();
  }
}

function rejectRow_(sheet, row, c) {
  const rec = readRow_(sheet, row, c);
  if (rec['Place']) {
    SpreadsheetApp.getActive().toast('This player already has place ' + rec['Place'] + '. Clear Place/Lobby manually if you really want to remove them.', 'Fight Club', 10);
    return;
  }
  sendRejectedEmail_(rec);
  setCell_(sheet, row, c, 'Email sent', 'Rejected ' + Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd MMM HH:mm'));
}

// ------------------------------------------------------------------ emails

function sendConfirmationEmail_(rec, place, lobby, time) {
  const date = tournamentDateLabel_();
  const opponentPlace = place % 2 === 1 ? place + 1 : place - 1;
  const subject = 'Fight Club — You\'re in! Place ' + place + ', Lobby ' + lobby + ' (' + date + ')';
  const scheduleRows = SCHEDULE.map(function (s) {
    return '<tr><td style="padding:6px 12px 6px 0;font-weight:bold;white-space:nowrap">' + s[0] +
      '</td><td style="padding:6px 0">' + s[1] + '</td></tr>';
  }).join('');

  const html =
    wrapEmail_(
      '<h2 style="margin:0 0 8px">You\'re in, ' + esc_(rec[Q.NAME]) + '!</h2>' +
      '<p>Your ₹' + CONFIG.ENTRY_FEE + ' payment (UTR ' + esc_(rec[Q.UTR]) + ') has been verified. Your place is confirmed.</p>' +
      box_(
        '<b>Tournament:</b> ' + date + '<br>' +
        '<b>Your place:</b> ' + place + ' of ' + CONFIG.MAX_PLAYERS + '<br>' +
        '<b>Your lobby:</b> Lobby ' + lobby + '<br>' +
        '<b>Your first match:</b> ' + time + ' vs the player in Place ' + opponentPlace + '<br>' +
        '<b>Check-in:</b> 3:40 PM IST — <b>final cut-off 3:55 PM</b> (all players, including Lobby 2)<br>' +
        '<b>eFootball ID:</b> ' + esc_(rec[Q.EFID])) +
      '<h3>Tournament structure</h3>' +
      '<p>8 players are split into two lobbies of four, in the order payments are verified. In each lobby two matches ' +
      'are played at the same time (Place 1 vs 2 and 3 vs 4 in Lobby 1; 5 vs 6 and 7 vs 8 in Lobby 2). The two winners ' +
      'play the lobby final, and the two lobby winners play the grand final.</p>' +
      '<table style="border-collapse:collapse;font-size:14px">' + scheduleRows + '</table>' +
      '<h3>Rules reminder</h3>' +
      '<ul>' +
      '<li>Team strength must be <b>3250 or lower</b> before every match.</li>' +
      '<li><b>No 0 GP tricks</b> — no adding base players to your game plan to lower team strength.</li>' +
      '<li>Not checked in by 3:55 PM = forfeit (walkover to your opponent), no refund.</li>' +
      '<li>Entry fee is non-refundable unless the tournament is cancelled or there is a problem on our side.</li>' +
      '<li>The <b>winner gets a grand cash prize</b> and the <b>runner-up gets a compensatory cash prize</b>, paid by UPI right after the grand final. Amounts are revealed on the livestream.</li>' +
      '</ul>' +
      '<p>You will get a second email with all players once every place is filled. Match settings are shared in the ' +
      'player WhatsApp group.</p>');

  MailApp.sendEmail({ to: rec[Q.EMAIL], subject: subject, htmlBody: html, name: 'Fight Club', replyTo: CONFIG.CONTACT_EMAIL });
}

function sendRejectedEmail_(rec) {
  const html = wrapEmail_(
    '<h2 style="margin:0 0 8px">We couldn\'t verify your payment</h2>' +
    '<p>Hi ' + esc_(rec[Q.NAME]) + ', we could not find a ₹' + CONFIG.ENTRY_FEE + ' payment matching UTR <b>' +
    esc_(rec[Q.UTR]) + '</b>, so your registration is not confirmed.</p>' +
    '<p>If you did pay, reply to this email with a screenshot of the payment from your UPI app and we will sort it out.</p>');
  MailApp.sendEmail({ to: rec[Q.EMAIL], subject: 'Fight Club — payment not verified', htmlBody: html, name: 'Fight Club', replyTo: CONFIG.CONTACT_EMAIL });
}

function sendFullEmail_(rec) {
  const html = wrapEmail_(
    '<h2 style="margin:0 0 8px">Sorry — this week is full</h2>' +
    '<p>Hi ' + esc_(rec[Q.NAME]) + ', all ' + CONFIG.MAX_PLAYERS + ' places were filled before your payment was verified. ' +
    'Your ₹' + CONFIG.ENTRY_FEE + ' (UTR ' + esc_(rec[Q.UTR]) + ') will be refunded to the UPI account you paid from within 2 working days.</p>' +
    '<p>Hope to see you next Saturday!</p>');
  MailApp.sendEmail({ to: rec[Q.EMAIL], subject: 'Fight Club — tournament full, refund on the way', htmlBody: html, name: 'Fight Club', replyTo: CONFIG.CONTACT_EMAIL });
}

/** Email every placed player the full line-up. Bcc so nobody sees other emails; only names + eFootball IDs shown. */
function sendAllTeamsEmail_() {
  const sheet = responseSheet_();
  const c = cols_(sheet);
  const players = placedPlayers_(sheet, c);
  if (!players.length) throw new Error('No verified players yet.');

  const byPlace = {};
  players.forEach(function (p) { byPlace[p.place] = p; });
  const who = function (n) { return byPlace[n] ? esc_(byPlace[n].name) + ' <span style="color:#555">(' + esc_(byPlace[n].efid) + ')</span>' : '<i>TBD</i>'; };
  const match = function (label, time, a, b) {
    return '<tr><td style="padding:6px 12px 6px 0;white-space:nowrap"><b>' + time + '</b></td><td style="padding:6px 12px 6px 0">' + label +
      '</td><td style="padding:6px 0">' + who(a) + ' <b>vs</b> ' + who(b) + '</td></tr>';
  };

  const html = wrapEmail_(
    '<h2 style="margin:0 0 8px">The line-up for ' + tournamentDateLabel_() + '</h2>' +
    '<p>All places are filled. Here are the fixtures:</p>' +
    '<table style="border-collapse:collapse;font-size:14px">' +
    match('Lobby 1 · Match A', '4:00 PM', 1, 2) +
    match('Lobby 1 · Match B', '4:00 PM', 3, 4) +
    match('Lobby 2 · Match A', '4:40 PM', 5, 6) +
    match('Lobby 2 · Match B', '4:40 PM', 7, 8) +
    '</table>' +
    '<p>Lobby 1 final 4:20 PM · Lobby 2 final 5:00 PM · Grand final 5:20 PM.</p>' +
    box_('<b>Check-in opens 3:40 PM. Final cut-off 3:55 PM for everyone.</b> Max team strength 3250, no 0 GP tricks.') +
    '<p>Good luck — see you on the pitch!</p>');

  MailApp.sendEmail({
    to: CONFIG.CONTACT_EMAIL,
    bcc: players.map(function (p) { return p.email; }).join(','),
    subject: 'Fight Club — all players & fixtures for ' + tournamentDateLabel_(),
    htmlBody: html, name: 'Fight Club', replyTo: CONFIG.CONTACT_EMAIL,
  });
}

function wrapEmail_(inner) {
  return '<div style="font-family:Arial,Helvetica,sans-serif;max-width:600px;margin:auto;color:#16241b;line-height:1.5">' +
    '<div style="background:#0f3d25;color:#fff;padding:14px 18px;border-radius:8px 8px 0 0">' +
    '<span style="font-size:20px;font-weight:bold;letter-spacing:1px">FIGHT CLUB</span>' +
    '<span style="color:#ffd60a;margin-left:8px;font-size:12px;letter-spacing:2px">EFOOTBALL TOURNAMENTS</span></div>' +
    '<div style="border:1px solid #dde3da;border-top:0;padding:18px;border-radius:0 0 8px 8px">' + inner +
    '<hr style="border:0;border-top:1px solid #dde3da;margin:20px 0">' +
    '<p style="font-size:12px;color:#4d5f52">Questions? Reply to this email or call/WhatsApp ' + CONFIG.ORGANISER_PHONE + '.' +
    (CONFIG.WEBSITE_URL ? ' Full rules: <a href="' + CONFIG.WEBSITE_URL + '/rules.html">' + CONFIG.WEBSITE_URL + '/rules.html</a>' : '') +
    '</p></div></div>';
}

function box_(inner) {
  return '<div style="background:#fff7cc;border-left:4px solid #ffd60a;padding:12px 14px;margin:14px 0;border-radius:4px">' + inner + '</div>';
}

// ------------------------------------------------------------------ menu actions

function menuSendAllTeams() {
  sendAllTeamsEmail_();
  SpreadsheetApp.getActive().toast('All-teams email sent.', 'Fight Club');
}

function menuResendConfirmation() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const row = sheet.getActiveRange().getRow();
  const c = cols_(sheet);
  const rec = readRow_(sheet, row, c);
  if (!rec['Place']) { SpreadsheetApp.getUi().alert('That row has no place yet. Set Status to Verified first.'); return; }
  const lobby = Number(String(rec['Lobby']).replace(/\D/g, ''));
  sendConfirmationEmail_(rec, Number(rec['Place']), lobby, rec['Match time']);
  setCell_(sheet, row, c, 'Email sent', 'Resent ' + Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd MMM HH:mm'));
}

function menuOpenForm() { form_().setAcceptingResponses(true); SpreadsheetApp.getActive().toast('Registrations are open.', 'Fight Club'); }
function menuCloseForm() { form_().setAcceptingResponses(false); SpreadsheetApp.getActive().toast('Registrations are closed.', 'Fight Club'); }

/** Copy this week's responses to an archive tab, clear them, and reopen the form. */
function menuNewWeek() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Start a new week?', 'This archives the current registrations to a new tab, clears the list and reopens the form.', ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
  const sheet = responseSheet_();
  const ss = sheet.getParent();
  const name = 'Archive ' + Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd HHmm');
  sheet.copyTo(ss).setName(name);
  if (sheet.getLastRow() > 1) {
    sheet.insertRowsAfter(sheet.getMaxRows(), 5); // a sheet can't have all its non-frozen rows deleted
    sheet.deleteRows(2, sheet.getLastRow() - 1);
  }
  form_().deleteAllResponses();
  form_().setAcceptingResponses(true);
  ensureExtraColumns_();
  ss.toast('Archived to "' + name + '". Registrations reopened.', 'Fight Club');
}

// ------------------------------------------------------------------ helpers

function form_() { return FormApp.openById(PropertiesService.getScriptProperties().getProperty('FORM_ID')); }

function responseSheet_() {
  const props = PropertiesService.getScriptProperties();
  const ss = SpreadsheetApp.openById(props.getProperty('SHEET_ID'));
  const sheets = ss.getSheets();
  // Remembered from a previous call?
  const savedId = Number(props.getProperty('RESPONSE_SHEET_ID'));
  for (let i = 0; i < sheets.length; i++) if (savedId && sheets[i].getSheetId() === savedId) return sheets[i];
  // Otherwise find the tab Google Forms writes to (it is the only one with a form URL, archives are copies)
  const formId = props.getProperty('FORM_ID');
  let found = null;
  for (let i = 0; i < sheets.length && !found; i++) {
    const url = sheets[i].getFormUrl();
    if (url && (url.indexOf(formId) !== -1 || !found)) found = sheets[i];
  }
  if (!found) found = sheets.filter(function (sh) { return /^Form Responses/i.test(sh.getName()); })[0] || sheets[0];
  props.setProperty('RESPONSE_SHEET_ID', String(found.getSheetId()));
  return found;
}

/** Add Status/Place/Lobby/... headers after the form columns, with a Status dropdown. */
function ensureExtraColumns_() {
  const sheet = responseSheet_();
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
  EXTRA_COLS.forEach(function (h) {
    if (headers.indexOf(h) === -1) {
      const col = sheet.getLastColumn() + 1;
      sheet.getRange(1, col).setValue(h).setFontWeight('bold');
      headers.push(h);
    }
  });
  const c = cols_(sheet);
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList([STATUS.PENDING, STATUS.VERIFIED, STATUS.REJECTED, STATUS.DUPLICATE, STATUS.FULL], true)
    .setAllowInvalid(false).build();
  sheet.getRange(2, c['Status'], sheet.getMaxRows() - 1, 1).setDataValidation(rule);
  sheet.setFrozenRows(1);
}

function cols_(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const map = {};
  headers.forEach(function (h, i) { if (h) map[String(h).trim()] = i + 1; });
  return map;
}

function readRow_(sheet, row, c) {
  const values = sheet.getRange(row, 1, 1, sheet.getLastColumn()).getValues()[0];
  const rec = {};
  Object.keys(c).forEach(function (k) { rec[k] = values[c[k] - 1]; });
  [Q.NAME, Q.EMAIL, Q.PHONE, Q.EFID, Q.UTR].forEach(function (k) { rec[k] = String(rec[k] || '').trim(); });
  return rec;
}

function setCell_(sheet, row, c, header, value) { sheet.getRange(row, c[header]).setValue(value); }

const normPhone_ = function (p) { return String(p).replace(/\D/g, '').slice(-10); };
const normId_ = function (s) { return String(s).trim().toLowerCase(); };

/** Same UTR, phone or eFootball ID already used by another non-rejected entry this week? */
function findDuplicate_(sheet, c, row, rec) {
  const last = sheet.getLastRow();
  if (last < 2) return null;
  const data = sheet.getRange(2, 1, last - 1, sheet.getLastColumn()).getValues();
  for (let i = 0; i < data.length; i++) {
    const r = i + 2;
    if (r === row) continue;
    const status = String(data[i][c['Status'] - 1]);
    if (status === STATUS.REJECTED) continue;
    if (String(data[i][c[Q.UTR] - 1]).trim() === rec[Q.UTR]) return 'Same UTR as row ' + r;
    if (normPhone_(data[i][c[Q.PHONE] - 1]) === normPhone_(rec[Q.PHONE])) return 'Same phone as row ' + r;
    if (normId_(data[i][c[Q.EFID] - 1]) === normId_(rec[Q.EFID])) return 'Same eFootball ID as row ' + r;
  }
  return null;
}

function countPlaced_(sheet, c) { return placedPlayers_(sheet, c).length; }

function placedPlayers_(sheet, c) {
  const last = sheet.getLastRow();
  if (last < 2) return [];
  return sheet.getRange(2, 1, last - 1, sheet.getLastColumn()).getValues()
    .filter(function (r) { return r[c['Place'] - 1] !== '' && r[c['Place'] - 1] !== null; })
    .map(function (r) {
      return { place: Number(r[c['Place'] - 1]), name: String(r[c[Q.NAME] - 1]), efid: String(r[c[Q.EFID] - 1]), email: String(r[c[Q.EMAIL] - 1]).trim() };
    })
    .sort(function (a, b) { return a.place - b.place; });
}

/** Next Saturday (today if it's Saturday before the tournament ends), formatted in IST. */
function tournamentDateLabel_() {
  const now = new Date();
  const istDay = Number(Utilities.formatDate(now, CONFIG.TIMEZONE, 'u')); // 1 = Mon … 7 = Sun
  const istHM = Number(Utilities.formatDate(now, CONFIG.TIMEZONE, 'HHmm'));
  let add = (6 - istDay + 7) % 7;
  if (add === 0 && istHM >= 1740) add = 7;
  const d = new Date(now.getTime() + add * 86400000);
  return Utilities.formatDate(d, CONFIG.TIMEZONE, 'EEEE d MMMM yyyy') + ', 4:00 PM IST';
}

function upiLink_() {
  // UPI IDs only contain letters, digits, . - _ and @ — keep "@" literal, some UPI apps don't decode %40
  return 'upi://pay?pa=' + CONFIG.UPI_ID.trim() +
    '&pn=' + encodeURIComponent(CONFIG.PAYEE_NAME) +
    '&am=' + CONFIG.ENTRY_FEE.toFixed(2) +
    '&cu=INR&tn=' + encodeURIComponent('Fight Club entry');
}

/**
 * QR image for the UPI link. Embedded as a PNG (generated and scan-tested offline) because the
 * free online QR service returned corrupted codes. It encodes exactly:
 *   upi://pay?pa=soumyadipnag56@okaxis&pn=Fight%20Club&am=50.00&cu=INR&tn=Fight%20Club%20entry
 * If UPI_ID or ENTRY_FEE ever change, regenerate it (apps-script/upi-qr.png) and replace QR_PNG_BASE64.
 */
const QR_PNG_BASE64 = 'iVBORw0KGgoAAAANSUhEUgAAAkwAAAJMAQAAAAAgH8RuAAAFiElEQVR4nO2da5KrIBCF4dT8Nzu4+1/W7EBXwC1oQDQzoduYMkPOV6nE0eaUMlLNq8EHdxILzlJyjlJ6YLDtQCk9MNh2oJQeGGw7UEoPDLYdKKUHBtsOlNIDg20HSumBwbYDpfTAYNuBUoPkla/cXPzIQSJeTSfdEo/lu14Vyxfd1RngFJUEpfTAYPvpUl/5d5rlNxWziPTVBDkjpc85n8y8XN0nec8HBKXUQG/ag1JH8spXj7b4EEL8nqO/CwmXfF9kWo8bJ8hsNwGb+SMoNYofbAjLzU+zLw4uHk9zWLz4xOwE/8wDglJqoDftQamn8sqnpl+Yo8sL3z58+1gXnUL0ielkrZp2pY4CSqmB3rQHpS72g6E5ED+YfZ9UPl0qmOmkVEfbJGffFSilBnrTHpS6NK+W3MfZtvv8v/jJZ6YgrnA90yR51V2dAM4QESilBwbbT5f6uvdo0f0tqf7ZXlp89oPN52V3BUqpgd60B6UuySuXuz2nENt6QnJ58dJcPsWmNctnkn1k5n9QDwy2HSg1VBkM6ZPLWil0ubi59bsWzLUAsgyO8DKAUtePTUzBT6GOPkifjAxJhOXmllsctihDhG65veyuQCk10Jv2oNTFftAVl7d6xuTyIqXOmeui4iUlefmTdVELMFk/hFJ/Pa9cqUk2Ba2WrNoS3JVNqYiWWijL4CgvAyh1pR90qdyV7zoC2DpH1zjE6gfrn/SDFmCyfgilRsmrKVdH4/Bf6Z9ZLyVq8YwzZ3Zl9kV3dQI4Q0SglB4YbD9dyt33i9bq5a6R6NoGY+0XpR8c52UApa7tF/WlU7QNVorj8qn/05e5arF3NF/KB4xdsoMDaX6BUkO1B0MdH6x/1pHBqVRQa5NQ6qLskxnnZQClruwXDU2XS1MA64h8pJ0k09Ra2SdjBwfS/AKlxvKDYZ0D07b49vNkQjN6yDI4zssASr1DXnkJkJdAier7JF6pWUkmhtj7NYjp1Xf1BHgm8RZK6YHB9tOl3GYUvql2ynd7SVjrpfue0vd8QFBKDfSmPSh1NG5i2sxJa+ahuR8bibUtyTJoBNYEv0OpseaqTZu2YTXYRE/MPwVN0A+O8DKAUpfnVfiO66SFkGbLSBtwChIpH+qsGFnaIjUG81IzL76r58CT6RsopQcG20+X+qpHJUYpDsrHOHpZOuY+Xn65hbLCTP7khUbf8wFBKTXQm/ag1JH5oj71hcp80bqATHZ5Li0j00yekd/NjDVmuwFYjB9DqVH84JInnm2X177VZdZCjfAtU9pk6lpxgm/7gKCUGuhNe1Dq0HxRl7/rIk5Bytp2tUNXzsQSyvHBg+BownsoNdqaTmEXN9FODZ1/CaVnv+ggLwModf0YfVjHIPbhvdM2rnBdyokxvAfAkUQ/Q6m/nldunbDdOMHN1bquxfxD0aMfHOhlAKUuXldtmtvOljr6UJfz9WnK6BozKG1D9skcAYdS/Qil/npeuc18syYmIl67b/SF7Ywazhcd6mUApS7MK7/fVDevG5ODI8psmXV6TN2W4pV3dQY4RSVBKT0w2H661Ff+3W6qKxsOyl6EaRjCt2nqgEXdrPDsuwKl1EBv2oNSF+eV32yqu1ZEJVowhOQKk0OUiML4Z7MPGv+DFmCyfgilBtyH19V5MuXYNXNmYteN+MfkIptted/zAUEpNdCb9qDUU3kV0jb06zLaEj7/b/WJ62KkEmSRvSezXQ8Mth0oNeA+vC5u75J3G8xDEtL/uRrkRQ6l5fiCuwKl1EBv2oNS14/RR3YL+bYRu24T8LsPpedaFgZgMX4Mpf56Xvm77XSPsrznA4JSaqA37UEpPTDYdqCUHhhsO1BKDwy2HSilBwbbDpTSA4NtB0rpgcG2A6X0wGDbgVJ6Tsyr/3CnCswXfa3lAAAAAElFTkSuQmCC';

function qrBlob_() {
  return Utilities.newBlob(Utilities.base64Decode(QR_PNG_BASE64), 'image/png', 'fight-club-upi-qr.png');
}

/** Menu: replace the QR image in the existing form with the embedded, tested one. */
function menuRefreshQr() {
  const form = form_();
  const items = form.getItems(FormApp.ItemType.IMAGE);
  if (items.length) {
    items[0].asImageItem().setImage(qrBlob_()).setWidth(300).setAlignment(FormApp.Alignment.CENTER);
  } else {
    const item = form.addImageItem().setTitle('Scan to pay ₹' + CONFIG.ENTRY_FEE).setImage(qrBlob_())
      .setAlignment(FormApp.Alignment.CENTER).setWidth(300);
    form.moveItem(item.getIndex(), 1); // right after the Step 1 payment instructions
  }
  SpreadsheetApp.getActiveSpreadsheet().toast('QR code in the form has been replaced.', 'Fight Club', 8);
}

function esc_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function step1Help_() {
  return 'Scan the QR code with any UPI app (GPay, PhonePe, Paytm, BHIM…). The amount ₹' +
    CONFIG.ENTRY_FEE + ' is filled in automatically. Pay exactly ₹' + CONFIG.ENTRY_FEE + '.\n\n' +
    'The payment goes to ' + CONFIG.PAYEE_LABEL + '\'s UPI account. Your UPI app may show the admin\'s registered bank name — that is expected.\n\n' +
    'Can\'t scan? Pay ₹' + CONFIG.ENTRY_FEE + ' to UPI ID: ' + CONFIG.UPI_ID + '\n\n' +
    'After paying, copy the UPI transaction ID (UTR / reference number) from your UPI app — you need it below.';
}

/** Menu: push the current description / payment text / confirmation message into the live form. */
function menuUpdateFormText() {
  const form = form_();
  form.setDescription(formDescription_());
  form.getItems(FormApp.ItemType.SECTION_HEADER).forEach(function (it) {
    if (/^Step 1/.test(it.getTitle())) it.asSectionHeaderItem().setHelpText(step1Help_());
  });
  SpreadsheetApp.getActiveSpreadsheet().toast('Form text updated.', 'Fight Club', 8);
}

function formDescription_() {
  return [
    'Weekly 8-player eFootball tournament — every Saturday, 4:00 PM IST.',
    '',
    'ENTRY FEE: ₹' + CONFIG.ENTRY_FEE + ' per player, paid by UPI (QR code below) to ' + CONFIG.PAYEE_LABEL + ' (' + CONFIG.UPI_ID + ').',
    'Your entry counts ONLY after your payment is verified by the admin. You will then receive a confirmation email with your lobby, match time and the tournament structure. No payment = no entry.',
    '',
    'FORMAT: 8 players, two lobbies of four (places given in order of verified payment). Two matches per lobby at the same time → lobby final → grand final between the lobby winners.',
    '',
    'TIMINGS (IST): check-in opens 3:40 PM · final cut-off 3:55 PM · matches 4:00–5:40 PM.',
    '',
    'CASH PRIZES: the WINNER gets a GRAND CASH PRIZE and the RUNNER-UP gets a COMPENSATORY CASH PRIZE, both paid by UPI immediately after the grand final. Exact amounts are revealed on the livestream.',
    '',
    'REFUNDS: the entry fee is NON-REFUNDABLE once registered. It is refunded only if the tournament is cancelled or something goes wrong on the organisers\' side (and if you paid after all places were filled).',
    '',
    'TEAM RULES: max team strength 3250 before every match. No 0 GP tricks (no adding base players to your game plan to lower team strength). Breaking a rule = disqualification, no refund.',
    '',
    'Matches are livestreamed on YouTube and recorded.',
    '',
    'Contact: ' + CONFIG.CONTACT_EMAIL + ' · ' + CONFIG.ORGANISER_PHONE,
  ].join('\n');
}
