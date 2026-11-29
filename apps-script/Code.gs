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
    .addItem('Add crest to top of form', 'menuAddCrestToForm')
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

  sendMail_({ to: rec[Q.EMAIL], subject: subject, htmlBody: html, name: 'Fight Club', replyTo: CONFIG.CONTACT_EMAIL });
}

function sendRejectedEmail_(rec) {
  const html = wrapEmail_(
    '<h2 style="margin:0 0 8px">We couldn\'t verify your payment</h2>' +
    '<p>Hi ' + esc_(rec[Q.NAME]) + ', we could not find a ₹' + CONFIG.ENTRY_FEE + ' payment matching UTR <b>' +
    esc_(rec[Q.UTR]) + '</b>, so your registration is not confirmed.</p>' +
    '<p>If you did pay, reply to this email with a screenshot of the payment from your UPI app and we will sort it out.</p>');
  sendMail_({ to: rec[Q.EMAIL], subject: 'Fight Club — payment not verified', htmlBody: html, name: 'Fight Club', replyTo: CONFIG.CONTACT_EMAIL });
}

function sendFullEmail_(rec) {
  const html = wrapEmail_(
    '<h2 style="margin:0 0 8px">Sorry — this week is full</h2>' +
    '<p>Hi ' + esc_(rec[Q.NAME]) + ', all ' + CONFIG.MAX_PLAYERS + ' places were filled before your payment was verified. ' +
    'Your ₹' + CONFIG.ENTRY_FEE + ' (UTR ' + esc_(rec[Q.UTR]) + ') will be refunded to the UPI account you paid from within 2 working days.</p>' +
    '<p>Hope to see you next Saturday!</p>');
  sendMail_({ to: rec[Q.EMAIL], subject: 'Fight Club — tournament full, refund on the way', htmlBody: html, name: 'Fight Club', replyTo: CONFIG.CONTACT_EMAIL });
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

  sendMail_({
    to: CONFIG.CONTACT_EMAIL,
    bcc: players.map(function (p) { return p.email; }).join(','),
    subject: 'Fight Club — all players & fixtures for ' + tournamentDateLabel_(),
    htmlBody: html, name: 'Fight Club', replyTo: CONFIG.CONTACT_EMAIL,
  });
}

/** Send an HTML email with the crest attached inline (referenced as cid:crest in wrapEmail_). */
function sendMail_(opts) {
  opts.inlineImages = Object.assign({ crest: crestBlob_() }, opts.inlineImages || {});
  MailApp.sendEmail(opts);
}

function wrapEmail_(inner) {
  return '<div style="font-family:Arial,Helvetica,sans-serif;max-width:600px;margin:auto;color:#16241b;line-height:1.5">' +
    '<div style="background:#0f3d25;color:#fff;padding:16px 18px;border-radius:8px 8px 0 0;text-align:center">' +
    '<img src="cid:crest" width="72" height="87" alt="Fight Club" style="display:block;margin:0 auto 8px">' +
    '<div style="font-size:22px;font-weight:bold;letter-spacing:2px">FIGHT CLUB</div>' +
    '<div style="color:#ffd60a;font-size:11px;letter-spacing:3px;margin-top:2px">EFOOTBALL TOURNAMENTS</div></div>' +
    '<div style="border:1px solid #dde3da;border-top:0;padding:18px;border-radius:0 0 8px 8px">' + inner +
    '<hr style="border:0;border-top:1px solid #dde3da;margin:20px 0">' +
    '<p style="font-size:12px;color:#4d5f52">Questions? Just reply to this email.' +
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

/** Fight Club crest (300 px PNG, transparent) for emails and the form header. Source: brand/fight-club-crest.svg */
const CREST_PNG_BASE64 = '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';

function crestBlob_() {
  return Utilities.newBlob(Utilities.base64Decode(CREST_PNG_BASE64), 'image/png', 'fight-club-crest.png');
}

/** Menu: put the crest at the very top of the registration form (replaces an existing crest image). */
function menuAddCrestToForm() {
  const form = form_();
  form.getItems(FormApp.ItemType.IMAGE).forEach(function (it) {
    if (it.getTitle() === '' && it.getIndex() === 0) form.deleteItem(it);
  });
  const item = form.addImageItem().setImage(crestBlob_()).setAlignment(FormApp.Alignment.CENTER).setWidth(170);
  form.moveItem(item.getIndex(), 0);
  SpreadsheetApp.getActiveSpreadsheet().toast('Crest added to the top of the form.', 'Fight Club', 8);
}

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
    'Contact: ' + CONFIG.CONTACT_EMAIL,
  ].join('\n');
}
