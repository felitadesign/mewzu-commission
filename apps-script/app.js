/**
 * MEWZU commission system: app code.
 * This file is loaded at runtime by the small loader in your Apps Script project (Code.gs),
 * so changes pushed to GitHub go live within about 10 minutes without redeploying.
 */

/**
 * MEWZU commission system: one Google Form + one tracker sheet + email alerts + Ko-fi orders.
 *
 * SETUP (about 10 minutes, once):
 *  1. Go to https://script.google.com and click "New project".
 *  2. Delete everything in the editor, paste this whole file, and click Save.
 *  3. In the function menu at the top, choose "setup" and click Run.
 *     Google asks for permission: Review permissions > your account >
 *     "Advanced" > "Go to (project name)" > Allow. This is your own script.
 *  4. When it finishes you get an email with 3 links: the form for clients,
 *     the form editor, and your tracker sheet. Put the client form link on your guidelines page.
 *  5. Optional: in the form editor, add a "File upload" question in the last section
 *     (Google does not let scripts create that question type).
 *
 * KO-FI (optional, do it after setup):
 *  6. On Ko-fi: Settings > API (Webhooks). Copy your "Verification Token" and paste it
 *     into KOFI_VERIFICATION_TOKEN below. Save.
 *  7. Here: Deploy > New deployment > type "Web app". Execute as: Me. Who has access: Anyone.
 *     Click Deploy and copy the Web app URL.
 *  8. On Ko-fi, paste that URL as the Webhook URL and click "Send single test".
 *     A test row should appear in the Orders tab.
 *
 * PAYPAL: PayPal payments are marked by hand in the "Payment" column (dropdown).
 *
 * WEBSITE (version 2: guidelines, order form, uploads and order tracking on one page):
 *  A. Already set up with version 1? Replace all the code in Code.gs with this file.
 *     If you had pasted a Ko-fi token, paste it into KOFI_VERIFICATION_TOKEN again.
 *  B. Click + next to "Files" > HTML, name it exactly Index (Google adds .html).
 *     Paste the whole Index.html file into it. Save.
 *  C. Choose "fixResponseColumns" in the function menu and click Run once.
 *     This fixes the "Duplicate column name" error in the Form Responses tab.
 *  D. Choose "doGet" and click Run once so Google asks for the new Drive permission
 *     (used to save client reference photos in your Drive). Allow it.
 *  E. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone. Deploy.
 *     The Web app URL is your commission website. Share that link with clients.
 *     If you deployed before: Deploy > Manage deployments > pencil icon > Version: New version > Deploy,
 *     so the link stays the same. The same link also works as the Ko-fi webhook URL.
 */

const CONFIG = {
  ARTIST_NAME: 'MEWZU',
  NOTIFY_EMAIL: '',                 // leave empty to use your own Google account email
  SENDER_EMAIL: '',                 // address clients see; or set SENDER_EMAIL in Script Properties (needs Gmail "Send mail as" if it is another account)
  SEND_CLIENT_CONFIRMATION: true,   // clients get an automatic "I got your request" email with their order code
  SITE_URL: 'https://commission.mewzu.com',                     // your website link for client emails, e.g. 'https://mewzu.com' (empty = this web app's link)
  PAYPAL_ME: 'highschool31',
  KOFI_URL: 'https://ko-fi.com/mewzu',
  KOFI_VERIFICATION_TOKEN: '',      // leave empty: put the token in Project settings > Script properties as KOFI_TOKEN
  GUIDELINES_URL: '',               // your public guidelines page link (shown in the form)
  TIMEZONE: 'Asia/Jakarta',
  SKETCH_DAYS: 4,                   // business days for the sketch stage
  FINAL_DAYS: 10,                   // business days until final (4 sketch + up to 6 coloring)
  MONTHLY_SLOTS: 10,                // commissions per month until you change it in the manager > Website
  UNPAID_HOLD_DAYS: 3,              // an unpaid order holds its slot for this many days, then the slot opens again
  RUSH_PERCENT: 50,                 // rush fee, % of the total
  RUSH_SKETCH_DAYS: 2,              // rush: business days for the sketch
  RUSH_FINAL_DAYS: 5,               // rush: business days until final
  COMMERCIAL_MULTIPLIER: 2,         // commercial use costs this many times the normal price
  PORTFOLIO_FOLDER_ID: '1KhTJO1bcYg812dg6i1xHWX-suMygL0Pr', // your Drive "Portfolio" folder: big images get a web-size JPG copy
};

const STATUSES = ['New', 'Waiting for payment', 'Paid', 'Sketching', 'Sketch sent', 'Coloring',
  'Done', 'Delivered', 'Cancelled', 'Tip / donation'];
const PAYMENTS = ['To confirm', 'Unpaid', 'Paid', 'Refunded'];
const HEADERS = ['Order ID', 'Received', 'Source', 'Client', 'Contact', 'Email', 'Commission',
  'Details', 'Est. price (USD)', 'Paid via', 'Payment', 'Amount received', 'Status',
  'Sketch due', 'Final due', 'Notes', 'Response link', 'Queue month', 'Rush', 'Usage',
  'Client folder', 'Sketch link', 'Final link', 'Last emailed', 'Border', 'Client feedback', 'Print', 'Ship to'];
const COL = {}; HEADERS.forEach((h, i) => COL[h] = i + 1);

const TYPES = {
  card: 'Custom card ($25)',
  pfp: 'Profile picture ($10)',
  key: 'Keychain art ($10)',
  poko: 'Pokopia custom character ($10)',
};
const VIBES = ['Cute / soft color palette', 'Vibrant / bright color palette', 'Dark / moody color palette', 'You choose!'];
const range = (a, b) => Array.from({ length: b - a + 1 }, (_, i) => String(a + i));

/* ---------------------------------------------------------------- setup */

function setup() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('FORM_ID')) {
    throw new Error('Already set up. Your links were emailed to you. To start over, delete the script properties first (Project settings > Script properties).');
  }

  const ss = SpreadsheetApp.create(CONFIG.ARTIST_NAME + ' commission tracker');
  ss.setSpreadsheetTimeZone(CONFIG.TIMEZONE);
  const orders = ss.getSheets()[0].setName('Orders');

  const form = FormApp.create(CONFIG.ARTIST_NAME + ' commission request');
  const ids = buildForm(form);
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());

  setupOrdersSheet(orders);
  setupSummarySheet(ss);

  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onFormSubmit').forForm(form).onFormSubmit().create();

  props.setProperties({
    FORM_ID: form.getId(),
    SHEET_ID: ss.getId(),
    ITEMS: JSON.stringify(ids),
    NEXT_ID: '1',
  });

  const links = {
    'Client form (share this)': form.getPublishedUrl(),
    'Form editor (only you)': form.getEditUrl(),
    'Tracker sheet (only you)': ss.getUrl(),
  };
  Object.keys(links).forEach(k => Logger.log(k + ': ' + links[k]));
  sendMail_({
    to: notifyEmail(),
    subject: 'Your commission system is ready',
    htmlBody: '<p>Everything is set up. Your links:</p><ul>' +
      Object.keys(links).map(k => `<li><b>${esc(k)}</b>: <a href="${links[k]}">${esc(links[k])}</a></li>`).join('') +
      '</ul><p>Every new request now lands in the Orders tab and sends you an email.</p>',
  });
}

function buildForm(form) {
  const ids = {};
  const keep = (key, item) => { ids[key] = item.getId(); return item; };
  const text = (key, title, help, req) => keep(key, form.addTextItem().setTitle(title).setHelpText(help || '').setRequired(!!req));
  const para = (key, title, help, req) => keep(key, form.addParagraphTextItem().setTitle(title).setHelpText(help || '').setRequired(!!req));
  const list = (key, title, values, help, req) => keep(key, form.addListItem().setTitle(title).setChoiceValues(values).setHelpText(help || '').setRequired(!!req));
  const pick = (key, title, values, help, req) => keep(key, form.addMultipleChoiceItem().setTitle(title).setChoiceValues(values).setHelpText(help || '').setRequired(!!req));
  const boxes = (key, title, values, help, req) => keep(key, form.addCheckboxItem().setTitle(title).setChoiceValues(values).setHelpText(help || '').setRequired(!!req));

  form.setTitle('So you want to commission ' + CONFIG.ARTIST_NAME + '...')
    .setDescription('Thank you for considering me! Please fill in these details so I can get started.' +
      (CONFIG.GUIDELINES_URL ? '\n\nPlease read my guidelines first: ' + CONFIG.GUIDELINES_URL : '') +
      '\n\nI work Monday to Friday, GMT+7.')
    .setAllowResponseEdits(true)
    .setConfirmationMessage('Thank you! I got your request and will reply in our chat soon. ' +
      'You can edit your answers with the link on this page if you need to.');
  try { form.setEmailCollectionType(FormApp.EmailCollectionType.RESPONDER_INPUT); }
  catch (err) { form.setCollectEmail(true); }

  // Page 1: about you
  text('name', 'Your name or username', '', true);
  pick('chat', 'Where do we usually chat?', ['Instagram', 'Facebook', 'Ko-fi', 'Email'], '', true).showOtherOption(true);
  text('handle', 'Your username there', 'So I can find our chat quickly.', true);
  text('country', 'Which country are you in?', 'Helps me plan replies around your time zone.', false);
  const typeItem = keep('type', form.addMultipleChoiceItem().setTitle('What would you like to commission?').setRequired(true));

  // Custom card
  const pCard = form.addPageBreakItem().setTitle(TYPES.card)
    .setHelpText('Includes 1 to 2 people, 2 Pokémon, a detailed background and black outline. Free request for border color or template.');
  list('card_h', 'How many people?', range(1, 10), '3 included, +$5 for each extra.', true);
  list('card_p', 'How many Pokémon?', range(0, 15), '5 included, +$3 for each extra.', true);
  para('card_pw', 'Which Pokémon would you like?', 'List them in order of importance.', false);
  pick('card_concept', 'Do you already have a concept in mind?',
    ['I already have a concept in mind', 'Any idea is fine, surprise me with sketch options'], '', true);
  para('card_idea', 'Describe your concept or scene', 'Where are they, what are they doing, what season or mood? Skip if you chose "surprise me".', false);
  para('card_persona', "Tell me about the characters' personalities",
    'Favorite things, places, hobbies, inside jokes. This helps a lot if you let me come up with the concept.', false);
  boxes('card_vibe', 'What vibe do you want?', VIBES, '', false);
  pick('card_outline', 'Outline', ['Black outline (included)', 'Colored outline (+$10)'], '', true);
  text('card_title', 'What name(s) do you want on the card?', 'The title at the top, like "The Marchel Family".', true);
  para('card_text', 'Any other text on the card?', 'For example "Happy Anniversary", an attack name or your social media handle. Write "none" if you want no extra text.', false);
  para('card_border', 'Border color or template request', 'Optional.', false);

  // Profile picture
  const pPfp = form.addPageBreakItem().setTitle(TYPES.pfp)
    .setHelpText('Includes 1 person, 3 Pokémon and a simple background with a random pattern.');
  list('pfp_h', 'How many people?', range(1, 6), '1 included, +$5 for each extra.', true);
  list('pfp_p', 'How many Pokémon?', range(0, 10), '3 included, +$3 for each extra.', true);
  para('pfp_pw', 'Which Pokémon would you like?', '', false);
  para('pfp_bg', 'Background colors or pattern ideas', 'Optional. Otherwise I will choose a pattern that fits.', false);
  boxes('pfp_vibe', 'What vibe do you want?', VIBES, '', false);

  // Keychain
  const pKey = form.addPageBreakItem().setTitle(TYPES.key)
    .setHelpText('Includes 1 person and 1 Pokémon in a template pose.');
  list('key_p', 'How many Pokémon?', range(0, 6), '1 included, +$3 for each extra.', true);
  para('key_pw', 'Which Pokémon would you like?', '', false);
  para('key_pose', 'Any expression or small detail you want?', 'Optional. The pose follows my keychain template.', false);

  // Pokopia
  const pPoko = form.addPageBreakItem().setTitle(TYPES.poko)
    .setHelpText('Default template with 1 character. +$5 per extra character, +$3 per Pokémon, +$3 to change clothes.');
  list('poko_h', 'How many characters?', range(1, 6), '1 included, +$5 for each extra.', true);
  list('poko_p', 'How many Pokémon?', range(0, 10), '+$3 for each Pokémon.', true);
  para('poko_pw', 'Which Pokémon would you like?', '', false);
  pick('poko_clothes', 'Change clothes?', ['No, keep the default outfit', 'Yes, change clothes (+$3)'], '', true);
  para('poko_outfit', 'Describe the outfit you want', 'Only if you chose to change clothes.', false);

  // Shared final page
  const pFinal = form.addPageBreakItem().setTitle('Character details and payment');
  para('refs', 'Reference links', 'Upload your photos or references to Google Drive, Pinterest or Imgur and paste the links here. ' +
    'If that is a hassle, just send them to me in our chat.', false);
  para('describe', 'Describe each person', 'Skin tone, eye color, hair style and color, outfit and body type. ' +
    'I especially need the eye color, because it is not always clear in photos!', false);
  keep('date', form.addDateItem().setTitle('Do you need it by a specific date?')
    .setHelpText('Optional, for birthdays or anniversaries. Normal turnaround is about 1 to 2 weeks.'));
  pick('paidvia', 'How did you pay?', ['Ko-fi', 'PayPal', 'Not paid yet'], 'Full payment is required before I start.', true);
  text('payname', 'Name or email on your payment', 'So I can match your payment to this request.', false);
  para('other', 'Anything else I should know?', '', false);
  boxes('terms', 'Terms', ['I have read the commission guidelines and agree to the terms (full payment upfront, personal use only, refund policy).'], '', true);

  // Branching: the type question jumps to its page; every type page then jumps to the final page.
  typeItem.setChoices([
    typeItem.createChoice(TYPES.card, pCard),
    typeItem.createChoice(TYPES.pfp, pPfp),
    typeItem.createChoice(TYPES.key, pKey),
    typeItem.createChoice(TYPES.poko, pPoko),
  ]);
  pPfp.setGoToPage(pFinal);  // after the card page
  pKey.setGoToPage(pFinal);  // after the profile picture page
  pPoko.setGoToPage(pFinal); // after the keychain page
  return ids;
}

function setupOrdersSheet(sh) {
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
    .setFontWeight('bold').setBackground('#d9637f').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  sh.setFrozenColumns(1);
  const widths = { 'Details': 340, 'Notes': 220, 'Client': 140, 'Contact': 170, 'Email': 190, 'Commission': 190, 'Response link': 120 };
  HEADERS.forEach((h, i) => sh.setColumnWidth(i + 1, widths[h] || 110));
  const rows = sh.getMaxRows() - 1;
  sh.getRange(2, COL['Details'], rows, 1).setWrap(true);
  sh.getRange(2, COL['Received'], rows, 1).setNumberFormat('d mmm yyyy, hh:mm');
  sh.getRange(2, COL['Sketch due'], rows, 2).setNumberFormat('ddd d mmm');
  sh.getRange(2, COL['Est. price (USD)'], rows, 1).setNumberFormat('$0');
  sh.getRange(2, COL['Amount received'], rows, 1).setNumberFormat('0.00');
  const dv = list => SpreadsheetApp.newDataValidation().requireValueInList(list, true).setAllowInvalid(true).build();
  sh.getRange(2, COL['Status'], rows, 1).setDataValidation(dv(STATUSES));
  sh.getRange(2, COL['Payment'], rows, 1).setDataValidation(dv(PAYMENTS));
  sh.getRange(2, COL['Paid via'], rows, 1).setDataValidation(dv(['Ko-fi', 'PayPal', 'Other']));

  const all = sh.getRange(2, 1, rows, HEADERS.length);
  const s = 'M'; // Status column letter
  const rule = (formula, bg) => SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(formula).setBackground(bg).setRanges([all]).build();
  sh.setConditionalFormatRules([
    rule(`=$${s}2="New"`, '#fde2e8'),
    rule(`=OR($${s}2="Sketching",$${s}2="Sketch sent",$${s}2="Coloring")`, '#fff1d6'),
    rule(`=$${s}2="Done"`, '#e3f4e1'),
    rule(`=OR($${s}2="Delivered",$${s}2="Cancelled",$${s}2="Tip / donation")`, '#eeeeee'),
    rule('=$K2="Unpaid"', '#ffd9d9'),
  ]);
}

function setupSummarySheet(ss) {
  const sh = ss.insertSheet('Summary');
  const rows = [
    ['Overview', ''],
    ['Active orders', '=SUMPRODUCT((Orders!A2:A<>"")*(Orders!M2:M<>"Delivered")*(Orders!M2:M<>"Cancelled")*(Orders!M2:M<>"Tip / donation"))'],
    ['Waiting for payment', '=COUNTIF(Orders!K2:K,"Unpaid")+COUNTIF(Orders!K2:K,"To confirm")'],
    ['Due in the next 3 days', '=SUMPRODUCT((Orders!O2:O<>"")*(Orders!O2:O-TODAY()<=3)*(Orders!M2:M<>"Delivered")*(Orders!M2:M<>"Done")*(Orders!M2:M<>"Cancelled"))'],
    ['Received this month', '=SUMPRODUCT(IFERROR(Orders!L2:L*1,0)*(TEXT(Orders!B2:B,"yyyy-mm")=TEXT(TODAY(),"yyyy-mm")))'],
    ['Received all time', '=SUM(Orders!L2:L)'],
    ['', ''],
    ['Orders by status', ''],
  ].concat(STATUSES.map(st => [st, `=COUNTIF(Orders!M2:M,"${st}")`]));
  sh.getRange(1, 1, rows.length, 2).setValues(rows);
  sh.getRange('A1').setFontWeight('bold').setFontSize(14);
  sh.getRange('A8').setFontWeight('bold').setFontSize(14);
  sh.setColumnWidth(1, 220);
  sh.getRange('B5:B6').setNumberFormat('0.00');
}

/* ---------------------------------------------------------------- form submissions */

function onFormSubmit(e) {
  const props = PropertiesService.getScriptProperties();
  const ids = JSON.parse(props.getProperty('ITEMS'));
  const byId = {};
  e.response.getItemResponses().forEach(ir => byId[ir.getItem().getId()] = ir.getResponse());
  const v = key => {
    const x = byId[ids[key]];
    if (x == null) return '';
    return Array.isArray(x) ? x.join(', ') : String(x);
  };
  const n = key => parseInt(v(key), 10) || 0;

  const typeLabel = v('type');
  const kind = Object.keys(TYPES).find(k => TYPES[k] === typeLabel) || 'card';
  const price = estimate(kind, n, v);

  const labels = {
    card: [['card_h', 'People'], ['card_p', 'Pokémon'], ['card_pw', 'Which Pokémon'], ['card_concept', 'Concept'],
      ['card_idea', 'Idea'], ['card_persona', 'Personality'], ['card_vibe', 'Vibe'], ['card_outline', 'Outline'],
      ['card_title', 'Card name'], ['card_text', 'Card text'], ['card_border', 'Border']],
    pfp: [['pfp_h', 'People'], ['pfp_p', 'Pokémon'], ['pfp_pw', 'Which Pokémon'], ['pfp_bg', 'Background'], ['pfp_vibe', 'Vibe']],
    key: [['key_p', 'Pokémon'], ['key_pw', 'Which Pokémon'], ['key_pose', 'Details']],
    poko: [['poko_h', 'Characters'], ['poko_p', 'Pokémon'], ['poko_pw', 'Which Pokémon'], ['poko_clothes', 'Clothes'], ['poko_outfit', 'Outfit']],
  }[kind].concat([['refs', 'References'], ['describe', 'People'], ['date', 'Needed by'], ['payname', 'Payment name'], ['other', 'Other'], ['country', 'Country']]);
  const details = labels.filter(([k]) => v(k)).map(([k, l]) => `${l}: ${v(k)}`).join('\n');

  const paidVia = v('paidvia');
  const now = new Date();
  const sketchDue = kind === 'card' ? addBusinessDays(now, CONFIG.SKETCH_DAYS) : '';
  const finalDue = addBusinessDays(now, CONFIG.FINAL_DAYS);
  const email = e.response.getRespondentEmail ? e.response.getRespondentEmail() : '';

  const row = {
    'Received': now, 'Source': 'Form', 'Client': v('name'),
    'Contact': `${v('chat')}: ${v('handle')}`, 'Email': email,
    'Commission': typeLabel.replace(/ \(\$\d+\)$/, ''), 'Details': details, 'Est. price (USD)': price,
    'Paid via': paidVia === 'Not paid yet' ? '' : paidVia,
    'Payment': paidVia === 'Not paid yet' ? 'Unpaid' : 'To confirm',
    'Status': paidVia === 'Not paid yet' ? 'Waiting for payment' : 'New',
    'Sketch due': sketchDue, 'Final due': finalDue,
    'Response link': e.response.getEditResponseUrl(),
  };
  const id = appendOrder(row).id;

  notify(`New commission ${id}: ${row['Commission']} from ${row['Client']}`, id, row, email);

  if (CONFIG.SEND_CLIENT_CONFIRMATION && email) {
    sendMail_({
      to: email,
      subject: `${CONFIG.ARTIST_NAME}: I got your commission request (${id})`,
      htmlBody: `<p>Hi ${esc(row['Client'])}!</p><p>Thank you for your ${esc(row['Commission'])} request. ` +
        `Your order number is <b>${id}</b> and the estimated price is <b>$${price}</b>. ` +
        `I'll confirm everything in our chat soon.</p><p>${esc(CONFIG.ARTIST_NAME)}</p>`,
    });
  }
}

function estimate(kind, n, v) {
  const extra = (count, included, each) => Math.max(0, count - included) * each;
  if (kind === 'card') return 25 + extra(n('card_h'), 2, 5) + extra(n('card_p'), 2, 3) + (v('card_outline').indexOf('+$10') > -1 ? 10 : 0);
  if (kind === 'pfp') return 10 + extra(n('pfp_h'), 1, 5) + extra(n('pfp_p'), 3, 3);
  if (kind === 'key') return 10 + extra(n('key_p'), 1, 3);
  return 10 + extra(n('poko_h'), 1, 5) + n('poko_p') * 3 + (v('poko_clothes').indexOf('+$3') > -1 ? 3 : 0);
}

/* ---------------------------------------------------------------- Ko-fi webhook */

function doPost(e) {
  const out = msg => ContentService.createTextOutput(msg);
  // Requests from your own website (for example mewzu.com) arrive as JSON: {action, args}
  let api = null;
  try { api = JSON.parse(e.postData.contents); } catch (err) { /* not JSON: Ko-fi sends form data */ }
  if (api && api.action) {
    let result;
    try {
      if (api.action === 'submitOrder') result = { ok: true, data: submitOrder(api.args && api.args[0]) };
      else if (api.action === 'slots') result = { ok: true, data: slotsInfo() };
      else if (api.action === 'sketchFeedback') result = { ok: true, data: sketchFeedback.apply(null, api.args || []) };
      else if (api.action === 'adminSetPin') result = { ok: true, data: adminSetPin.apply(null, api.args || []) };
      else if (api.action === 'adminList') result = { ok: true, data: adminList(api.args && api.args[0]) };
      else if (api.action === 'adminUpdate') result = { ok: true, data: adminUpdate.apply(null, api.args || []) };
      else if (api.action === 'adminUpload') result = { ok: true, data: adminUpload.apply(null, api.args || []) };
      else if (api.action === 'adminAdd') result = { ok: true, data: adminAdd.apply(null, api.args || []) };
      else if (api.action === 'shopList') result = { ok: true, data: shopList(api.args && api.args[0]) };
      else if (api.action === 'gachaInfo') result = { ok: true, data: gachaInfo(api.args && api.args[0]) };
      else if (api.action === 'gachaDraw') result = { ok: true, data: gachaDraw(api.args && api.args[0]) };
      else if (api.action === 'adminGacha') result = { ok: true, data: adminGacha(api.args && api.args[0]) };
      else if (api.action === 'adminGachaSave') result = { ok: true, data: adminGachaSave.apply(null, api.args || []) };
      else if (api.action === 'adminGachaNew') result = { ok: true, data: adminGachaNew.apply(null, api.args || []) };
      else if (api.action === 'shopCheckout') result = { ok: true, data: shopCheckout(api.args && api.args[0]) };
      else if (api.action === 'shopAsk') result = { ok: true, data: shopAsk(api.args && api.args[0]) };
      else if (api.action === 'adminShop') result = { ok: true, data: adminShop(api.args && api.args[0]) };
      else if (api.action === 'adminShopSave') result = { ok: true, data: adminShopSave.apply(null, api.args || []) };
      else if (api.action === 'adminShopDelete') result = { ok: true, data: adminShopDelete.apply(null, api.args || []) };
      else if (api.action === 'adminShopUpload') result = { ok: true, data: adminShopUpload.apply(null, api.args || []) };
      else if (api.action === 'adminShopOrder') result = { ok: true, data: adminShopOrder.apply(null, api.args || []) };
      else if (api.action === 'adminShopSettings') result = { ok: true, data: adminShopSettings.apply(null, api.args || []) };
      else if (api.action === 'adminLive') result = { ok: true, data: adminLive.apply(null, api.args || []) };
      else if (api.action === 'submitReview') result = { ok: true, data: submitReview.apply(null, api.args || []) };
      else if (api.action === 'shipOptions') result = { ok: true, data: shipOptions(api.args && api.args[0]) };
      else if (api.action === 'site') result = { ok: true, data: sitePublic() };
      else if (api.action === 'adminSite') result = { ok: true, data: adminSite(api.args && api.args[0]) };
      else if (api.action === 'adminSiteSave') result = { ok: true, data: adminSiteSave.apply(null, api.args || []) };
      else if (api.action === 'adminSiteUpload') result = { ok: true, data: adminSiteUpload.apply(null, api.args || []) };
      else if (api.action === 'adminSiteWork') result = { ok: true, data: adminSiteWork.apply(null, api.args || []) };
      else if (api.action === 'reviews') result = { ok: true, data: reviewsPublic() };
      else if (api.action === 'adminReviews') result = { ok: true, data: adminReviews(api.args && api.args[0]) };
      else if (api.action === 'adminReviewSave') result = { ok: true, data: adminReviewSave.apply(null, api.args || []) };
      else if (api.action === 'adminReviewMove') result = { ok: true, data: adminReviewMove.apply(null, api.args || []) };
      else if (api.action === 'adminReviewDelete') result = { ok: true, data: adminReviewDelete.apply(null, api.args || []) };
      else if (api.action === 'trackOrder') result = { ok: true, data: trackOrder(api.args && api.args[0], api.args && api.args[1]) };
      else result = { ok: false, error: 'Unknown action' };
    } catch (err) { result = { ok: false, error: err.message }; }
    return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
  }
  let data;
  try { data = JSON.parse(e.parameter.data); } catch (err) { return out('no data'); }
  const token = CONFIG.KOFI_VERIFICATION_TOKEN || PropertiesService.getScriptProperties().getProperty('KOFI_TOKEN');
  if (!token || data.verification_token !== token) return out('bad token');

  const props = PropertiesService.getScriptProperties();
  const seenKey = 'KOFI_' + (data.kofi_transaction_id || data.message_id);
  if (props.getProperty(seenKey)) return out('ok'); // Ko-fi retried a message we already saved
  props.setProperty(seenKey, '1');

  const type = data.type || 'Ko-fi';
  const amountPaid = parseFloat(data.amount) || 0;
  const shopMatch = String(data.message || '').toUpperCase().match(/MS-\d{4,}/); // shop order number in the Ko-fi note
  if (shopMatch && shopKofiPaid_(shopMatch[0], amountPaid, data)) return out('ok');
  const match = String(data.message || '').toUpperCase().match(/MZ-\d{4,}/);
  if (match) {
    const found = findOrder(match[0]);
    if (found) {
      const sh = found.sheet, r = found.row;
      const prev = Number(sh.getRange(r, COL['Amount received']).getValue()) || 0;
      sh.getRange(r, COL['Amount received']).setValue(prev + amountPaid);
      sh.getRange(r, COL['Paid via']).setValue('Ko-fi');
      sh.getRange(r, COL['Payment']).setValue('Paid');
      const st = sh.getRange(r, COL['Status']);
      if (st.getValue() === 'Waiting for payment' || st.getValue() === 'New') st.setValue('Paid');
      notify(`Payment received for ${match[0]}: ${amountPaid} ${data.currency || ''} via Ko-fi`, match[0],
        { 'Client': data.from_name || '', 'Amount received': amountPaid, 'Details': data.message || '' }, data.email || '');
      return out('ok');
    }
  }
  const isTip = type === 'Donation' || type === 'Subscription';
  const items = (data.shop_items || []).map(i => `${i.quantity || 1} x ${i.variation_name || i.direct_link_code}`).join(', ');
  const amount = amountPaid;
  const row = {
    'Received': data.timestamp ? new Date(data.timestamp) : new Date(),
    'Source': 'Ko-fi', 'Client': data.from_name || '', 'Contact': 'Ko-fi', 'Email': data.email || '',
    'Commission': type + (data.tier_name ? ` (${data.tier_name})` : ''),
    'Details': [items && 'Items: ' + items, data.message && 'Message: ' + data.message].filter(Boolean).join('\n'),
    'Paid via': 'Ko-fi', 'Payment': 'Paid', 'Amount received': amount,
    'Status': isTip ? 'Tip / donation' : 'New',
    'Final due': isTip ? '' : addBusinessDays(new Date(), CONFIG.FINAL_DAYS),
    'Notes': data.currency && data.currency !== 'USD' ? 'Currency: ' + data.currency : '',
    'Response link': data.url || '',
  };
  const id = appendOrder(row).id;
  notify(`Ko-fi ${type} ${id}: ${amount} ${data.currency || ''} from ${row['Client']}`, id, row, row['Email']);
  return out('ok');
}

/* ---------------------------------------------------------------- helpers */

function appendOrder(row, beforeSave) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const props = PropertiesService.getScriptProperties();
    const sh = SpreadsheetApp.openById(props.getProperty('SHEET_ID')).getSheetByName('Orders');
    ensureColumns_(sh);
    if (beforeSave) beforeSave(sh); // may throw, before an order number is used up
    const next = parseInt(props.getProperty('NEXT_ID') || '1', 10);
    const id = 'MZ-' + String(next).padStart(4, '0');
    props.setProperty('NEXT_ID', String(next + 1));
    row['Order ID'] = id;
    if (row['Last emailed'] == null) row['Last emailed'] = row['Status'] || '';
    sh.appendRow(HEADERS.map(h => row[h] == null ? '' : row[h]));
    return { id: id, row: sh.getLastRow(), sheet: sh };
  } finally {
    lock.releaseLock();
  }
}

function notify(subject, id, row, replyTo) {
  const sheetUrl = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')).getUrl();
  const shown = ['Client', 'Contact', 'Email', 'Commission', 'Queue month', 'Rush', 'Usage', 'Est. price (USD)', 'Paid via', 'Payment', 'Amount received', 'Sketch due', 'Final due', 'References', 'Details'];
  const fmt = x => x instanceof Date ? Utilities.formatDate(x, CONFIG.TIMEZONE, 'EEE d MMM') : String(x);
  const rows = shown.filter(h => row[h] !== '' && row[h] != null)
    .map(h => `<tr><td style="padding:4px 12px 4px 0;color:#7a4c58;vertical-align:top"><b>${esc(h)}</b></td>` +
      `<td style="padding:4px 0;white-space:pre-wrap">${esc(fmt(row[h]))}</td></tr>`).join('');
  const msg = {
    to: notifyEmail(), subject: subject,
    htmlBody: mailLayout_({ kicker: 'For you', title: subject, footer: 'Only you get this email.',
      body: mCode_(id) + `<table role="presentation" cellpadding="0" cellspacing="0" border="0" style="font:15px/1.5 ${MAIL_.body};color:${MAIL_.ink}">${rows}</table>` +
        `<div style="margin-top:16px">${mBtn_(sheetUrl, 'Open my tracker', 'ghost')}</div>` }),
  };
  if (replyTo) msg.replyTo = replyTo;
  sendMail_(msg);
}

function addBusinessDays(date, days) {
  const d = new Date(date.getTime());
  let added = 0;
  while (added < days) {
    d.setDate(d.getDate() + 1);
    const dow = Number(Utilities.formatDate(d, CONFIG.TIMEZONE, 'u')); // 1 = Monday ... 7 = Sunday
    if (dow < 6) added++;
  }
  return d;
}

function notifyEmail() {
  return CONFIG.NOTIFY_EMAIL || Session.getEffectiveUser().getEmail();
}

function esc(s) {
  return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

/* ---------------------------------------------------------------- website (version 2) */

const SITE_TYPES = {
  card: { name: 'Custom card', base: 25, h: 2, p: 2, x: 10, xName: 'Colored outline', sketch: true, card: true },
  pfp: { name: 'Profile picture', base: 10, h: 1, p: 3 },
  key: { name: 'Keychain art', base: 10, h: 1, p: 1, fixH: true },
  bduo: { name: 'Christmas bundle: Matching set', base: 30, h: 2, p: 2, x: 10, xName: 'Colored outline', sketch: true, card: true, bundle: true },
  btrio: { name: 'Christmas bundle: Merry trio', base: 36, h: 2, p: 2, x: 10, xName: 'Colored outline', sketch: true, card: true, bundle: true },
  bgift: { name: 'Christmas bundle: Gift duo', base: 42, h: 4, p: 4, x: 20, xName: 'Colored outline', sketch: true, card: true, bundle: true },
  poko: { name: 'Pokopia custom character', base: 10, h: 1, p: 0, x: 3, xName: 'Change clothes' },
};

function doGet() {
  const html = typeof loadText_ === 'function' ? loadText_('Index.html') : null;
  return (html ? HtmlService.createHtmlOutput(html) : HtmlService.createHtmlOutputFromFile('Index'))
    .setTitle(CONFIG.ARTIST_NAME + ' commissions')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .setFaviconUrl('https://raw.githubusercontent.com/felitadesign/mewzu-commission/main/assets/icon-64.png');
}

/** Price of a website order: base + extras, then x2 for commercial use, then +50% for rush. */
/** Prices, the sale and the bundles are set in the manager > Website (siteSettings_). Both end by themselves after their last day (Jakarta time). */
const siteRuns_ = x => !!x.on && /^\d{4}-\d\d-\d\d$/.test(x.ends) && new Date() <= new Date(x.ends + 'T23:59:59+07:00');
function saleOn_() { const s = siteSettings_().sale; return s.pct > 0 && siteRuns_(s); }

function priceFor(type, h, p, extra, commercial, rush) {
  const t = SITE_TYPES[type], site = siteSettings_();
  let total = site.prices[type] + (t.fixH ? 0 : Math.max(0, h - t.h) * 5) + Math.max(0, p - t.p) * 3 + (t.x && extra ? t.x : 0);
  if (commercial) total *= CONFIG.COMMERCIAL_MULTIPLIER;
  if (rush) total += Math.round(total * CONFIG.RUSH_PERCENT) / 100;
  if (saleOn_()) total -= Math.round(total * site.sale.pct) / 100;
  return Math.round(total * 100) / 100;
}

/* ---------------------------------------------------------------- monthly slots and queue */

const DONE_STATUSES_ = ['Done', 'Delivered', 'Cancelled', 'Tip / donation'];
const monthKey_ = d => Utilities.formatDate(d, CONFIG.TIMEZONE, 'yyyy-MM');
const monthLabel_ = key => Utilities.formatDate(monthStart_(key), CONFIG.TIMEZONE, 'MMMM yyyy');
function monthStart_(key) { const [y, m] = key.split('-').map(Number); return new Date(y, m - 1, 1, 12); }
function nextMonthKey_(key) { const [y, m] = key.split('-').map(Number); return monthKey_(new Date(y, m, 1, 12)); }

/** Adds the newer columns (Queue month, Rush, Usage) and the Queue tab to an existing tracker. */
function ensureColumns_(sh) {
  const width = sh.getLastColumn();
  const have = sh.getRange(1, 1, 1, Math.max(width, 1)).getValues()[0];
  if (have.length >= HEADERS.length && have[HEADERS.length - 1] === HEADERS[HEADERS.length - 1]) { ensureStatsSheet_(sh.getParent()); return; }
  HEADERS.forEach((h, i) => {
    if (have[i] !== h) {
      sh.getRange(1, i + 1).setValue(h).setFontWeight('bold').setBackground('#d9637f').setFontColor('#ffffff');
    }
  });
  const rows = Math.max(1, sh.getMaxRows() - 1);
  sh.getRange(2, COL['Queue month'], rows, 1).setNumberFormat('mmm yyyy');
  sh.getRange(2, COL['Rush'], rows, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['Yes', ''], true).setAllowInvalid(true).build());
  ensureQueueSheet_(sh.getParent());
  ensureStatsSheet_(sh.getParent());
}

/** A "Stats" tab that counts what clients pick, so you can see which card border is most loved. */
function ensureStatsSheet_(ss) {
  if (ss.getSheetByName('Stats')) return;
  const st = ss.insertSheet('Stats');
  const col = String.fromCharCode(64 + COL['Border']), typ = String.fromCharCode(64 + COL['Commission']);
  st.getRange('A1').setValue('Updates by itself from the Orders tab.').setFontStyle('italic');
  st.getRange('A2:B2').setValues([['Card border', 'Orders']]).setFontWeight('bold').setBackground('#d9637f').setFontColor('#ffffff');
  st.getRange('A3').setFormula('=IFERROR(QUERY({Orders!' + col + '2:' + col + '},"select ' + 'Col1, count(Col1) where Col1 is not null group by Col1 order by count(Col1) desc label count(Col1) \'\'",0),"No card orders yet")');
  st.getRange('D2:E2').setValues([['Commission', 'Orders']]).setFontWeight('bold').setBackground('#d9637f').setFontColor('#ffffff');
  st.getRange('D3').setFormula('=IFERROR(QUERY({Orders!' + typ + '2:' + typ + '},"select Col1, count(Col1) where Col1 is not null group by Col1 order by count(Col1) desc label count(Col1) \'\'",0),"No orders yet")');
  [170, 80, 30, 200, 80].forEach((w, i) => st.setColumnWidth(i + 1, w));
}

/** A "Queue" tab that always lists active orders in the order you should work on them. */
function ensureQueueSheet_(ss) {
  if (ss.getSheetByName('Queue')) return;
  const q = ss.insertSheet('Queue', 0);
  q.getRange('A1').setValue('Work on these from top to bottom. Rush orders first, then by month, then by order number. ' +
    'This tab updates by itself when you change a Status in Orders.').setFontStyle('italic');
  q.getRange('A2:I2').setValues([['#', 'Order ID', 'Client', 'Commission', 'Queue month', 'Rush', 'Status', 'Payment', 'Final due']])
    .setFontWeight('bold').setBackground('#d9637f').setFontColor('#ffffff');
  q.getRange('B3').setFormula(
    '=IFERROR(QUERY(Orders!A2:T,"select A, D, G, R, S, M, K, O where A is not null and M <> \'Done\' and M <> \'Delivered\'' +
    ' and M <> \'Cancelled\' and M <> \'Tip / donation\' order by S desc, R asc, A asc",0),"No active orders")');
  q.getRange('A3').setFormula('=ARRAYFORMULA(IF(B3:B="",,IF(B3:B="No active orders",,ROW(B3:B)-2)))');
  q.getRange('E3:E').setNumberFormat('mmm yyyy');
  q.getRange('I3:I').setNumberFormat('ddd d mmm');
  q.setFrozenRows(2);
  [40, 90, 160, 170, 100, 60, 150, 100, 100].forEach((w, i) => q.setColumnWidth(i + 1, w));
}

/** Reads the tracker and works out which orders hold a slot in which month, and the line order. */
function queueState_(sh) {
  sh = sh || SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')).getSheetByName('Orders');
  const vals = sh.getDataRange().getValues();
  const holdMs = CONFIG.UNPAID_HOLD_DAYS * 86400000, now = Date.now();
  const used = {}, line = [];
  for (let i = 1; i < vals.length; i++) {
    const v = vals[i], id = String(v[0] || '');
    if (!id) continue;
    const status = String(v[COL['Status'] - 1] || ''), pay = String(v[COL['Payment'] - 1] || '');
    if (status === 'Cancelled' || status === 'Tip / donation') continue;
    const received = v[COL['Received'] - 1] instanceof Date ? v[COL['Received'] - 1] : null;
    const unpaidStale = status === 'Waiting for payment' && pay !== 'Paid' && received && now - received.getTime() > holdMs;
    if (unpaidStale) continue;
    const qm = v[COL['Queue month'] - 1];
    const key = qm instanceof Date ? monthKey_(qm) : received ? monthKey_(received) : monthKey_(new Date());
    used[key] = (used[key] || 0) + 1;
    if (DONE_STATUSES_.indexOf(status) === -1) {
      line.push({ id: id, key: key, rush: String(v[COL['Rush'] - 1] || '') === 'Yes', n: parseInt(id.replace(/\D/g, ''), 10) || 0 });
    }
  }
  line.sort((a, b) => (b.rush - a.rush) || (a.key < b.key ? -1 : a.key > b.key ? 1 : 0) || (a.n - b.n));
  return { used: used, line: line };
}

/** First month (from this one) that still has a free slot. */
function openMonth_(used) {
  const slots = siteSettings_().slots;
  let key = monthKey_(new Date());
  for (let i = 0; i < 24 && (used[key] || 0) >= slots; i++) key = nextMonthKey_(key);
  return key;
}

/** Public: slot status for the website banner. */
function slotsInfo() {
  const st = queueState_();
  const cur = monthKey_(new Date()), open = openMonth_(st.used), slots = siteSettings_().slots;
  return {
    slots: slots,
    month: monthLabel_(cur), left: Math.max(0, slots - (st.used[cur] || 0)),
    openMonth: monthLabel_(open), openLeft: Math.max(0, slots - (st.used[open] || 0)),
    inLine: st.line.length, rushOk: open === cur, site: sitePublic(),
  };
}

/** Business-day dates for an order that starts in a given month (today if it is this month). */
function plannedDates_(key, rush, hasSketch) {
  const cur = monthKey_(new Date());
  let start = new Date();
  if (key !== cur) start = addBusinessDays(new Date(monthStart_(key).getTime() - 86400000), 1); // first business day of that month
  const back1 = new Date(start.getTime() - 86400000); // so "start" itself counts as day 1
  const base = key === cur ? start : back1;
  return {
    start: start,
    sketch: hasSketch ? addBusinessDays(base, rush ? CONFIG.RUSH_SKETCH_DAYS : CONFIG.SKETCH_DAYS) : '',
    final: addBusinessDays(base, rush ? CONFIG.RUSH_FINAL_DAYS : CONFIG.FINAL_DAYS),
  };
}

function submitOrder(p) {
  if (!p || typeof p !== 'object') throw new Error('No order details received');
  if (p.website) return { id: 'MZ-0000', price: 0 }; // spam bot filled the hidden field
  const t = SITE_TYPES[p.type];
  if (!t) throw new Error('Please choose a commission type');
  const site = siteSettings_();
  if (!site.open) throw new Error('Commissions are closed right now.' + (site.note ? ' ' + site.note : ''));
  if (t.bundle && !siteRuns_(site.bundles)) throw new Error('The bundles have ended. Please pick a single commission.');
  const str = (x, max) => String(x == null ? '' : x).trim().slice(0, max || 3000);
  const int = (x, lo, hi) => Math.min(hi, Math.max(lo, parseInt(x, 10) || 0));
  const name = str(p.name, 120), email = str(p.email, 200);
  if (!name) throw new Error('Please add your name');
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Please add a valid email');
  if (!p.agree) throw new Error('Please agree to the terms');

  const h = t.fixH ? 1 : int(p.h, 1, 20), pk = int(p.p, 0, 40), extra = !!(t.x && p.extra);
  const commercial = !!p.commercial, rush = !!p.rush;
  let price = priceFor(p.type, h, pk, extra, commercial, rush);
  const print = printFor_(p, t, str);
  if (print) price = Math.round((price + print.total) * 100) / 100;
  // The page was open while a price or the sale changed: show the client the new total before they order.
  if (typeof p.total === 'number' && Math.abs(p.total - price) > 0.01) throw new Error('PRICE_CHANGED');
  const vibe = Array.isArray(p.vibe) ? p.vibe.map(v => str(v, 40)).join(', ') : '';
  const lines = [
    [!t.fixH && (p.type === 'poko' ? 'Characters' : 'People'), h], ['Pokémon', pk], ['Which Pokémon', str(p.pw)],
    [t.x && t.xName, extra ? 'Yes (+$' + t.x + ')' : ''],
    ['Usage', commercial ? 'COMMERCIAL (x' + CONFIG.COMMERCIAL_MULTIPLIER + ')' : ''], ['Rush', rush ? 'YES (+' + CONFIG.RUSH_PERCENT + '%)' : ''],
    ['Concept', str(p.concept, 100)], ['Scene', str(p.idea)], ['Personality', str(p.persona)],
    ['Card name', str(p.title, 200)], ['Card text', str(p.ctext, 300)], ['Border', [str(p.border, 40), str(p.bnote, 300)].filter(String).join(', ')],
    ['Background', str(p.bg, 300)], ['Details', str(p.pose, 300)], ['Outfit', str(p.outfit)], ['Vibe', vibe],
    ['Characters described', str(p.describe)], ['Needed by', str(p.date, 20)],
    ['Country', str(p.country, 80)], ['Printed copy', print ? print.line : ''], ['Other', str(p.other)],
  ].filter(l => l[0] && l[1] !== '' && l[1] != null).map(l => l[0] + ': ' + l[1]).join('\n');

  const now = new Date();
  const chat = str(p.chat, 40), handle = str(p.handle, 120);
  const row = {
    'Received': now, 'Source': 'Website', 'Client': name,
    'Contact': chat === 'Email only' ? 'Email' : chat + ': ' + handle, 'Email': email,
    'Commission': t.name, 'Details': lines, 'Est. price (USD)': price,
    'Paid via': str(p.pay, 20), 'Payment': 'Unpaid', 'Status': 'Waiting for payment',
    'Rush': rush ? 'Yes' : '', 'Usage': commercial ? 'Commercial' : 'Personal',
    'Border': t.card ? (str(p.border, 40) || (str(p.bnote, 60) ? 'Other' : 'Not chosen')) : '',
    'Print': print ? print.line : '', 'Ship to': print ? print.address : '',
  };
  let key = '', dates = null;
  const saved = appendOrder(row, sh => {
    // Inside the lock, so two people ordering at the same moment can't take the same last slot.
    const st = queueState_(sh);
    key = openMonth_(st.used);
    if (rush && key !== monthKey_(new Date())) throw new Error('This month is fully booked, so rush orders are paused. Please untick rush to book the next open month');
    dates = plannedDates_(key, rush, t.sketch);
    row['Queue month'] = monthStart_(key);
    row['Sketch due'] = dates.sketch;
    row['Final due'] = dates.final;
  });
  const sketchDue = dates.sketch, finalDue = dates.final;
  const queue = queueState_(saved.sheet).line;
  const position = queue.findIndex(o => o.id === saved.id) + 1;
  const isNow = key === monthKey_(new Date());

  const files = Array.isArray(p.files) ? p.files.slice(0, 6) : [];
  let folderUrl = '';
  if (files.length) {
    try {
      const folder = referencesFolder().createFolder(saved.id + ' ' + name);
      files.forEach((f, i) => {
        if (!f || typeof f.data !== 'string' || f.data.length > 8000000) return;
        const fname = str(f.name, 80).replace(/[\\/:*?"<>|]/g, '_') || ('reference-' + (i + 1) + '.jpg');
        folder.createFile(Utilities.newBlob(Utilities.base64Decode(f.data), 'image/jpeg', fname));
      });
      folderUrl = folder.getUrl();
      saved.sheet.getRange(saved.row, COL['Response link']).setValue(folderUrl);
    } catch (err) {
      saved.sheet.getRange(saved.row, COL['Notes']).setValue('Upload failed: ' + err.message);
    }
  }

  row['References'] = folderUrl ? files.length + ' image(s): ' + folderUrl : 'none uploaded';
  row['Queue month'] = monthLabel_(key) + (position ? ' (#' + position + ' in line)' : '');
  notify(`${rush ? 'RUSH ' : ''}New commission ${saved.id}: ${t.name} from ${name} ($${price}) for ${monthLabel_(key)}`, saved.id, row, email);

  const fmt = d => d ? Utilities.formatDate(d, CONFIG.TIMEZONE, 'EEE d MMM') : '';
  if (CONFIG.SEND_CLIENT_CONFIRMATION) {
    try { sendClientConfirmation(email, name, saved.id, t.name, price, fmt(sketchDue), fmt(finalDue), { month: monthLabel_(key), isNow: isNow, position: position, rush: rush }); }
    catch (err) { saved.sheet.getRange(saved.row, COL['Notes']).setValue('Client email failed: ' + err.message); }
  }

  return { id: saved.id, price: price, sketchDue: fmt(sketchDue), finalDue: fmt(finalDue),
    month: monthLabel_(key), isNow: isNow, position: position, startDate: fmt(dates.start) };
}

function trackOrder(id, email) {
  if (isTestOrder_(id, email)) return { id: TEST_ORDER_, commission: 'Test order (not real)', status: 'Delivered', payment: 'Paid', finalDue: '', month: '', position: 0, ahead: 0,
    sketchLink: '', finalLink: '', sketchImages: [], feedback: '', reviewed: reviewsAll_().some(x => x.orderId === TEST_ORDER_) };
  const found = findOrder(String(id || '').trim().toUpperCase());
  if (!found) return null;
  const v = found.values;
  const em = String(v[COL['Email'] - 1]).trim().toLowerCase();
  if (!em || em !== String(email || '').trim().toLowerCase()) return null;
  const d = v[COL['Final due'] - 1];
  const qm = v[COL['Queue month'] - 1];
  const line = queueState_(found.sheet).line;
  const position = line.findIndex(o => o.id === String(v[0])) + 1;
  return {
    id: v[0], commission: String(v[COL['Commission'] - 1]), status: String(v[COL['Status'] - 1]),
    payment: String(v[COL['Payment'] - 1]),
    finalDue: d instanceof Date ? Utilities.formatDate(d, CONFIG.TIMEZONE, 'EEE d MMM') : '',
    month: qm instanceof Date ? monthLabel_(monthKey_(qm)) : '',
    position: position, ahead: Math.max(0, position - 1),
    sketchLink: String(v[COL['Sketch link'] - 1] || ''), finalLink: String(v[COL['Final link'] - 1] || ''),
    sketchImages: sketchImages_(v), feedback: String(v[COL['Client feedback'] - 1] || ''),
    reviewed: reviewsAll_().some(x => x.orderId === String(v[0])),
  };
}

/** Ids of the newest images in the order's Sketch folder, so the Track page can show them inline. */
function sketchImages_(v) {
  if (!v[COL['Sketch link'] - 1]) return [];
  try {
    const id = folderIdFromUrl_(v[COL['Client folder'] - 1]);
    if (!id) return [];
    const it = subFolder_(DriveApp.getFolderById(id), 'Sketch').getFiles(), out = [];
    while (it.hasNext()) { const f = it.next(); if (!f.isTrashed() && /^image\//.test(f.getMimeType())) out.push({ id: f.getId(), t: f.getDateCreated().getTime() }); }
    return out.sort((a, b) => b.t - a.t).slice(0, 4).map(o => o.id);
  } catch (err) { return []; }
}

function findOrder(id) {
  if (!id) return null;
  const sh = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')).getSheetByName('Orders');
  const vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0]).toUpperCase() === id) return { sheet: sh, row: i + 1, values: vals[i] };
  }
  return null;
}

function referencesFolder() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('REF_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (err) { /* deleted, make a new one */ } }
  const folder = DriveApp.createFolder(CONFIG.ARTIST_NAME + ' commission references');
  props.setProperty('REF_FOLDER_ID', folder.getId());
  return folder;
}

/** Run once: gives repeated questions unique names so the Form Responses tab stops showing "Duplicate column name". */
function fixResponseColumns() {
  const form = FormApp.openById(PropertiesService.getScriptProperties().getProperty('FORM_ID'));
  const seen = {};
  let section = '';
  form.getItems().forEach(item => {
    if (item.getType() === FormApp.ItemType.PAGE_BREAK) { section = item.getTitle().replace(/ \(\$\d+\)$/, ''); return; }
    const title = item.getTitle();
    if (seen[title] && section) item.setTitle(title + ' (' + section + ')');
    else seen[title] = true;
  });
}

function sendClientConfirmation(email, name, id, typeName, price, sketchDue, finalDue, q) {
  q = q || {};
  const site = siteUrl_();
  const paypal = `https://paypal.me/${CONFIG.PAYPAL_ME}/${price}USD`;
  const spot = q.month ? `${q.month}${q.position ? ` · #${q.position} in line` : ''}${q.rush ? ' · rush' : ''}` : '';
  const body =
    mP_(`Thank you for your <b>${esc(typeName)}</b> request! Here is your order number. Keep it to track your order:`) +
    mCode_(id) +
    mInfo_([['Total', '$' + price], ['Your spot', spot], ['Sketch by', sketchDue || ''], ['Finish by', finalDue || '']]) +
    mP_(`<b>Pay in full to confirm your spot</b>, and put <b>${esc(id)}</b> in the payment note.` +
      (q.month && !q.isNow ? ` This month is fully booked, so your commission is booked for <b>${esc(q.month)}</b>. Paying now locks in that spot.` : '') +
      (q.month ? ' Unpaid orders hold their spot for 3 days.' : '')) +
    `<div style="margin:4px 0 14px">${mBtn_(paypal, 'Pay $' + price + ' with PayPal')}${mBtn_(CONFIG.KOFI_URL, 'Pay with Ko-fi', 'ghost')}</div>` +
    mP_(`Check your place in line, your sketch and your files anytime on <a href="${site}/?order=${encodeURIComponent(id)}#track" style="color:${MAIL_.rose2};font-weight:700">Track my order</a> with your order number and this email.`);
  sendMail_({
    to: email, name: CONFIG.ARTIST_NAME, subject: `Your ${CONFIG.ARTIST_NAME} commission request ${id}`,
    htmlBody: mailLayout_({ preheader: `Order ${id}: $${price}. Pay to confirm your spot.`, kicker: 'Request received', title: 'Thank you, I got your order!', hi: name, body: body }),
  });
}

/* ---------------------------------------------------------------- client updates (sketch and final files) */
/*
 * How it works for you:
 *  - Every paid order gets a Drive folder "MZ-0012 Name" inside "MEWZU client files", with two folders in it:
 *    "Sketch" and "Final". The link is in the "Client folder" column of the Orders tab.
 *  - Upload the sketch JPEG into "Sketch" (or the final files into "Final") from the Google Drive app.
 *  - Within about 10 minutes the system shares that folder (view only), fills in "Sketch link" / "Final link",
 *    moves the Status to "Sketch sent" / "Delivered", and emails the client the link.
 *  - Clients can also open it under "Track my order" on the website, and approve the sketch or ask for changes there.
 *  - Changing the Status by hand (Paid, Sketching, Delivered) also emails the client once.
 *  - You can also paste any link into "Sketch link" or "Final link" yourself; it is sent the same way.
 */

const CLIENT_EMAIL_STATUSES_ = ['Paid', 'Sketching', 'Sketch sent', 'Delivered'];
const PREVIEW_MAX_BYTES_ = 9500000;

/** Runs every 10 minutes (installed by refreshNow in the loader). */
function tick() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return;
  const started = Date.now();
  try {
    const props = PropertiesService.getScriptProperties();
    const sh = SpreadsheetApp.openById(props.getProperty('SHEET_ID')).getSheetByName('Orders');
    ensureColumns_(sh);
    try { sendReviewTest_(); } catch (err) { Logger.log('Review test: ' + err.message); }
    if (!props.getProperty('UPDATES_INIT')) {
      // First run: remember every order's current status so nobody gets an email about old changes.
      const n = sh.getLastRow() - 1;
      if (n > 0) {
        const st = sh.getRange(2, COL['Status'], n, 1).getValues();
        const le = sh.getRange(2, COL['Last emailed'], n, 1).getValues();
        sh.getRange(2, COL['Last emailed'], n, 1).setValues(st.map((s, i) => [le[i][0] || s[0]]));
      }
      props.setProperty('UPDATES_INIT', '1');
    }
    numberManualOrders_(sh);
    try { adminKey_(); } catch (err) { Logger.log('Admin link: ' + err.message); }
    clientUpdates_(sh, started);
  } finally {
    lock.releaseLock();
  }
  try { shopTick_(); } catch (err) { Logger.log('Shop: ' + err.message); }
  try { if (Date.now() - started < 150000) liveTick_(); } catch (err) { Logger.log('Live shipping: ' + err.message); }
  try { gachaTick_(); } catch (err) { Logger.log('Gacha: ' + err.message); }
  try { if (Date.now() - started < 200000) makeWebPreviews_(started); } catch (err) { Logger.log('Previews: ' + err.message); }
}

/** Orders you type into the sheet yourself (no Order ID yet): once Client and Email are filled in,
 *  give them the next order number and email the client their number and the Track my order link. */
function numberManualOrders_(sh) {
  const props = PropertiesService.getScriptProperties();
  const vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    const v = vals[i], r = i + 1;
    if (String(v[0] || '').trim()) continue;
    const get = h => v[COL[h] - 1];
    const client = String(get('Client') || '').trim(), email = String(get('Email') || '').trim();
    if (!client || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) continue;
    const next = parseInt(props.getProperty('NEXT_ID') || '1', 10);
    const id = 'MZ-' + String(next).padStart(4, '0');
    props.setProperty('NEXT_ID', String(next + 1));
    const status = String(get('Status') || '').trim() || 'Paid';
    sh.getRange(r, 1).setValue(id);
    if (!get('Received')) sh.getRange(r, COL['Received']).setValue(new Date());
    if (!get('Source')) sh.getRange(r, COL['Source']).setValue('Added by me');
    sh.getRange(r, COL['Status']).setValue(status);
    sh.getRange(r, COL['Last emailed']).setValue(status); // no extra status email for the current status
    try {
      sendOrderNumberEmail_(id, client, email);
    } catch (err) { Logger.log('Order number email: ' + err.message); }
  }
}

function clientFilesRoot_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('CLIENT_ROOT_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (err) { /* deleted */ } }
  const f = DriveApp.createFolder(CONFIG.ARTIST_NAME + ' client files');
  props.setProperty('CLIENT_ROOT_ID', f.getId());
  return f;
}

function subFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function folderIdFromUrl_(url) {
  const m = String(url || '').match(/folders\/([\w-]{10,})/);
  return m ? m[1] : '';
}

function countFiles_(folder) {
  let n = 0; const it = folder.getFiles();
  while (it.hasNext()) { const f = it.next(); if (!f.isTrashed()) n++; }
  return n;
}

function shareView_(folder) {
  try { folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); }
  catch (err) { Logger.log('Could not share ' + folder.getName() + ': ' + err.message); }
  return folder.getUrl();
}

function clientUpdates_(sh, started, onlyId) {
  const props = PropertiesService.getScriptProperties();
  const vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (Date.now() - started > 240000) break;
    const v = vals[i], r = i + 1, id = String(v[0] || '');
    if (!id || (onlyId && id !== onlyId)) continue;
    const get = h => v[COL[h] - 1];
    const set = (h, x) => { sh.getRange(r, COL[h]).setValue(x); v[COL[h] - 1] = x; };
    let status = String(get('Status') || '');
    if (status === 'Cancelled' || status === 'Tip / donation') continue;
    const paid = String(get('Payment')) === 'Paid' || ['Paid', 'Sketching', 'Sketch sent', 'Coloring', 'Done'].indexOf(status) > -1;
    if (String(get('Payment')) === 'Paid' && (status === 'New' || status === 'Waiting for payment')) { set('Status', 'Paid'); status = 'Paid'; }

    // 1. A folder for each paid, unfinished order
    let folderId = folderIdFromUrl_(get('Client folder'));
    if (!folderId && paid && status !== 'Delivered') {
      try {
        const f = clientFilesRoot_().createFolder(id + ' ' + String(get('Client') || '').slice(0, 60));
        subFolder_(f, 'Sketch'); subFolder_(f, 'Final');
        folderId = f.getId();
        set('Client folder', f.getUrl());
      } catch (err) { Logger.log(id + ' folder: ' + err.message); }
    }

    // 2. New files in Sketch / Final
    let revised = false;
    if (folderId) {
      try {
        const f = DriveApp.getFolderById(folderId);
        [['Sketch', 'Sketch link', 'Sketch sent'], ['Final', 'Final link', 'Delivered']].forEach(([name, col, newStatus]) => {
          const sub = subFolder_(f, name);
          const n = countFiles_(sub), key = 'files:' + id + ':' + name;
          const before = parseInt(props.getProperty(key) || '0', 10);
          if (n > before) {
            props.setProperty(key, String(n));
            if (before > 0) revised = true;
            if (!get(col)) set(col, shareView_(sub)); else shareView_(sub);
            const order = STATUSES.indexOf(status), target = STATUSES.indexOf(newStatus);
            if (order < target || status === 'Coloring' && newStatus === 'Sketch sent' && before > 0) {
              set('Status', newStatus); status = newStatus;
            }
            if (before > 0 && String(get('Last emailed')) === newStatus) {
              set('Last emailed', newStatus + ' (updated)'); // a new version: email again below
            }
          }
        });
      } catch (err) { Logger.log(id + ' files: ' + err.message); }
    }

    // 3. Email the client when the status moved to something they care about
    const last = String(get('Last emailed') || '');
    if (status !== last && CLIENT_EMAIL_STATUSES_.indexOf(status) > -1 && get('Email')) {
      try {
        sendStatusEmail_(v, status, revised || last.indexOf('(updated)') > -1);
        set('Last emailed', status);
      } catch (err) { set('Notes', 'Update email failed: ' + err.message); }
    } else if (status !== last && CLIENT_EMAIL_STATUSES_.indexOf(status) === -1) {
      set('Last emailed', status); // Coloring, Done...: no email, just remember
    }
  }
}

function sendStatusEmail_(v, status, updated) {
  const get = h => v[COL[h] - 1];
  const id = String(v[0]), name = String(get('Client') || 'there'), email = String(get('Email'));
  const track = siteUrl_() + '/?order=' + encodeURIComponent(id) + '#track';
  const fd = get('Final due'), finalDue = fd instanceof Date ? Utilities.formatDate(fd, CONFIG.TIMEZONE, 'EEE d MMM') : '';
  let subject, kicker, title, pre, body;
  if (status === 'Paid') {
    const line = queueState_().line, pos = line.findIndex(o => o.id === id) + 1;
    subject = `Payment received for ${id}`; kicker = 'Spot confirmed'; title = 'Payment received, thank you!';
    pre = pos ? `You're #${pos} in line.` : 'Your spot is confirmed.';
    body = mP_(`Your payment for <b>${esc(id)}</b> arrived and your spot is confirmed.`) +
      mInfo_([['Order', id], ['Place in line', pos ? '#' + pos : ''], ['Finish by', finalDue]]) +
      mP_(`I'll email you again as soon as I start drawing.`) + mBtn_(track, 'Track my order', 'ghost');
  } else if (status === 'Sketching') {
    subject = `I've started your commission ${id}`; kicker = 'Work in progress'; title = "I've started drawing!";
    pre = `Your commission ${id} is on my desk.`;
    body = mP_(`Good news: <b>${esc(id)}</b> is on my desk now. I'll email you as soon as there's something to see.`) +
      mInfo_([['Order', id], ['Finish by', finalDue]]) + mBtn_(track, 'Track my order', 'ghost');
  } else if (status === 'Sketch sent') {
    subject = `${updated ? 'Updated sketch' : 'Your sketch is ready'} (${id})`; kicker = updated ? 'New version' : 'Sketch time';
    title = updated ? 'Your updated sketch is here' : 'Your sketch is ready!';
    pre = 'Take a look and tell me what you think.';
    body = mP_(`${updated ? 'I made the changes you asked for' : 'Here is the first look at your commission'} (<b>${esc(id)}</b>). Open it, then tap <b>Approve sketch</b> or tell me what to change. You can add pictures with your marks too.`) +
      `<div style="margin:4px 0 14px">${mBtn_(track, 'See my sketch and reply')}${mBtn_(String(get('Sketch link')), 'Open in Drive', 'ghost')}</div>` +
      mP_(`<span style="color:${MAIL_.soft};font-size:14px">Up to 2 minor changes are included. You can also just reply to this email.</span>`);
  } else if (status === 'Delivered') {
    subject = `${updated ? 'Updated files' : 'Your art is ready'} (${id})`; kicker = updated ? 'Fresh files' : 'All done';
    title = updated ? 'I added updated files' : 'Your art is ready! 🎉';
    pre = 'Your high-resolution files are ready to download.';
    body = mP_(`${updated ? 'New files for' : 'Your finished art for'} <b>${esc(id)}</b> ${updated ? 'are' : 'is'} ready: high-resolution JPEG and PNG.`) +
      `<div style="margin:4px 0 14px">${mBtn_(String(get('Final link')), 'Download my files')}</div>` +
      mP_(`Please download them soon and keep a copy. I'd love to see it if you share it, tag me!`) +
      mP_(`Thank you so much for commissioning me. ♡`) +
      (updated ? '' : `<div style="margin:18px 0 4px;padding:14px 16px;border:2px dashed ${MAIL_.soft};border-radius:14px">` +
        mP_(`<b>Got a minute?</b> If you're happy with your art, a short review helps other people find me. It's completely optional, and you can say no to having it shown on my website.`) +
        mBtn_(siteUrl_() + '/?order=' + encodeURIComponent(id) + '&review=1#track', 'Leave a short review', 'ghost') + '</div>');
  } else return;
  sendMail_({
    to: email, name: CONFIG.ARTIST_NAME, replyTo: notifyEmail(), subject: `${CONFIG.ARTIST_NAME}: ${subject}`,
    htmlBody: mailLayout_({ preheader: pre, kicker: kicker, title: title, hi: name, body: body }),
  });
}

/** Public: the client approves the sketch or asks for changes from the website. */
function sketchFeedback(id, email, approve, comment, images) {
  const found = findOrder(String(id || '').trim().toUpperCase());
  if (!found) throw new Error('Order not found');
  const v = found.values, sh = found.sheet, r = found.row;
  const em = String(v[COL['Email'] - 1]).trim().toLowerCase();
  if (!em || em !== String(email || '').trim().toLowerCase()) throw new Error('Order not found');
  if (String(v[COL['Status'] - 1]) !== 'Sketch sent') throw new Error('There is no sketch waiting for feedback on this order');
  const text = String(comment || '').trim().slice(0, 2000);
  if (!approve && !text) throw new Error('Please tell me what to change');
  const stamp = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'd MMM HH:mm');
  let pics = '';
  if (!approve && Array.isArray(images) && images.length) {
    try {
      let folderId = folderIdFromUrl_(v[COL['Client folder'] - 1]);
      const fb = subFolder_(folderId ? DriveApp.getFolderById(folderId) : referencesFolder(), 'Client feedback');
      const urls = images.slice(0, 3).map((im, i) => fb.createFile(Utilities.newBlob(Utilities.base64Decode(String(im.b64 || '')),
        String(im.type || 'image/jpeg'), v[0] + ' feedback ' + stamp + ' ' + (i + 1) + '.jpg')).getUrl());
      pics = ' (pictures: ' + urls.join(' , ') + ')';
    } catch (err) { Logger.log('Feedback pictures: ' + err.message); }
  }
  const note = `[${stamp}] ${approve ? 'Sketch APPROVED' : 'Changes asked'}${text ? ': ' + text : ''}${pics}`;
  ensureColumns_(sh);
  const prev = String(v[COL['Client feedback'] - 1] || '');
  sh.getRange(r, COL['Client feedback']).setValue(prev ? prev + '\n' + note : note);
  const newStatus = approve ? 'Coloring' : 'Sketching';
  sh.getRange(r, COL['Status']).setValue(newStatus);
  sh.getRange(r, COL['Last emailed']).setValue(newStatus); // no email back to the client for this
  notify(`${approve ? 'Sketch approved' : 'Sketch changes asked'}: ${v[0]} (${v[COL['Client'] - 1]})`, String(v[0]),
    { 'Client': v[COL['Client'] - 1], 'Commission': v[COL['Commission'] - 1], 'Details': note }, em);
  return { status: newStatus };
}

/* ---------------------------------------------------------------- web copies of big portfolio files */

/** Makes a JPG copy of any portfolio image over ~9.5 MB, in "Web copies (auto)" next to it, so it can be used online. */
function makeWebPreviews_(started) {
  if (!CONFIG.PORTFOLIO_FOLDER_ID) return;
  const props = PropertiesService.getScriptProperties();
  let root;
  try { root = DriveApp.getFolderById(CONFIG.PORTFOLIO_FOLDER_ID); } catch (err) { return; }
  const stack = [root];
  while (stack.length) {
    const folder = stack.pop();
    if (folder.getName() === 'Web copies (auto)') continue;
    const subs = folder.getFolders(); while (subs.hasNext()) stack.push(subs.next());
    const files = folder.getFiles();
    while (files.hasNext()) {
      if (Date.now() - started > 270000) return;
      const f = files.next();
      if (f.getSize() <= PREVIEW_MAX_BYTES_ || String(f.getMimeType()).indexOf('image/') !== 0) continue;
      const key = 'pv:' + f.getId() + ':' + f.getLastUpdated().getTime();
      if (props.getProperty(key)) continue;
      const blob = webCopy_(f);
      const outName = f.getName().replace(/\.[^.]+$/, '') + ' (web).jpg';
      if (blob) {
        const out = subFolder_(folder, 'Web copies (auto)');
        const old = out.getFilesByName(outName); while (old.hasNext()) old.next().setTrashed(true);
        out.createFile(blob.setName(outName));
        props.setProperty(key, 'ok');
      } else {
        props.setProperty(key, 'failed');
      }
    }
  }
}

function webCopy_(file) {
  const token = ScriptApp.getOAuthToken(), id = file.getId();
  const tries = [
    () => { // Drive's own large preview image
      const meta = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id + '?fields=thumbnailLink',
        { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
      const link = meta.getResponseCode() === 200 && JSON.parse(meta.getContentText()).thumbnailLink;
      if (!link) return null;
      const r = UrlFetchApp.fetch(link.replace(/=s\d+$/, '') + '=s2400', { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
      return r.getResponseCode() === 200 ? r.getBlob() : null;
    },
    () => { // same image, other address
      const r = UrlFetchApp.fetch('https://drive.google.com/thumbnail?sz=w2400&id=' + id,
        { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
      return r.getResponseCode() === 200 && String(r.getHeaders()['Content-Type'] || '').indexOf('image/') === 0 ? r.getBlob() : null;
    },
    () => file.getBlob().getAs('image/jpeg'), // full size, converted to JPG
  ];
  for (const t of tries) {
    try {
      const b = t();
      if (b && b.getBytes().length > 20000 && b.getBytes().length <= PREVIEW_MAX_BYTES_) return b.getAs('image/jpeg');
    } catch (err) { Logger.log('Web copy of ' + file.getName() + ': ' + err.message); }
  }
  return null;
}

/** Everything the loader can call. */
/* ---------------------------------------------------------------- phone admin page (studio-mz7q4x.html) */

/** The secret key in your private admin link. Made once, then emailed to you. */
function adminKey_() {
  const props = PropertiesService.getScriptProperties();
  let k = props.getProperty('ADMIN_KEY');
  if (k && props.getProperty('ADMIN_LINK_V') !== '3') { props.deleteProperty('ADMIN_PIN_HASH'); k = null; } // new page address: send a fresh link
  if (!k) {
    props.setProperty('ADMIN_LINK_V', '3');
    k = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
    props.setProperty('ADMIN_KEY', k);
    sendAdminLink_(k);
  }
  return k;
}

function sendAdminLink_(k) {
  const link = (CONFIG.SITE_URL || 'https://commission.mewzu.com') + '/studio-mz7q4x.html#k=' + k;
  sendMail_({
    to: notifyEmail(), name: CONFIG.ARTIST_NAME, subject: CONFIG.ARTIST_NAME + ': your private order manager link',
    htmlBody: mailLayout_({ kicker: 'Just for you', title: 'Your order manager', footer: 'Only you get this email. Keep the link private.',
      body: mP_('Open this on your phone to manage orders without Google Sheets.') + mBtn_(link, 'Open my order manager') +
        mInfo_([['First time', 'Choose a 6 to 8 digit PIN'], ['Tip', 'Browser menu > Add to Home screen'], ['Link leaked?', 'Delete ADMIN_KEY in Script Properties for a new one']]) }),
  });
}

/** Run once from the Apps Script editor if your admin link ever leaks: the old link stops working and a new one is emailed. */
function newAdminLink() {
  PropertiesService.getScriptProperties().deleteProperty('ADMIN_KEY');
  adminKey_();
}

/** auth is "linkKey|PIN". The link key comes from your private email; the PIN is one only you know. */
function checkAdmin_(auth, allowNoPin) {
  const props = PropertiesService.getScriptProperties();
  const k = props.getProperty('ADMIN_KEY');
  const parts = String(auth || '').split('|'), key = parts[0], pin = parts[1] || '';
  if (!k || key !== k) throw new Error('This admin link is not valid. Open the newest link from your email.');
  const cache = CacheService.getScriptCache();
  const fails = parseInt(cache.get('admin_fails') || '0', 10);
  if (fails >= 5) throw new Error('Too many wrong PINs. Try again in 15 minutes.');
  const hash = props.getProperty('ADMIN_PIN_HASH');
  if (!hash) { if (allowNoPin) return; throw new Error('SET_PIN'); }
  if (!pin) throw new Error('NEED_PIN');
  if (pinHash_(pin, k) !== hash) {
    cache.put('admin_fails', String(fails + 1), 900);
    throw new Error(fails + 1 >= 5 ? 'Too many wrong PINs. Try again in 15 minutes.' : 'Wrong PIN');
  }
}

function pinHash_(pin, salt) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + pin, Utilities.Charset.UTF_8));
}

/** First time on the order manager: choose your PIN. To reset it, delete ADMIN_PIN_HASH in Script Properties. */
function adminSetPin(auth, pin) {
  checkAdmin_(auth, true);
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('ADMIN_PIN_HASH')) throw new Error('A PIN is already set');
  pin = String(pin || '');
  if (!/^\d{6,8}$/.test(pin)) throw new Error('Use 6 to 8 digits');
  props.setProperty('ADMIN_PIN_HASH', pinHash_(pin, props.getProperty('ADMIN_KEY')));
  return true;
}

function ordersSheet_() {
  return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')).getSheetByName('Orders');
}

function adminRow_(v, pos) {
  const get = h => v[COL[h] - 1];
  const day = d => d instanceof Date ? Utilities.formatDate(d, CONFIG.TIMEZONE, 'EEE d MMM') : String(d || '');
  const qm = get('Queue month');
  return {
    id: String(v[0]), client: String(get('Client') || ''), email: String(get('Email') || ''), contact: String(get('Contact') || ''),
    commission: String(get('Commission') || ''), details: String(get('Details') || ''), price: get('Est. price (USD)'),
    payment: String(get('Payment') || ''), status: String(get('Status') || ''), notes: String(get('Notes') || ''),
    received: day(get('Received')), sketchDue: day(get('Sketch due')), finalDue: day(get('Final due')),
    month: qm instanceof Date ? monthLabel_(monthKey_(qm)) : '', rush: String(get('Rush') || '') === 'Yes',
    folder: String(get('Client folder') || ''), sketchLink: String(get('Sketch link') || ''), finalLink: String(get('Final link') || ''),
    refs: String(get('Response link') || ''), source: String(get('Source') || ''), position: pos || 0,
    feedback: String(get('Client feedback') || ''), print: String(get('Print') || ''), shipTo: String(get('Ship to') || ''),
  };
}

/** Everything the phone page shows: active orders in work order, then the last finished ones. */
function adminList(key) {
  checkAdmin_(key);
  const sh = ordersSheet_();
  ensureColumns_(sh);
  const vals = sh.getDataRange().getValues();
  const line = queueState_(sh).line;
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    const v = vals[i]; if (!String(v[0] || '')) continue;
    out.push(adminRow_(v, line.findIndex(o => o.id === String(v[0])) + 1));
  }
  return { orders: out, statuses: STATUSES, payments: PAYMENTS, slots: slotsInfo() };
}

/** Runs the same client updates as the 10-minute check, right now, for one order. Returns the fresh row. */
function adminRefresh_(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ordersSheet_();
    clientUpdates_(sh, Date.now(), id);
  } finally { lock.releaseLock(); }
  const f = findOrder(id);
  const line = queueState_(f.sheet).line;
  return adminRow_(f.values, line.findIndex(o => o.id === id) + 1);
}

/** Change Payment, Status or Notes for one order. Client emails go out right away. */
function adminUpdate(key, id, changes) {
  checkAdmin_(key);
  id = String(id || '').toUpperCase();
  const f = findOrder(id);
  if (!f) throw new Error('Order ' + id + ' not found');
  const before = String(f.values[COL['Last emailed'] - 1] || '');
  changes = changes || {};
  if (changes.status != null) {
    if (STATUSES.indexOf(changes.status) === -1) throw new Error('Unknown status');
    f.sheet.getRange(f.row, COL['Status']).setValue(changes.status);
  }
  if (changes.payment != null) f.sheet.getRange(f.row, COL['Payment']).setValue(String(changes.payment).slice(0, 40));
  if (changes.notes != null) f.sheet.getRange(f.row, COL['Notes']).setValue(String(changes.notes).slice(0, 2000));
  SpreadsheetApp.flush();
  const row = adminRefresh_(id);
  return { order: row, emailed: CLIENT_EMAIL_STATUSES_.indexOf(row.status) > -1 && before !== row.status };
}

/** Save a sketch or final file from the phone into the order's Drive folder, then share it and email the client. */
function adminUpload(key, id, kind, name, mime, b64) {
  checkAdmin_(key);
  id = String(id || '').toUpperCase();
  if (kind !== 'Sketch' && kind !== 'Final') throw new Error('Unknown folder');
  const f = findOrder(id);
  if (!f) throw new Error('Order ' + id + ' not found');
  let folderId = folderIdFromUrl_(f.values[COL['Client folder'] - 1]);
  if (!folderId) {
    const folder = clientFilesRoot_().createFolder(id + ' ' + String(f.values[COL['Client'] - 1] || '').slice(0, 60));
    subFolder_(folder, 'Sketch'); subFolder_(folder, 'Final');
    folderId = folder.getId();
    f.sheet.getRange(f.row, COL['Client folder']).setValue(folder.getUrl());
  }
  const sub = subFolder_(DriveApp.getFolderById(folderId), kind);
  const safe = String(name || (kind.toLowerCase() + '.jpg')).replace(/[^\w.\- ]+/g, '_').slice(0, 80);
  sub.createFile(Utilities.newBlob(Utilities.base64Decode(String(b64 || '')), String(mime || 'image/jpeg'), id + ' ' + safe));
  const before = String(f.values[COL['Last emailed'] - 1] || '');
  SpreadsheetApp.flush();
  const row = adminRefresh_(id);
  return { order: row, emailed: before !== row.status || /Sketch sent|Delivered/.test(row.status) };
}

/** Add an order you took outside the website (chat, DM). It gets an order number and the client gets an email with it. */
function adminAdd(key, o) {
  checkAdmin_(key);
  o = o || {};
  const str = (x, max) => String(x == null ? '' : x).trim().slice(0, max || 500);
  const client = str(o.client, 120), email = str(o.email, 200);
  if (!client) throw new Error('Please add the client name');
  if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('That email does not look right');
  const status = STATUSES.indexOf(o.status) > -1 ? o.status : 'Paid';
  const res = appendOrder({
    'Received': new Date(), 'Source': 'Added by me', 'Client': client, 'Email': email, 'Contact': str(o.contact, 170),
    'Commission': str(o.commission, 120), 'Details': str(o.details, 3000), 'Est. price (USD)': o.price === '' || o.price == null ? '' : Number(o.price) || '',
    'Payment': str(o.payment, 40) || (status === 'Waiting for payment' || status === 'New' ? 'Unpaid' : 'Paid'),
    'Status': status, 'Last emailed': status, 'Notes': str(o.notes, 2000),
  });
  if (email) { try { sendOrderNumberEmail_(res.id, client, email); } catch (err) { Logger.log('Order number email: ' + err.message); } }
  return { order: adminRefresh_(res.id), emailed: !!email };
}

function sendOrderNumberEmail_(id, client, email) {
  const track = siteUrl_() + '/?order=' + encodeURIComponent(id) + '#track';
  const body = mP_('Your commission now has its own order number:') + mCode_(id) +
    mP_('Open Track my order and enter this number with this email to see your place in line, your sketch and your finished files. I\'ll also email you here at every step.') +
    mBtn_(track, 'Track my order');
  sendMail_({
    to: email, name: CONFIG.ARTIST_NAME, replyTo: notifyEmail(), subject: `${CONFIG.ARTIST_NAME}: your order number is ${id}`,
    htmlBody: mailLayout_({ preheader: `Your order number is ${id}.`, kicker: 'All set', title: 'Here is your order number', hi: client, body: body }),
  });
}

/* ---------------------------------------------------------------- email design (matches commission.mewzu.com) */

const MAIL_ = {
  bg: '#fbf6ee', paper: '#ffffff', ink: '#221a1b', soft: '#6f5a5f', rose: '#e0607e', rose2: '#c44b69', blush: '#fde8ec', hi: '#ffd37a', line: '#eadde0',
  hand: "'Shantell Sans','Trebuchet MS','Arial Rounded MT Bold',Arial,sans-serif",
  note: "Caveat,'Segoe Print','Bradley Hand','Comic Sans MS',cursive",
  body: "Nunito,'Helvetica Neue',Helvetica,Arial,sans-serif",
};
function siteUrl_() { return String(CONFIG.SITE_URL || ScriptApp.getService().getUrl()).replace(/\/$/, ''); }

/** A chunky outlined button like the website's. kind: 'rose' (default) or 'ghost'. */
function mBtn_(href, label, kind) {
  const ghost = kind === 'ghost', M = MAIL_;
  return `<table role="presentation" cellpadding="0" cellspacing="0" border="0" style="display:inline-table;margin:6px 8px 6px 0"><tr>` +
    `<td style="background:${M.ink};border-radius:16px;padding:0 4px 4px 0"><a href="${esc(href)}" target="_blank" ` +
    `style="display:block;background:${ghost ? M.paper : M.rose};color:${ghost ? M.ink : '#ffffff'};border:2.5px solid ${M.ink};border-radius:14px;` +
    `padding:13px 24px;font:800 16px/1.2 ${M.hand};text-decoration:none;text-align:center;mso-padding-alt:0">${esc(label)}</a></td></tr></table>`;
}
/** The yellow order-number sticker. */
function mCode_(id) {
  const M = MAIL_;
  return `<div style="margin:6px 0 14px"><span style="display:inline-block;background:${M.hi};color:${M.ink};border:2.5px solid ${M.ink};border-radius:14px;` +
    `padding:8px 20px;font:800 30px/1.1 ${M.hand};letter-spacing:.5px">${esc(id)}</span></div>`;
}
/** A soft pink info box with label: value lines. */
function mInfo_(pairs) {
  const M = MAIL_;
  const rows = pairs.filter(p => p && p[1] !== '' && p[1] != null).map(p =>
    `<tr><td style="padding:5px 14px 5px 0;font:700 13px ${M.body};color:${M.soft};text-transform:uppercase;letter-spacing:.04em;vertical-align:top;white-space:nowrap">${esc(p[0])}</td>` +
    `<td style="padding:5px 0;font:700 16px/1.45 ${M.body};color:${M.ink}">${p[2] ? p[1] : esc(p[1])}</td></tr>`).join('');
  return rows ? `<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="background:${M.blush};border-radius:16px;margin:14px 0"><tr><td style="padding:14px 18px">` +
    `<table role="presentation" cellpadding="0" cellspacing="0" border="0">${rows}</table></td></tr></table>` : '';
}
const mP_ = html => `<p style="margin:0 0 14px;font:16px/1.6 ${MAIL_.body};color:${MAIL_.ink}">${html}</p>`;

/** Wraps any content in the MEWZU look: cream page, logo, white card with an ink outline and offset shadow, hand-lettered heading. */
function mailLayout_(o) {
  const M = MAIL_, site = siteUrl_();
  const pre = o.preheader ? `<div style="display:none;max-height:0;overflow:hidden;opacity:0;color:${M.bg}">${esc(o.preheader)}&#8203;&nbsp;&#8203;&nbsp;&#8203;&nbsp;</div>` : '';
  return `<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">` +
    `<meta name="color-scheme" content="light only"><meta name="supported-color-schemes" content="light">` +
    `<link href="https://fonts.googleapis.com/css2?family=Shantell+Sans:wght@700;800&family=Caveat:wght@700&family=Nunito:wght@400;700;800&display=swap" rel="stylesheet">` +
    `<style>@media(max-width:600px){.mz-card{padding:22px 18px!important}.mz-h{font-size:26px!important}a[href]{word-break:break-word}}</style></head>` +
    `<body style="margin:0;padding:0;background:${M.bg}">${pre}` +
    `<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="background:${M.bg}"><tr><td align="center" style="padding:28px 14px 36px">` +
    `<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="max-width:560px">` +
    // logo
    `<tr><td align="center" style="padding:0 0 18px"><a href="${site}" target="_blank"><img src="${site}/assets/logo-full.png" width="46" height="56" alt="${esc(CONFIG.ARTIST_NAME)}" style="display:block;border:0;height:56px;width:auto"></a></td></tr>` +
    // card with offset shadow
    `<tr><td style="background:${M.ink};border-radius:24px;padding:0 6px 6px 0">` +
    `<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="background:${M.paper};border:2.5px solid ${M.ink};border-radius:22px">` +
    `<tr><td class="mz-card" style="padding:30px 30px 26px">` +
    (o.kicker ? `<div style="font:700 22px/1.1 ${M.note};color:${M.rose2};margin:0 0 4px">${esc(o.kicker)}</div>` : '') +
    (o.title ? `<h1 class="mz-h" style="margin:0 0 16px;font:800 30px/1.12 ${M.hand};color:${M.ink}">${esc(o.title)}</h1>` : '') +
    (o.hi ? mP_(`Hi ${esc(o.hi)}!`) : '') + o.body +
    `</td></tr></table></td></tr>` +
    // footer
    `<tr><td align="center" style="padding:22px 10px 0">` +
    `<div style="font:700 24px/1.2 ${M.note};color:${M.ink};margin:0 0 10px">thank you for supporting my art &#9825;</div>` +
    `<div style="font:700 14px ${M.body}"><a href="${site}/#track" style="color:${M.ink};text-decoration:none">Track my order</a>` +
    ` &nbsp;&middot;&nbsp; <a href="${site}/portfolio.html" style="color:${M.ink};text-decoration:none">Portfolio</a>` +
    ` &nbsp;&middot;&nbsp; <a href="${CONFIG.KOFI_URL}" style="color:${M.ink};text-decoration:none">Ko-fi</a></div>` +
    `<div style="font:13px/1.5 ${M.body};color:${M.soft};margin-top:10px">${esc(o.footer || 'Questions? Just reply to this email.')}</div>` +
    `</td></tr></table></td></tr></table></body></html>`;
}

/* ---------------------------------------------------------------- who client emails come from */

/** The address clients see. Set it in Apps Script > Project Settings > Script Properties as SENDER_EMAIL.
 *  Empty = the Google account that runs this script. */
function senderEmail_() {
  return String(PropertiesService.getScriptProperties().getProperty('SENDER_EMAIL') || CONFIG.SENDER_EMAIL || '').trim();
}

/** Sends every email. Client emails go out from SENDER_EMAIL when that address is the script's own account
 *  or a verified Gmail "Send mail as" address; otherwise they go out normally with replies going to SENDER_EMAIL. */
function mailText_(html) {
  return String(html || '')
    .replace(/<(style|head)[\s\S]*?<\/\1>/gi, '')
    .replace(/<a [^>]*href="([^"]+)"[^>]*>([\s\S]*?)<\/a>/gi, (m, h, t) => t.replace(/<[^>]+>/g, '').trim() + ' (' + h + ')')
    .replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|div|tr|h[1-6]|li|table)>/gi, '\n')
    .replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&#39;|&apos;/g, "'").replace(/&quot;/g, '"')
    .replace(/[ \t]+/g, ' ').replace(/ *\n */g, '\n').replace(/\n{3,}/g, '\n\n').trim();
}

function sendMail_(msg) {
  if (msg.htmlBody && !msg.body) msg.body = mailText_(msg.htmlBody);
  const from = senderEmail_();
  const toMe = String(msg.to).toLowerCase() === String(notifyEmail()).toLowerCase();
  if (from && !toMe) {
    msg.replyTo = from;
    msg.name = msg.name || CONFIG.ARTIST_NAME;
    const me = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
    if (from.toLowerCase() !== me) {
      try {
        const aliases = GmailApp.getAliases().map(a => a.toLowerCase());
        if (aliases.indexOf(from.toLowerCase()) > -1) {
          GmailApp.sendEmail(msg.to, msg.subject, msg.body || '', { htmlBody: msg.htmlBody, name: msg.name, replyTo: from, from: from });
          return;
        }
        Logger.log(from + ' is not a "Send mail as" address in Gmail yet; sending normally with Reply-To.');
      } catch (err) { Logger.log('Send as ' + from + ': ' + err.message); }
    }
  }
  MailApp.sendEmail(msg);
}

/** Run once by hand: emails you a test from SENDER_EMAIL and logs which address it really came from. */
function testSender() {
  const from = senderEmail_(), me = Session.getEffectiveUser().getEmail();
  let aliases = [];
  try { aliases = GmailApp.getAliases(); } catch (err) { Logger.log('Gmail permission missing: ' + err.message); }
  const ok = !from || from.toLowerCase() === me.toLowerCase() || aliases.map(a => a.toLowerCase()).indexOf(from.toLowerCase()) > -1;
  Logger.log('Script account: ' + me + ' | SENDER_EMAIL: ' + (from || '(not set)') + ' | Send-as addresses: ' + (aliases.join(', ') || 'none') +
    (ok ? ' | OK: clients will see ' + (from || me) : ' | Not ready: add ' + from + ' under Gmail > Settings > Accounts > Send mail as'));
  sendMail_({ to: from || me, subject: CONFIG.ARTIST_NAME + ': test email', htmlBody: '<p>If this came from ' + esc(from || me) + ', client emails will too.</p>' });
  return ok;
}

/* ---------------------------------------------------------------- card shop (shop.html + studio-mz7q4x-shop.html) */
/*
 * How it works for you:
 *  - Your tracker sheet gets two new tabs the first time the shop is used: "Shop" (your cards) and "Shop orders".
 *  - Add and edit cards from the Shop manager on your phone (or type them straight into the Shop tab).
 *  - A buyer adds cards to the cart on commission.mewzu.com/shop.html, fills in the address and checks out.
 *    The cards are held for them (stock goes down) and they get an email with the total and the PayPal / Ko-fi buttons.
 *  - When they pay with Ko-fi and put the order number (MS-0001) in the note, the order is marked paid by itself.
 *    PayPal: tap "Mark as paid" in the Shop manager.
 *  - Paid: digital cards are emailed right away (their download link). Physical cards: tap "Mark as shipped",
 *    add the courier and tracking number, and the buyer gets an email with them.
 *  - Orders still unpaid after the hold time are cancelled by themselves and the cards go back in stock.
 */

const SHOP_HEADERS = ['Card ID', 'Added', 'Name', 'Type', 'Price (USD)', 'Stock', 'Condition', 'Finish', 'Description',
  'Photo front', 'Photo back', 'Digital file link', 'Show in shop', 'Sold', 'Art', 'Set', 'Card number', 'Language', 'Rarity'];
const SHOP_ORDER_HEADERS = ['Order ID', 'Received', 'Buyer', 'Email', 'Phone', 'Items', 'Subtotal', 'Shipping', 'Total (USD)',
  'Ship to', 'Country', 'Buyer note', 'Payment', 'Status', 'Courier', 'Tracking number', 'Paid via', 'Notes', 'Last emailed', 'Item data'];
const SHOP_STATUSES = ['Waiting for shipping quote', 'Waiting for payment', 'Paid', 'Shipped', 'Delivered', 'Cancelled'];
const SHOP_TYPES = ['Physical', 'Digital', 'Mail']; // Mail: greeting cards, postcards, letters with small extras, sent by post
/* TCGplayer's five conditions. Your own new prints are Near Mint; the others are for older or second-hand cards. */
const SHOP_CONDITIONS = ['Near Mint', 'Lightly Played', 'Moderately Played', 'Heavily Played', 'Damaged'];
const SHOP_FINISHES = ['Regular', 'Holo', 'Reverse holo', 'Foil'];
const SHOP_DEFAULTS = {
  open: true,               // false hides the checkout (the cards still show)
  homeCountry: 'Indonesia', // "home" couriers ship inside this country, "abroad" couriers everywhere else
  shipAbroad: true,         // false: physical cards ship inside homeCountry only (digital cards sell worldwide)
  // The buyer picks one. Prices in RUPIAH per order, shown to buyers in USD at the live exchange rate (shopFx_). Prices checked Dec 2026 for one small card parcel (100 to 500 g); change them in the Shop manager.
  // The buyer picks one. Prices in RUPIAH per order, shown to buyers in USD at the live exchange rate (shopFx_). price = every other country; priceUS / priceUK = the United States / United Kingdom
  // (0 = use price). A courier whose price for a country ends up 0 is not offered there. terms = shown to the buyer.
  // Agent prices: Airway Express quote 22 Dec 2026, 0.5 kg, non-document, door to door, excl. duty & tax.
  couriers: [
    { id: 'local', name: 'Regular courier (JNE / J&T / Pos)', area: 'home', price: 50000, days: '2 to 5 days', on: true,
      terms: 'Tracked. Your cards are packed in a sleeve and top loader.' },
    // Pos Indonesia rate checker (posindonesia.co.id/id/check-tarif) 22 Dec 2026: Pos Ekspor, 500 g, from Tangerang 15111. India: not offered.
    { id: 'pos', name: 'Pos Indonesia (Pos Ekspor)', area: 'abroad', price: 0, priceUS: 532797, priceUK: 491346, rates: { 'Malaysia': 415521, 'Singapore': 354861, 'Philippines': 415521, 'Thailand': 415521, 'Vietnam': 415521, 'Brunei': 415521, 'Japan': 415521, 'South Korea': 415521, 'China': 415521, 'Hong Kong': 415521, 'Taiwan': 415521, 'Australia': 430686, 'New Zealand': 540885, 'Canada': 529764, 'Mexico': 529764, 'Brazil': 768360, 'Ireland': 613677, 'Germany': 613677, 'France': 613677, 'Netherlands': 613677, 'Belgium': 613677, 'Spain': 613677, 'Italy': 613677, 'Portugal': 613677, 'Sweden': 613677, 'Norway': 613677, 'Denmark': 613677, 'Finland': 613677, 'Poland': 613677, 'Switzerland': 613677, 'Austria': 613677, 'United Arab Emirates': 739041, 'Saudi Arabia': 739041 }, days: '5 to 7 business days', daysBy: { 'Malaysia': 'about 4 business days', 'Singapore': 'about 4 business days', 'Philippines': 'about 5 business days', 'Thailand': 'about 4 business days', 'Vietnam': 'about 5 business days', 'Brunei': 'about 5 business days', 'Japan': 'about 5 business days', 'South Korea': 'about 5 business days', 'China': 'about 5 business days', 'Hong Kong': 'about 5 business days', 'Taiwan': 'about 5 business days', 'Australia': 'about 5 business days', 'New Zealand': 'about 5 business days', 'Canada': 'about 7 business days', 'Mexico': 'about 7 business days', 'Brazil': 'about 7 business days', 'Ireland': 'about 5 business days', 'Germany': 'about 5 business days', 'France': 'about 5 business days', 'Netherlands': 'about 5 business days', 'Belgium': 'about 5 business days', 'Spain': 'about 5 business days', 'Italy': 'about 5 business days', 'Portugal': 'about 6 business days', 'Sweden': 'about 5 business days', 'Norway': 'about 5 business days', 'Denmark': 'about 5 business days', 'Finland': 'about 5 business days', 'Poland': 'about 6 business days', 'Switzerland': 'about 5 business days', 'Austria': 'about 5 business days', 'United Arab Emirates': 'about 5 business days', 'Saudi Arabia': 'about 5 business days', 'United States': 'about 7 business days', 'United Kingdom': 'about 6 business days' }, on: true,
      terms: 'Tracked. Import duty and tax are not included: your country may charge them on arrival. No insurance.' },
    { id: 'lion', name: 'Lion Parcel Interpack', area: 'abroad', price: 0, priceUS: 815000, priceUK: 715000, days: 'US 7 to 11, UK 6 to 8 business days', on: true,
      terms: 'Tracked. US and UK only. Import duty and tax are not included: your country may charge them on arrival.' }, // US Rp 815.000, UK Rp 715.000
    { id: 'airwaygo', name: 'Airway Go', area: 'abroad', price: 0, priceUS: 722000, priceUK: 377000, days: '10 to 14 business days', on: true, insurable: true,
      note: 'UK: import tax included up to £135',
      terms: 'Door to door, tracked. Slowest option. UK: import duty and VAT are included for orders up to £135; above that you may pay the rest on arrival. US and other countries: duty and tax are not included and may be charged on arrival.' }, // US Rp 722.000, UK Rp 377.000
    { id: 'aramex', name: 'Aramex', area: 'abroad', price: 0, priceUS: 722000, priceUK: 596000, days: '6 to 12 business days (UK 6 to 7, US 9 to 12)', on: true, insurable: true,
      terms: 'Door to door, tracked. Import duty and tax are not included: your country may charge them on arrival.' }, // US Rp 722.000, UK Rp 596.000
    { id: 'ups', name: 'UPS Express', area: 'abroad', price: 0, priceUS: 942000, priceUK: 814160, days: '3 to 4 business days', on: true, insurable: true,
      terms: 'Door to door, tracked, fast. Import duty and tax are not included: your country may charge them on arrival.' }, // US Rp 942.000, UK Rp 814.160
    // JNE International Express (JNE chat quote 22 Dec 2026, 1 kg from Tangerang, fuel surcharge incl.): US Rp 792.310, UK Rp 919.840, Canada Rp 1.420.600
    { id: 'jne', name: 'JNE International Express', area: 'abroad', price: 0, priceUS: 792310, priceUK: 919840, rates: { 'Canada': 1420600 }, days: '3 to 7 business days', daysBy: { 'United States': '6 to 7 business days', 'United Kingdom': '3 to 4 business days', 'Canada': '3 to 4 business days' }, on: true,
      note: 'New items only, invoice included',
      terms: 'Door to door, tracked. Import duty and tax are not included: your country may charge them on arrival. Needs your full address with postcode and your phone number with country code. No PO boxes or parcel lockers.' },
    // RaySpeed (rayspeed.com simulator + WhatsApp quote 22 Dec 2026), from Tangerang, 1 kg. Insurance by parcel value (Rp): under 1 jt 500, over 1 jt 5.000, over 5 jt 10.000, over 50 jt 20.000.
    // Malaysia: duty and tax included ("all in"). Packing must be a sturdy brown box.
    { id: 'rsexp', name: 'RaySpeed Express', area: 'abroad', price: 0, priceUS: 777620, priceUK: 1088720, rates: { 'Singapore': 110000, 'Philippines': 590455, 'Thailand': 505948, 'Vietnam': 590455, 'Brunei': 505948, 'Japan': 543263, 'South Korea': 769348, 'China': 623380, 'Hong Kong': 505948, 'Taiwan': 1470650, 'India': 1011895, 'Australia': 685305, 'New Zealand': 769348, 'Canada': 927388, 'Mexico': 927388, 'Brazil': 1470650, 'Ireland': 1470650, 'Germany': 1088720, 'France': 1088720, 'Netherlands': 1088720, 'Belgium': 1088720, 'Spain': 1088720, 'Italy': 1088720, 'Portugal': 1470650, 'Sweden': 1088720, 'Norway': 1470650, 'Denmark': 1088720, 'Finland': 1470650, 'Poland': 1470650, 'Switzerland': 1088720, 'Austria': 1088720, 'United Arab Emirates': 774835, 'Saudi Arabia': 826418 }, days: '', daysBy: { 'United States': '4 to 6 business days', 'United Kingdom': '5 to 7 business days', 'Canada': '5 to 7 business days', 'Japan': '3 to 4 business days', 'Australia': '4 to 5 business days', 'Singapore': '1 business day' }, on: true, insurable: true, insTiers: [[1000000, 500], [5000000, 5000], [50000000, 10000], [1e15, 20000]],
      terms: 'Tracked. Import duty and tax are not included: your country may charge them on arrival. No PO boxes.' },
    { id: 'rsreg', name: 'RaySpeed Regular', area: 'abroad', price: 0, priceUS: 670500, rates: { 'Malaysia': 90000, 'Singapore': 70000, 'Thailand': 380000, 'Brunei': 219000, 'Japan': 425000, 'South Korea': 134000, 'China': 261000, 'Hong Kong': 180000, 'Taiwan': 75000, 'Australia': 405000, 'United Arab Emirates': 257500, 'Saudi Arabia': 290000 }, days: '', daysBy: { 'United States': '11 to 14 business days', 'Japan': '3 to 5 business days', 'Australia': '11 to 12 business days', 'Singapore': '2 to 3 business days', 'Malaysia': '2 to 6 business days' }, on: true, insurable: true, insTiers: [[1000000, 500], [5000000, 5000], [50000000, 10000], [1e15, 20000]],
      noteBy: { 'Malaysia': 'Import tax included' },
      terms: 'Tracked. Malaysia: import duty and tax are included. Other countries: duty and tax are not included and may be charged on arrival. No PO boxes.' },
    // DHL Express: US / UK from the Airway Express agent quote; other countries from DHL Indonesia's Service & Rate Guide 2026 (0.5 kg non-document, by zone) x1.17 for fuel surcharge and VAT.
    { id: 'dhl', name: 'DHL Express', area: 'abroad', price: 0, priceUS: 1158000, priceUK: 1405000, rates: { 'Singapore': 1051000, 'Malaysia': 1075000, 'Philippines': 1075000, 'Thailand': 1075000, 'Vietnam': 1075000, 'Brunei': 1075000, 'Hong Kong': 1075000, 'Japan': 1215000, 'China': 1215000, 'South Korea': 1425000, 'Taiwan': 1425000, 'Australia': 1425000, 'New Zealand': 1425000, 'India': 1705000, 'Canada': 1612000, 'Mexico': 1612000, 'Brazil': 2682000, 'Ireland': 1961000, 'Germany': 1961000, 'France': 1961000, 'Netherlands': 1961000, 'Belgium': 1961000, 'Spain': 1961000, 'Italy': 1961000, 'Portugal': 1961000, 'Sweden': 1961000, 'Norway': 1961000, 'Denmark': 1961000, 'Finland': 1961000, 'Poland': 1961000, 'Switzerland': 1961000, 'Austria': 1961000, 'United Arab Emirates': 1705000, 'Saudi Arabia': 1705000 }, days: '3 to 4 business days', on: true, insurable: true,
      terms: 'Door to door, tracked, fastest. Import duty and tax are not included: your country may charge them on arrival.' },
    // DHL "Documents" rate: UK from DHL's own quote (Rp 859.883 incl. VAT, 0.3 kg); other countries from the 2026 rate guide (0.5 kg documents, by zone) x1.17.
    { id: 'dhldoc', name: 'DHL Express envelope (paper only)', area: 'abroad', price: 0, priceUK: 859883, rates: { 'Singapore': 468000, 'Malaysia': 614000, 'Philippines': 614000, 'Thailand': 614000, 'Vietnam': 614000, 'Brunei': 614000, 'Hong Kong': 614000, 'Japan': 640000, 'China': 640000, 'South Korea': 713000, 'Taiwan': 713000, 'Australia': 713000, 'New Zealand': 713000, 'India': 848000, 'Canada': 835000, 'Mexico': 835000, 'Brazil': 1275000, 'Ireland': 859000, 'Germany': 859000, 'France': 859000, 'Netherlands': 859000, 'Belgium': 859000, 'Spain': 859000, 'Italy': 859000, 'Portugal': 859000, 'Sweden': 859000, 'Norway': 859000, 'Denmark': 859000, 'Finland': 859000, 'Poland': 859000, 'Switzerland': 859000, 'Austria': 859000, 'United Arab Emirates': 848000, 'Saudi Arabia': 848000 }, days: '2 to 5 business days', on: true, paper: true,
      note: 'Flat paper items only',
      terms: 'Cheaper DHL document rate, for flat paper items. If DHL classes the contents as goods, the parcel can be delayed, re-charged or returned. Import duty and tax are not included.' },
  ],
  insureOver: 100,          // cards worth this much (USD, physical only) get insurance added automatically on insurable couriers; 0 = off
  insurance: 250000,        // optional shipping insurance, RUPIAH per order, offered for couriers marked insurable (agent: Rp 250.000)
  shippingTerms: 'Delivery times are business days and do not count weekends, public holidays or customs clearance. Import duty, tax and customs fees are paid by you unless the option says otherwise. I declare the real price of your order on the customs form, as the law requires. Without insurance, a lost or damaged parcel can only be claimed up to the courier\'s standard limit.',
  priceCurrency: 'IDR',     // courier and insurance prices are in Rupiah (settings saved before this were USD)
  fxFallback: 18400,        // Rp per $1 used only if the live rate can't be fetched and none was fetched before
  ratesVersion: '2026-12-22', // bump when the default courier prices change: older saved prices are then replaced by these
  fxManual: 17600,          // fixed Rp per $1 (MEWZU's PayPal rate); 0 = follow the live rate
  fxMarkup: 3,              // % added on top of the live rate's dollar prices (e.g. 3 for PayPal conversion fees)
  freeOver: 0,              // free shipping when the cards cost at least this much (0 = never)
  quoteOther: true,         // countries other than home / US / UK: no fixed price, MEWZU emails a shipping quote first
  quoteNote: 'I\'ll email you the shipping cost within a few hours, during my working hours. Please don\'t pay until you get it.',
  bundleQty: 3,             // digital bundle: any bundleQty digital cards cost bundlePrice together (0 = off)
  bundlePrice: 10,
  quoteOverCards: 6,         // more physical cards than this in one order: shipping by email quote, so you can weigh the parcel (0 = off)
  holdDays: 3,              // unpaid orders are cancelled after this many days and the cards go back in stock
  shipDays: '3 to 5 business days', // what buyers are told about when you ship
  payNote: '',              // extra payment info in the payment email, e.g. a bank account for local buyers
};

function shopSettings_() {
  let s = {};
  try { s = JSON.parse(PropertiesService.getScriptProperties().getProperty('SHOP_SETTINGS') || '{}'); } catch (err) { s = {}; }
  if (s.couriers && s.priceCurrency !== 'IDR') { // saved before prices moved to Rupiah: those were USD at about Rp 16.600
    const k = 16600, x = v => Math.round((Number(v) || 0) * k);
    s.couriers = s.couriers.map(c => {
      const o = Object.assign({}, c);
      ['price', 'priceUS', 'priceUK'].forEach(k => { if (c[k] != null) o[k] = x(c[k]); });
      if (c.rates) o.rates = Object.fromEntries(Object.entries(c.rates).map(([n, v]) => [n, x(v)]));
      return o;
    });
    if (s.insurance != null) s.insurance = x(s.insurance);
  }
  if (s.couriers || s.insurance != null) s.priceCurrency = 'IDR';
  if (s.couriers && s.ratesVersion !== SHOP_DEFAULTS.ratesVersion) { // new courier price lists: keep on/off and wording, take the new prices
    s.couriers = s.couriers.map(c => { const o = Object.assign({}, c); ['price', 'priceUS', 'priceUK', 'rates', 'days'].forEach(k => delete o[k]); return o; });
    s.ratesVersion = SHOP_DEFAULTS.ratesVersion;
  }
  s = Object.assign({}, SHOP_DEFAULTS, s);
  s.couriers = SHOP_DEFAULTS.couriers.map(d => Object.assign({}, d, (s.couriers || []).find(c => c.id === d.id) || {}));
  return s;
}

/** Today's Rupiah per US dollar: live from frankfurter.dev (central-bank rates), cached 6 hours; falls back to the last good rate. */
let SHOP_FX_MEMO_ = null; // one lookup per script run, so a page load doesn't hit the cache for every price
function shopFx_(s) {
  const manual = Number((s || shopSettings_()).fxManual) || 0;
  if (manual > 1000) return { rate: manual, date: '', live: false, manual: true };
  if (SHOP_FX_MEMO_ && Date.now() - SHOP_FX_MEMO_.at < 30000) return SHOP_FX_MEMO_.fx;
  const fx = shopFxLookup_(s);
  SHOP_FX_MEMO_ = { fx: fx, at: Date.now() };
  return fx;
}
function shopFxLookup_(s) {
  const cache = CacheService.getScriptCache(), props = PropertiesService.getScriptProperties();
  const hit = cache.get('FX_USD_IDR');
  if (hit) { try { return JSON.parse(hit); } catch (err) {} }
  try {
    const res = UrlFetchApp.fetch('https://api.frankfurter.dev/v2/rates?base=USD&quotes=IDR', { muteHttpExceptions: true });
    if (res.getResponseCode() === 200) {
      const row = [].concat(JSON.parse(res.getContentText()))[0] || {};
      const rate = Number(row.rate);
      if (rate > 1000 && rate < 100000) {
        const fx = { rate: rate, date: String(row.date || ''), live: true };
        cache.put('FX_USD_IDR', JSON.stringify(fx), 21600);
        props.setProperty('FX_LAST', JSON.stringify(fx));
        return fx;
      }
    }
  } catch (err) { console.warn('Exchange rate fetch failed: ' + err); }
  try { const last = JSON.parse(props.getProperty('FX_LAST') || 'null'); if (last && last.rate) return Object.assign(last, { live: false }); } catch (err) {}
  return { rate: Number((s || SHOP_DEFAULTS).fxFallback) || 18400, date: '', live: false };
}
/** Rupiah to whole US dollars (rounded up) at today's rate plus the markup. 0 stays 0. */
function shopUsd_(s, rp) {
  rp = Number(rp) || 0;
  if (rp <= 0) return 0;
  const fx = shopFx_(s), rate = fx.rate / (1 + (Number(s.fxMarkup) || 0) / 100);
  return Math.ceil(rp / rate);
}

/** Insurance for one courier and order: its own value tiers in Rupiah (e.g. RaySpeed), otherwise the flat insurance price. In USD. */
function shopInsUsd_(s, c, cardsUsd) {
  if (!c) return 0;
  if (Array.isArray(c.insTiers) && c.insTiers.length) {
    const valueRp = (Number(cardsUsd) || 0) * shopFx_(s).rate;
    const t = c.insTiers.find(x => valueRp < Number(x[0])) || c.insTiers[c.insTiers.length - 1];
    return shopUsd_(s, t[1]);
  }
  return shopUsd_(s, s.insurance);
}

/** Couriers a buyer can pick for this country (only switched-on ones with a price set). */
function shopCouriersFor_(s, country) {
  const home = String(country || '').trim().toLowerCase() === String(s.homeCountry || '').trim().toLowerCase();
  if (!home && !s.shipAbroad) return [];
  if (shopNeedsQuote_(s, country)) return [];
  return liveCouriers_(s).filter(c => c.on && c.area === (home ? 'home' : 'abroad'))
    .map(c => Object.assign({}, c, { price: shopUsd_(s, shopCourierPrice_(c, country)) }))
    .filter(c => c.price > 0 || c.area === 'home');
}
/** This courier's price for one country from its "Country: price" list, or 0. */
function shopRate_(c, country) {
  const k = String(country || '').trim().toLowerCase(), r = c.rates || {};
  for (const n in r) if (n.toLowerCase() === k) return Number(r[n]) || 0;
  return 0;
}
function shopCourierPrice_(c, country) {
  const own = shopRate_(c, country) || (shopIsUS_(country) ? Number(c.priceUS) : shopIsUK_(country) ? Number(c.priceUK) : 0);
  return own > 0 ? own : Number(c.price) || 0;
}
/** "Japan: 30" lines (or an object) to { Japan: 30 }. */
/** A Rupiah amount typed any way ("532.797", "Rp 532,797", "532797") to a whole number. */
function shopRp_(x, d) {
  if (x == null || x === '') return Number(d) || 0;
  const v = Number(String(x).replace(/[^\d]/g, ''));
  return isFinite(v) ? v : Number(d) || 0;
}
function shopParseRates_(x) {
  if (x && typeof x === 'object') return x;
  const out = {};
  String(x || '').split(/\n|;/).slice(0, 120).forEach(l => {
    const m = l.match(/^\s*([^:=]{2,40}?)\s*[:=]\s*(?:Rp\.?)?\s*([\d.,]+)\s*$/i);
    if (m && shopRp_(m[2]) > 0) out[m[1].trim()] = shopRp_(m[2]);
  });
  return out;
}
/** True when this country gets a shipping quote by email instead of a fixed price. */
function shopNeedsQuote_(s, country) {
  const c = String(country || '').trim();
  return !!(c && s.shipAbroad && s.quoteOther && c.toLowerCase() !== String(s.homeCountry || '').trim().toLowerCase() && !shopIsUS_(c) && !shopIsUK_(c)
    && !liveCouriers_(s).some(x => x.on && x.area === 'abroad' && shopRate_(x, c) > 0));
}
const shopIsUK_ = c => /^(united kingdom|uk|u\.k\.|great britain|britain|england|scotland|wales|northern ireland|inggris)$/i.test(String(c || '').trim());
const shopIsUS_ = c => /^(united states|usa|us|u\.s\.a?\.?|amerika serikat|america)$/i.test(String(c || '').trim());

/** A tab of the tracker with these headers (made if missing; missing headers are added at the end). */
function shopTab_(name, headers) {
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#fde8ec');
    sh.setFrozenRows(1);
    const dv = list => SpreadsheetApp.newDataValidation().requireValueInList(list, true).setAllowInvalid(true).build();
    const col = h => headers.indexOf(h) + 1;
    const rows = sh.getMaxRows() - 1;
    if (name === 'Shop') {
      sh.getRange(2, col('Type'), rows, 1).setDataValidation(dv(SHOP_TYPES));
      sh.getRange(2, col('Condition'), rows, 1).setDataValidation(dv(SHOP_CONDITIONS));
      sh.getRange(2, col('Finish'), rows, 1).setDataValidation(dv(SHOP_FINISHES));
      sh.getRange(2, col('Show in shop'), rows, 1).setDataValidation(dv(['Yes', 'No']));
      sh.setColumnWidth(col('Name'), 200); sh.setColumnWidth(col('Description'), 300);
    } else {
      sh.getRange(2, col('Status'), rows, 1).setDataValidation(dv(SHOP_STATUSES));
      sh.getRange(2, col('Payment'), rows, 1).setDataValidation(dv(PAYMENTS));
      sh.setColumnWidth(col('Items'), 280); sh.setColumnWidth(col('Ship to'), 260);
      sh.hideColumns(col('Item data'));
    }
    return sh;
  }
  const have = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(String);
  const missing = headers.filter(h => have.indexOf(h) === -1);
  if (missing.length) sh.getRange(1, have.filter(String).length + 1, 1, missing.length).setValues([missing]).setFontWeight('bold');
  return sh;
}

/** Every row of a tab as an object by header name, plus its row number. */
function shopRead_(sh) {
  const vals = sh.getDataRange().getValues();
  const head = vals[0].map(String);
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    if (!String(vals[i][0] || '').trim()) continue;
    const o = { _row: i + 1 };
    head.forEach((h, j) => { if (h) o[h] = vals[i][j]; });
    out.push(o);
  }
  return { head: head, rows: out };
}

/** Writes some fields of one row by header name. */
function shopWrite_(sh, head, row, fields) {
  Object.keys(fields).forEach(h => {
    const j = head.indexOf(h);
    if (j > -1) sh.getRange(row, j + 1).setValue(fields[h]);
  });
}

function shopAppend_(sh, head, obj) {
  sh.appendRow(head.map(h => obj[h] == null ? '' : obj[h]));
}

const shopMoney_ = n => '$' + (Math.round(Number(n || 0) * 100) / 100).toFixed(2).replace(/\.00$/, '');
const shopNum_ = (x, def) => { const n = parseFloat(x); return isFinite(n) ? n : def; };

/** A picture cell: a Drive link/id becomes a web thumbnail, an https link stays as it is. */
function shopImg_(cell, size) {
  const s = String(cell || '').trim();
  if (!s) return '';
  const m = s.match(/(?:\/d\/|id=)([\w-]{20,})/) || s.match(/^([\w-]{25,})$/);
  if (m) return 'https://drive.google.com/thumbnail?id=' + m[1] + '&sz=w' + (size || 1000);
  return /^https:\/\//.test(s) ? s : '';
}

function shopCard_(r, withPrivate) {
  const type = SHOP_TYPES.indexOf(String(r['Type'] || '')) > -1 ? String(r['Type']) : 'Physical';
  const stock = r['Stock'] === '' || r['Stock'] == null ? 0 : Math.max(0, parseInt(r['Stock'], 10) || 0);
  const c = {
    id: String(r['Card ID']), name: String(r['Name'] || ''), type: type, price: shopNum_(r['Price (USD)'], 0),
    stock: type === 'Digital' ? null : stock, condition: type === 'Physical' ? String(r['Condition'] || 'Near Mint') : '',
    finish: String(r['Finish'] || ''), description: String(r['Description'] || ''),
    front: shopImg_(r['Photo front']), back: shopImg_(r['Photo back']),
    // Official = a genuine card from the game company; Custom = MEWZU's own art. Only physical cards can be official.
    official: type === 'Physical' && String(r['Art'] || '') === 'Official',
    set: String(r['Set'] || ''), number: String(r['Card number'] || ''), language: String(r['Language'] || ''), rarity: String(r['Rarity'] || ''),
  };
  if (withPrivate) {
    c.file = String(r['Digital file link'] || ''); c.show = String(r['Show in shop'] || 'Yes') !== 'No';
    c.sold = parseInt(r['Sold'], 10) || 0; c.frontRaw = String(r['Photo front'] || ''); c.backRaw = String(r['Photo back'] || '');
  }
  return c;
}

/** Digital bundle discount: every bundleQty digital cards cost bundlePrice (the priciest ones are grouped first). */
function shopBundle_(s, items) {
  const q = parseInt(s.bundleQty, 10) || 0, bp = Number(s.bundlePrice) || 0;
  if (q < 2 || !(bp > 0)) return { discount: 0, groups: 0 };
  const prices = items.filter(i => i.type === 'Digital' && !i.files).map(i => Number(i.price) || 0).sort((a, b) => b - a);
  const groups = Math.floor(prices.length / q);
  const full = prices.slice(0, groups * q).reduce((t, p) => t + p, 0);
  return { discount: Math.max(0, Math.round((full - groups * bp) * 100) / 100), groups: groups };
}

/** Public: a buyer's question about one card. Emails MEWZU only (reply goes straight to the buyer). */
function shopAsk(p) {
  p = p || {};
  const str = (x, max) => String(x == null ? '' : x).trim().slice(0, max);
  const email = str(p.email, 200).toLowerCase(), q = str(p.question, 1500), name = str(p.name, 80);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Please check your email address');
  if (q.length < 3) throw new Error('Please write your question');
  if (String(p.website || '')) return { ok: true }; // bot trap
  const cache = CacheService.getScriptCache();
  const n = parseInt(cache.get('ask_' + email) || '0', 10), all = parseInt(cache.get('ask_all') || '0', 10);
  if (n >= 3 || all >= 30) throw new Error('Thanks! I already have your questions. Please wait for my reply.');
  cache.put('ask_' + email, String(n + 1), 3600); cache.put('ask_all', String(all + 1), 3600);
  const r = shopRead_(shopTab_('Shop', SHOP_HEADERS)).rows.find(x => String(x['Card ID']) === str(p.id, 40));
  if (!r) throw new Error('This card is no longer in the shop.');
  const c = shopCard_(r, false);
  const about = [c.official ? 'Official' : c.type === 'Physical' ? 'Custom' : c.type, c.language, c.set, c.number, c.condition].filter(Boolean).join(' · ');
  sendMail_({ to: notifyEmail(), replyTo: email, subject: `Question about ${c.name} (${c.id})`,
    htmlBody: mailLayout_({ kicker: 'For you', title: 'A buyer has a question', footer: 'Reply to this email to answer them directly.',
      body: mInfo_([['Card', esc(c.name) + ' · ' + shopMoney_(c.price), true], ['Details', about], ['From', esc(name ? name + ' · ' + email : email), true]]) +
        mP_('<b>Question:</b><br>' + esc(q).replace(/\n/g, '<br>')) }) });
  return { ok: true };
}

/** Public: the cards for the shop page. gachaToken: the visitor's own gacha draw, if they have one. */
function shopList(gachaToken) {
  let gacha = null;
  try { gacha = gachaInfo(gachaToken); } catch (err) { Logger.log('Gacha: ' + err.message); } // never blocks the shop
  const s = shopSettings_();
  const cards = shopRead_(shopTab_('Shop', SHOP_HEADERS)).rows
    .filter(r => String(r['Show in shop'] || 'Yes') !== 'No' && String(r['Name'] || '').trim())
    .map(r => shopCard_(r, false));
  return {
    open: !!s.open, cards: cards, conditions: SHOP_CONDITIONS, gacha: gacha,
    shipping: { homeCountry: s.homeCountry, shipAbroad: !!s.shipAbroad, freeOver: s.freeOver, shipDays: s.shipDays,
      couriers: liveCouriers_(s).filter(c => c.on && (c.area === 'home' ? true : s.shipAbroad && (c.price > 0 || c.priceUS > 0 || c.priceUK > 0 || Object.keys(c.rates || {}).length)))
        .map(c => ({ id: c.id, name: c.name, area: c.area, price: shopUsd_(s, c.price), priceUS: shopUsd_(s, c.priceUS), priceUK: shopUsd_(s, c.priceUK),
          days: c.days, daysBy: c.daysBy || {}, noteBy: c.noteBy || {}, insTiers: (c.insTiers || []).map(t => [Number(t[0]) >= 1e14 ? 1e9 : Math.floor(Number(t[0]) / shopFx_(s).rate), shopUsd_(s, t[1])]), terms: c.terms || '', note: c.note || '', paper: !!c.paper, insurable: !!c.insurable, rates: Object.fromEntries(Object.entries(c.rates || {}).map(([n, v]) => [n, shopUsd_(s, v)])) })), insurance: shopUsd_(s, s.insurance), fx: shopFx_(s), insureOver: Number(s.insureOver) || 0, terms: s.shippingTerms,
      quoteOther: !!(s.shipAbroad && s.quoteOther), quoteNote: s.quoteNote || '' },
    holdDays: s.holdDays, bundleQty: parseInt(s.bundleQty, 10) || 0, bundlePrice: Number(s.bundlePrice) || 0, quoteOverCards: parseInt(s.quoteOverCards, 10) || 0,
  };
}

/** The courier and its price. Free shipping (freeOver) is for home deliveries only. */
function shopShipping_(s, subtotal, country, hasPhysical, courierId) {
  if (!hasPhysical) return { price: 0, courier: null };
  if (shopNeedsQuote_(s, country)) return { price: 0, courier: null, quote: true };
  const list = shopCouriersFor_(s, country);
  if (!list.length) throw new Error('Physical cards only ship locally for now. Digital cards are available everywhere.');
  const c = list.find(x => x.id === courierId) || (list.length === 1 ? list[0] : null);
  if (!c) throw new Error('Please choose a shipping option');
  const free = c.area === 'home' && Number(s.freeOver) > 0 && subtotal >= Number(s.freeOver);
  return { price: free ? 0 : Number(c.price) || 0, courier: c };
}

/** Public: checkout from the shop page. Holds the cards, saves the order and emails the buyer how to pay. */
function shopCheckout(p) {
  p = p || {};
  const s = shopSettings_();
  if (!s.open) throw new Error('The shop is closed right now. Please check back soon.');
  const str = (x, max) => String(x == null ? '' : x).trim().slice(0, max || 300);
  const name = str(p.name, 120), email = str(p.email, 200).toLowerCase();
  if (!name) throw new Error('Please add your name');
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Please check your email address');
  const want = (Array.isArray(p.items) ? p.items : []).slice(0, 30)
    .map(i => ({ id: str(i && i.id, 40), qty: Math.min(20, Math.max(1, parseInt(i && i.qty, 10) || 1)) }))
    .filter(i => i.id);
  if (!want.length) throw new Error('Your cart is empty');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let order;
  try {
    const sh = shopTab_('Shop', SHOP_HEADERS);
    const data = shopRead_(sh);
    const byId = {}; data.rows.forEach(r => byId[String(r['Card ID'])] = r);
    const items = [];
    want.forEach(w => {
      if (/^GSET-/.test(w.id)) { // the rest of a gacha set: not a row of the Shop tab
        const g = gachaSetItem_(w.id);
        if (!items.some(x => x.id === g.id)) items.push(g);
        return;
      }
      const r = byId[w.id];
      if (!r || String(r['Show in shop'] || 'Yes') === 'No') throw new Error('A card in your cart is no longer for sale. Please refresh the page.');
      const c = shopCard_(r, true);
      const qty = c.type === 'Digital' ? 1 : w.qty;
      if (c.type !== 'Digital' && c.stock < qty) {
        throw new Error(c.stock ? `Only ${c.stock} left of "${c.name}". Please lower the amount.` : `"${c.name}" just sold out. Please remove it from your cart.`);
      }
      const prev = items.find(x => x.id === c.id);
      if (prev) { if (c.type !== 'Digital') { prev.qty += qty; if (c.stock < prev.qty) throw new Error(`Only ${c.stock} left of "${c.name}".`); } return; }
      items.push({ id: c.id, name: c.name, type: c.type, official: c.official, set: c.set, number: c.number, condition: c.condition, finish: c.finish, price: c.price, qty: qty, row: r._row, stock: c.stock, sold: c.sold });
    });
    const hasPhysical = items.some(i => i.type !== 'Digital'); // physical cards and mail both ship
    const a = p.address || {};
    const addr = {
      line1: str(a.line1, 200), line2: str(a.line2, 200), city: str(a.city, 100), region: str(a.region, 100),
      postal: str(a.postal, 30), country: str(a.country, 80),
    };
    const phone = str(p.phone, 40);
    if (hasPhysical && (!addr.line1 || !addr.city || !addr.postal || !addr.country)) throw new Error('Please fill in your full shipping address');
    if (hasPhysical && !phone) throw new Error('Please add a phone number for the courier');
    const bundle = shopBundle_(s, items);
    const subtotal = Math.round((items.reduce((t, i) => t + i.price * i.qty, 0) - bundle.discount) * 100) / 100;
    const physCards = items.filter(i => i.type === 'Physical').reduce((t, i) => t + i.qty, 0);
    const heavy = hasPhysical && parseInt(s.quoteOverCards, 10) > 0 && physCards > parseInt(s.quoteOverCards, 10); // rates assume 0.5-1 kg
    const ship = heavy ? { price: 0, courier: null, quote: true } : shopShipping_(s, subtotal, addr.country, hasPhysical, str(p.courier, 20));
    const physValue = items.filter(i => i.type !== 'Digital').reduce((t, i) => t + i.price * i.qty, 0);
    const mustInsure = Number(s.insureOver) > 0 && physValue >= Number(s.insureOver);
    const insUsd = shopInsUsd_(s, ship.courier, physValue);
    const insured = !!((p.insure || mustInsure) && ship.courier && ship.courier.insurable && insUsd > 0);
    const shipping = Math.round((ship.price + (insured ? insUsd : 0)) * 100) / 100;
    const total = Math.round((subtotal + shipping) * 100) / 100;

    // Hold the cards: stock down, sold up.
    items.filter(i => i.row).forEach(i => {
      const f = { 'Sold': i.sold + i.qty };
      if (i.type !== 'Digital') f['Stock'] = i.stock - i.qty;
      shopWrite_(sh, data.head, i.row, f);
    });

    const props = PropertiesService.getScriptProperties();
    const next = parseInt(props.getProperty('SHOP_NEXT_ID') || '1', 10);
    const id = 'MS-' + String(next).padStart(4, '0');
    props.setProperty('SHOP_NEXT_ID', String(next + 1));
    const osh = shopTab_('Shop orders', SHOP_ORDER_HEADERS);
    const ohead = shopRead_(osh).head;
    const shipTo = hasPhysical ? [name, addr.line1, addr.line2, [addr.city, addr.region, addr.postal].filter(Boolean).join(', '), addr.country].filter(Boolean).join('\n') : '';
    order = {
      'Order ID': id, 'Received': new Date(), 'Buyer': name, 'Email': email, 'Phone': phone,
      'Items': items.map(shopItemLine_).concat(bundle.discount ? [`Digital bundle: ${bundle.groups * s.bundleQty} for ${shopMoney_(bundle.groups * s.bundlePrice)} (-${shopMoney_(bundle.discount)})`] : []).join('\n'), 'Subtotal': subtotal, 'Shipping': ship.quote ? '' : shipping, 'Total (USD)': ship.quote ? '' : total,
      'Ship to': shipTo, 'Country': hasPhysical ? addr.country : '', 'Buyer note': str(p.note, 1000),
      'Courier': ship.courier ? ship.courier.name + (insured ? ' + insurance' : '') : '',
      'Payment': 'Unpaid', 'Status': ship.quote ? 'Waiting for shipping quote' : 'Waiting for payment',
      'Last emailed': ship.quote ? 'Waiting for shipping quote' : 'Waiting for payment',
      'Item data': JSON.stringify(items.map(i => ({ id: i.id, name: i.name, type: i.type, price: i.price, qty: i.qty, files: i.files }))),
    };
    shopAppend_(osh, ohead, order);
  } finally {
    lock.releaseLock();
  }
  const quote = order['Status'] === 'Waiting for shipping quote';
  try { quote ? shopQuoteEmail_(order) : shopPaymentEmail_(order); } catch (err) { Logger.log('Shop payment email: ' + err.message); }
  try {
    sendMail_({ to: notifyEmail(), replyTo: order['Email'], subject: quote ? `Shipping quote needed: shop order ${order['Order ID']} to ${order['Country']}`
        : `New shop order ${order['Order ID']}: ${shopMoney_(order['Total (USD)'])} from ${order['Buyer']}`,
      htmlBody: mailLayout_({ kicker: 'For you', title: 'New shop order', footer: 'Only you get this email.',
        body: mCode_(order['Order ID']) + mInfo_([['Buyer', order['Buyer']], ['Email', order['Email']], ['Items', esc(order['Items']).replace(/\n/g, '<br>'), true],
          ['Shipping', quote ? 'Quote needed' : shopMoney_(order['Shipping'])], ['Total', quote ? shopMoney_(order['Subtotal']) + ' + shipping' : shopMoney_(order['Total (USD)'])], ['Ship to', esc(order['Ship to']).replace(/\n/g, '<br>'), true],
          ['Note', order['Buyer note']]]) + mP_(quote ? '<b>Send the buyer a shipping quote</b> in the Shop manager (To pay tab). They get the payment email once you do.'
            : 'It is waiting for payment. The cards are held for ' + shopSettings_().holdDays + ' days.') }) });
  } catch (err) { Logger.log('Shop notify: ' + err.message); }
  if (quote) return { id: order['Order ID'], subtotal: order['Subtotal'], quote: true };
  return { id: order['Order ID'], subtotal: order['Subtotal'], shipping: order['Shipping'], total: order['Total (USD)'],
    paypal: `https://paypal.me/${CONFIG.PAYPAL_ME}/${order['Total (USD)']}USD`, kofi: CONFIG.KOFI_URL };
}

function shopItemLine_(i) {
  const bits = [i.official ? 'Official' : i.type === 'Physical' ? 'Custom' : i.type, i.official ? [i.set, i.number].filter(Boolean).join(' ') : '', i.type === 'Physical' ? i.condition : '', i.finish && i.finish !== 'Regular' ? i.finish : ''].filter(Boolean).join(', ');
  return `${i.qty} x ${i.name} (${bits}) ${shopMoney_(i.price * i.qty)}`;
}

function shopItems_(o) {
  try { return JSON.parse(o['Item data'] || '[]'); } catch (err) { return []; }
}

function shopItemsHtml_(o) {
  return esc(String(o['Items'] || '')).replace(/\n/g, '<br>');
}

/* ---- buyer emails */

/** Order to a country without a fixed price: tells the buyer a shipping quote is coming and not to pay yet. */
function shopQuoteEmail_(o) {
  const s = shopSettings_(), id = o['Order ID'];
  sendMail_({
    to: o['Email'], name: CONFIG.ARTIST_NAME, subject: `Your ${CONFIG.ARTIST_NAME} shop order ${id}: shipping quote coming soon`,
    htmlBody: mailLayout_({ preheader: `Order ${id}: I'll email your shipping cost soon. Please don't pay yet.`, kicker: 'Order received', title: 'Thank you for your order!', hi: o['Buyer'],
      body: mP_('Thank you for shopping my cards! Here is your order number:') + mCode_(id) +
        mInfo_([['Cards', shopItemsHtml_(o), true], ['Cards total', shopMoney_(o['Subtotal'])], ['Ship to', esc(o['Ship to']).replace(/\n/g, '<br>'), true]]) +
        mP_('<b>' + esc(s.quoteNote || SHOP_DEFAULTS.quoteNote) + '</b>') +
        mP_('Your cards are held for you in the meantime. The next email will have the full total and the payment buttons.') }),
  });
}

function shopPaymentEmail_(o) {
  const s = shopSettings_(), total = o['Total (USD)'], id = o['Order ID'];
  const paypal = `https://paypal.me/${CONFIG.PAYPAL_ME}/${total}USD`;
  const body =
    mP_('Thank you for shopping my cards! Here is your order number:') + mCode_(id) +
    mInfo_([['Cards', shopItemsHtml_(o), true], ['Shipping', o['Ship to'] ? (Number(o['Shipping']) ? shopMoney_(o['Shipping']) : 'Free') + (o['Courier'] ? ' · ' + esc(o['Courier']) : '') : '', true],
      ['Total', shopMoney_(total)], ['Ship to', esc(o['Ship to']).replace(/\n/g, '<br>'), true]]) +
    (o['Ship to'] && String(o['Country']).trim().toLowerCase() !== String(s.homeCountry).trim().toLowerCase()
      ? mP_('<b>Shipping terms:</b> ' + esc([((s.couriers.find(c => String(o['Courier']).indexOf(c.name) === 0) || {}).terms || ''), s.shippingTerms].filter(Boolean).join(' ')) +
        (String(o['Courier']).indexOf('+ insurance') < 0 ? ' <b>Not insured:</b> it ships at your own risk, so if the courier loses or damages it there is no insurance payout.' : '')) : '') +
    mP_(`<b>Please pay ${shopMoney_(total)} within ${esc(s.holdDays)} days</b> and put <b>${esc(id)}</b> in the payment note. ` +
      `Your cards are held for you until then; after that the order is cancelled and they go back in the shop.`) +
    `<div style="margin:4px 0 14px">${mBtn_(paypal, 'Pay ' + shopMoney_(total) + ' with PayPal')}${mBtn_(CONFIG.KOFI_URL, 'Pay with Ko-fi', 'ghost')}</div>` +
    (s.payNote ? mP_(esc(s.payNote).replace(/\n/g, '<br>')) : '') +
    mP_(o['Ship to'] ? `Once your payment arrives I'll pack your cards and ship them within ${esc(s.shipDays)}. You'll get the tracking number by email.`
      : 'Once your payment arrives you\'ll get your download link by email.');
  sendMail_({
    to: o['Email'], name: CONFIG.ARTIST_NAME, subject: `Your ${CONFIG.ARTIST_NAME} shop order ${id}: please pay ${shopMoney_(total)}`,
    htmlBody: mailLayout_({ preheader: `Order ${id}: ${shopMoney_(total)}. Pay to get your cards.`, kicker: 'Order received', title: 'Thank you for your order!', hi: o['Buyer'], body: body }),
  });
}

function shopStatusEmail_(o, status) {
  const id = o['Order ID'], items = shopItems_(o), s = shopSettings_();
  const digital = items.filter(i => i.type === 'Digital');
  let kicker, title, body;
  if (status === 'Paid') {
    const links = shopDigitalLinks_(digital);
    kicker = 'Payment received'; title = 'Thank you, you\'re all paid!';
    body = mP_('Your payment for this order arrived:') + mCode_(id) + mInfo_([['Cards', shopItemsHtml_(o), true], ['Total', shopMoney_(o['Total (USD)'])]]) +
      (links.length ? mP_('<b>Your digital cards</b> are ready to download:') + links.map(l => mBtn_(l.url, 'Download ' + l.name)).join('') + mP_('These files are for your personal use only. Please don\'t resell, share or print them for sale.') : '') +
      (o['Ship to'] ? mP_(`I'll pack your physical cards and ship them within ${esc(s.shipDays)}. You'll get the tracking number by email.`) : '');
  } else if (status === 'Shipped') {
    kicker = 'On the way'; title = 'Your cards are shipped!';
    body = mP_('Your cards are packed and on their way to you:') + mCode_(id) +
      mInfo_([['Courier', o['Courier']], ['Tracking', o['Tracking number']], ['Ship to', esc(o['Ship to']).replace(/\n/g, '<br>'), true]]) +
      mP_('Tracking can take a day to show the first scan. Reply to this email if anything looks wrong.');
  } else if (status === 'Delivered') {
    if (!o['Ship to']) return false; // digital-only orders already got their links with "Paid"
    kicker = 'Delivered'; title = 'Your cards arrived!';
    body = mP_('Your order is marked as delivered. I hope you love your cards! A photo or tag on Instagram would make my day.') + mCode_(id);
  } else if (status === 'Cancelled') {
    kicker = 'Order cancelled'; title = 'Your order was cancelled';
    body = mP_(o['Payment'] === 'Paid' ? 'This order was cancelled. I\'ll be in touch about your refund.' :
      'This order was cancelled because the payment did not arrive in time, so the cards went back in the shop. You are welcome to order again anytime!') + mCode_(id);
  } else return false;
  sendMail_({
    to: o['Email'], name: CONFIG.ARTIST_NAME, subject: `${CONFIG.ARTIST_NAME} shop order ${id}: ${title.replace(/!$/, '')}`,
    htmlBody: mailLayout_({ preheader: `${id}: ${status}`, kicker: kicker, title: title, hi: o['Buyer'], body: body }),
  });
  return true;
}

/** Download links for paid digital cards; a Drive file link is opened to "anyone with the link" so the buyer can get it. */
function shopDigitalLinks_(digital) {
  if (!digital.length) return [];
  const rows = shopRead_(shopTab_('Shop', SHOP_HEADERS)).rows;
  const list = [];
  digital.forEach(i => { if (i.files) i.files.forEach(f => list.push(f)); else list.push(i); });
  return list.map(i => {
    if (i.url) { shopShare_(i.url); return { name: i.name, url: i.url }; }
    const r = rows.find(x => String(x['Card ID']) === i.id);
    const url = r ? String(r['Digital file link'] || '').trim() : '';
    if (!/^https:\/\//.test(url)) return null;
    shopShare_(url);
    return { name: i.name, url: url };
  }).filter(Boolean);
}

/** Opens a Drive file to "anyone with the link". */
function shopShare_(url) {
  const m = String(url).match(/(?:\/d\/|id=)([\w-]{20,})/);
  if (m) { try { DriveApp.getFileById(m[1]).setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (err) { /* a folder or not yours */ } }
}

/* ---- order changes (admin page, Ko-fi, auto-cancel) */

function shopFindOrder_(id) {
  const sh = shopTab_('Shop orders', SHOP_ORDER_HEADERS);
  const data = shopRead_(sh);
  const o = data.rows.find(r => String(r['Order ID']).toUpperCase() === String(id || '').toUpperCase());
  return o ? { sheet: sh, head: data.head, order: o } : null;
}

/** Puts the cards of a cancelled order back in stock. */
function shopRestock_(o) {
  const sh = shopTab_('Shop', SHOP_HEADERS);
  const data = shopRead_(sh);
  shopItems_(o).forEach(i => {
    const r = data.rows.find(x => String(x['Card ID']) === i.id);
    if (!r) return;
    const f = { 'Sold': Math.max(0, (parseInt(r['Sold'], 10) || 0) - i.qty) };
    if (i.type !== 'Digital') f['Stock'] = (parseInt(r['Stock'], 10) || 0) + i.qty;
    shopWrite_(sh, data.head, r._row, f);
  });
}

/** Applies changes to one shop order and emails the buyer once per new status. Returns the fresh order. */
function shopChange_(id, ch) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let f, emailed = false;
  try {
    f = shopFindOrder_(id);
    if (!f) throw new Error('Shop order ' + id + ' not found');
    const o = f.order, before = String(o['Status']);
    const set = {};
    if (ch.courier != null) set['Courier'] = String(ch.courier).slice(0, 60);
    if (ch.tracking != null) set['Tracking number'] = String(ch.tracking).slice(0, 80);
    if (ch.notes != null) set['Notes'] = String(ch.notes).slice(0, 2000);
    if (ch.paidVia != null) set['Paid via'] = String(ch.paidVia).slice(0, 40);
    if (ch.payment != null) { if (PAYMENTS.indexOf(ch.payment) === -1) throw new Error('Unknown payment'); set['Payment'] = ch.payment; }
    let status = ch.status;
    if (ch.quote != null) {
      if (before !== 'Waiting for shipping quote') throw new Error('This order already has its shipping price');
      const q = Math.round(shopNum_(ch.quote, NaN) * 100) / 100;
      if (!(q >= 0)) throw new Error('Please enter the shipping price in USD');
      set['Shipping'] = q;
      set['Total (USD)'] = Math.round((Number(o['Subtotal']) + q) * 100) / 100;
      set['Received'] = new Date(); // the payment hold starts now
      status = 'Waiting for payment';
    }
    if (status != null && SHOP_STATUSES.indexOf(status) === -1) throw new Error('Unknown status');
    if (status === 'Paid') {
      set['Payment'] = 'Paid';
      if (!o['Ship to']) status = 'Delivered'; // digital only: the links go out now, nothing to ship
    }
    if (status === 'Cancelled' && before !== 'Cancelled') shopRestock_(o);
    if (before === 'Cancelled' && status && status !== 'Cancelled') throw new Error('This order was cancelled and its cards went back in stock. Ask the buyer to order again.');
    if (status) set['Status'] = status;
    Object.assign(o, set);
    shopWrite_(f.sheet, f.head, o._row, set);
    const last = String(o['Last emailed'] || '');
    if (status === 'Waiting for payment' && last === 'Waiting for shipping quote' && o['Email']) {
      try { shopPaymentEmail_(o); emailed = true; } catch (err) { Logger.log('Shop email: ' + err.message); }
      shopWrite_(f.sheet, f.head, o._row, { 'Last emailed': status });
      o['Last emailed'] = status;
    } else if (status && status !== last && o['Email']) {
      // A digital-only order that jumps straight to Delivered gets the "Paid" email with its links.
      const mailAs = status === 'Delivered' && !o['Ship to'] ? 'Paid' : status;
      try { emailed = shopStatusEmail_(o, mailAs); } catch (err) { Logger.log('Shop email: ' + err.message); }
      shopWrite_(f.sheet, f.head, o._row, { 'Last emailed': status });
      o['Last emailed'] = status;
    }
  } finally {
    lock.releaseLock();
  }
  return { order: shopAdminOrder_(f.order), emailed: emailed };
}

/** Ko-fi payment with MS-0001 in the note. */
function shopKofiPaid_(id, amount, data) {
  const f = shopFindOrder_(id);
  if (!f) return false;
  shopChange_(id, { status: f.order['Status'] === 'Waiting for payment' ? 'Paid' : null, payment: 'Paid', paidVia: 'Ko-fi',
    notes: [String(f.order['Notes'] || ''), `Ko-fi: ${amount} ${data.currency || ''}${data.from_name ? ' from ' + data.from_name : ''}`].filter(Boolean).join('\n') });
  notify(`Shop payment for ${id}: ${amount} ${data.currency || ''} via Ko-fi`, id, { 'Client': data.from_name || '', 'Amount received': amount, 'Details': data.message || '' }, data.email || '');
  return true;
}

/** Every 10 minutes (from tick): cancels unpaid orders after the hold time and puts their cards back. */
function shopTick_() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SHOP_NEXT_ID')) return; // shop never used yet
  const s = shopSettings_();
  const limit = Date.now() - Math.max(1, Number(s.holdDays) || 3) * 86400000;
  const rows = shopRead_(shopTab_('Shop orders', SHOP_ORDER_HEADERS)).rows;
  rows.filter(o => o['Status'] === 'Waiting for payment' && o['Payment'] !== 'Paid' && o['Received'] instanceof Date && o['Received'].getTime() < limit)
    .forEach(o => { try { shopChange_(String(o['Order ID']), { status: 'Cancelled', notes: [String(o['Notes'] || ''), 'Auto-cancelled: not paid in time'].filter(Boolean).join('\n') }); } catch (err) { Logger.log('Shop auto-cancel: ' + err.message); } });
}

/* ---- Shop manager page */

function shopAdminOrder_(o) {
  const day = d => d instanceof Date ? Utilities.formatDate(d, CONFIG.TIMEZONE, 'EEE d MMM, HH:mm') : String(d || '');
  return {
    id: String(o['Order ID']), received: day(o['Received']), buyer: String(o['Buyer'] || ''), email: String(o['Email'] || ''),
    phone: String(o['Phone'] || ''), items: String(o['Items'] || ''), subtotal: o['Subtotal'], shipping: o['Shipping'], total: o['Total (USD)'],
    shipTo: String(o['Ship to'] || ''), country: String(o['Country'] || ''), note: String(o['Buyer note'] || ''),
    payment: String(o['Payment'] || ''), status: String(o['Status'] || ''), courier: String(o['Courier'] || ''),
    tracking: String(o['Tracking number'] || ''), paidVia: String(o['Paid via'] || ''), notes: String(o['Notes'] || ''),
  };
}

function adminShop(key) {
  checkAdmin_(key);
  const cards = shopRead_(shopTab_('Shop', SHOP_HEADERS)).rows.map(r => shopCard_(r, true));
  const orders = shopRead_(shopTab_('Shop orders', SHOP_ORDER_HEADERS)).rows.slice(-300).map(shopAdminOrder_).reverse();
  const st = shopSettings_();
  return { cards: cards, orders: orders, settings: st, fx: shopFx_(st), live: liveStatus_(st), statuses: SHOP_STATUSES, conditions: SHOP_CONDITIONS, finishes: SHOP_FINISHES, types: SHOP_TYPES };
}

/** Add a card (no id) or change one. */
function adminShopSave(key, c) {
  checkAdmin_(key);
  c = c || {};
  const str = (x, max) => String(x == null ? '' : x).trim().slice(0, max || 300);
  const name = str(c.name, 120);
  if (!name) throw new Error('Please give the card a name');
  const type = SHOP_TYPES.indexOf(c.type) > -1 ? c.type : 'Physical';
  const price = Math.round(shopNum_(c.price, NaN) * 100) / 100;
  if (!(price >= 0)) throw new Error('Please add a price');
  const fields = {
    'Name': name, 'Type': type, 'Price (USD)': price,
    'Stock': type === 'Digital' ? '' : Math.max(0, parseInt(c.stock, 10) || 0),
    'Condition': type !== 'Physical' ? '' : (SHOP_CONDITIONS.indexOf(c.condition) > -1 ? c.condition : 'Near Mint'),
    'Finish': SHOP_FINISHES.indexOf(c.finish) > -1 ? c.finish : 'Regular',
    'Description': str(c.description, 2000), 'Photo front': str(c.front, 500), 'Photo back': str(c.back, 500),
    'Digital file link': type === 'Digital' ? str(c.file, 500) : '', 'Show in shop': c.show === false ? 'No' : 'Yes',
    'Art': type === 'Physical' && c.official ? 'Official' : 'Custom',
  };
  const off = fields['Art'] === 'Official';
  fields['Set'] = off ? str(c.set, 80) : ''; fields['Card number'] = off ? str(c.number, 30) : '';
  fields['Language'] = off && ['ID', 'JP', 'EN'].indexOf(String(c.language || '').toUpperCase()) > -1 ? String(c.language).toUpperCase() : ''; fields['Rarity'] = off ? str(c.rarity, 40) : '';
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = shopTab_('Shop', SHOP_HEADERS);
    const data = shopRead_(sh);
    let id = str(c.id, 40);
    if (id) {
      const r = data.rows.find(x => String(x['Card ID']) === id);
      if (!r) throw new Error('Card ' + id + ' not found');
      shopWrite_(sh, data.head, r._row, fields);
    } else {
      const props = PropertiesService.getScriptProperties();
      const next = parseInt(props.getProperty('SHOP_CARD_NEXT') || '1', 10);
      id = 'C-' + String(next).padStart(3, '0');
      props.setProperty('SHOP_CARD_NEXT', String(next + 1));
      shopAppend_(sh, data.head, Object.assign({ 'Card ID': id, 'Added': new Date(), 'Sold': 0 }, fields));
    }
    SpreadsheetApp.flush();
    const r = shopRead_(sh).rows.find(x => String(x['Card ID']) === id);
    return shopCard_(r, true);
  } finally {
    lock.releaseLock();
  }
}

function adminShopDelete(key, id) {
  checkAdmin_(key);
  const sh = shopTab_('Shop', SHOP_HEADERS);
  const r = shopRead_(sh).rows.find(x => String(x['Card ID']) === String(id));
  if (!r) throw new Error('Card not found');
  sh.deleteRow(r._row);
  return true;
}

/** Saves a card photo (kind "photo", shared so the shop can show it) or a digital file (kind "file", shared only when someone pays). */
function adminShopUpload(key, kind, name, mime, b64) {
  checkAdmin_(key);
  const props = PropertiesService.getScriptProperties();
  let root;
  try { root = DriveApp.getFolderById(props.getProperty('SHOP_FOLDER_ID')); } catch (err) { root = null; }
  if (!root) { root = DriveApp.createFolder(CONFIG.ARTIST_NAME + ' shop'); props.setProperty('SHOP_FOLDER_ID', root.getId()); }
  const folder = subFolder_(root, kind === 'file' ? 'Digital files' : 'Photos');
  const safe = String(name || 'card.jpg').replace(/[^\w.\- ]+/g, '_').slice(0, 80);
  const file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(String(b64 || '')), String(mime || 'image/jpeg'), safe));
  if (kind !== 'file') file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const url = 'https://drive.google.com/file/d/' + file.getId() + '/view';
  return { url: url, thumb: shopImg_(url, 600) };
}

function adminShopOrder(key, id, changes) {
  checkAdmin_(key);
  return shopChange_(String(id || '').toUpperCase(), changes || {});
}

function adminShopSettings(key, s) {
  checkAdmin_(key);
  s = s || {};
  const cur = shopSettings_();
  const n = (x, d) => Math.max(0, Math.round(shopNum_(x, d) * 100) / 100);
  const next = {
    open: s.open == null ? cur.open : !!s.open,
    shipAbroad: s.shipAbroad == null ? !!cur.shipAbroad : !!s.shipAbroad,
    homeCountry: String(s.homeCountry == null ? cur.homeCountry : s.homeCountry).trim().slice(0, 60) || 'Indonesia',
    couriers: cur.couriers.map(c => {
      const u = (Array.isArray(s.couriers) ? s.couriers : []).find(x => x && x.id === c.id);
      if (!u) return c;
      return { id: c.id, area: c.area, name: String(u.name || c.name).trim().slice(0, 60) || c.name, price: shopRp_(u.price, c.price),
        priceUS: c.area === 'abroad' ? shopRp_(u.priceUS, c.priceUS || 0) : 0, priceUK: c.area === 'abroad' ? shopRp_(u.priceUK, c.priceUK || 0) : 0,
        days: String(u.days == null ? c.days : u.days).trim().slice(0, 60), on: !!u.on,
        terms: String(u.terms == null ? c.terms || '' : u.terms).trim().slice(0, 500),
        note: String(u.note == null ? c.note || '' : u.note).trim().slice(0, 80), paper: !!c.paper,
        rates: c.area !== 'abroad' ? {} : u.rates == null ? c.rates || {} : shopParseRates_(u.rates), insurable: u.insurable == null ? !!c.insurable : !!u.insurable };
    }),
    freeOver: n(s.freeOver, cur.freeOver),
    bundleQty: s.bundleQty == null ? cur.bundleQty : Math.min(10, Math.max(0, parseInt(s.bundleQty, 10) || 0)),
    bundlePrice: n(s.bundlePrice, cur.bundlePrice),
    quoteOverCards: s.quoteOverCards == null ? (cur.quoteOverCards == null ? 6 : cur.quoteOverCards) : Math.min(100, Math.max(0, parseInt(s.quoteOverCards, 10) || 0)),
    holdDays: Math.min(14, Math.max(1, parseInt(s.holdDays, 10) || cur.holdDays)),
    shipDays: String(s.shipDays == null ? cur.shipDays : s.shipDays).trim().slice(0, 60) || SHOP_DEFAULTS.shipDays,
    payNote: String(s.payNote == null ? cur.payNote : s.payNote).slice(0, 600),
    insurance: shopRp_(s.insurance, cur.insurance),
    priceCurrency: 'IDR',
    ratesVersion: SHOP_DEFAULTS.ratesVersion,
    fxMarkup: n(s.fxMarkup, cur.fxMarkup == null ? 3 : cur.fxMarkup),
    fxManual: s.fxManual == null ? (cur.fxManual == null ? 17600 : cur.fxManual) : shopRp_(s.fxManual, 0),
    insureOver: n(s.insureOver, cur.insureOver),
    quoteOther: s.quoteOther == null ? cur.quoteOther !== false : !!s.quoteOther,
    quoteNote: String(s.quoteNote == null ? cur.quoteNote || '' : s.quoteNote).trim().slice(0, 400) || SHOP_DEFAULTS.quoteNote,
    shippingTerms: String(s.shippingTerms == null ? cur.shippingTerms : s.shippingTerms).trim().slice(0, 1500),
  };
  PropertiesService.getScriptProperties().setProperty('SHOP_SETTINGS', JSON.stringify(next));
  return next;
}

/* ---------------------------------------------------------------- live shipping prices (RajaOngkir by Komerce)
 * Once a day this asks RajaOngkir what each courier charges from your postcode to every country in the shop.
 *  - Set up in Shop manager > Settings > Live shipping prices. The API key is kept in Script Properties only
 *    (RAJAONGKIR_KEY): it is never sent back to a page and must never be written in this file (GitHub is public).
 *  - Your own prices in Settings stay the lowest price a buyer can get. A higher live price replaces them,
 *    and a live price fills in countries where you have none. More than double yours: not used, shown to you instead.
 *  - No key, no answer for 8 days, or switched off: the shop uses your own prices, as before.
 * Free plan: 100 checks a day. A daily update is about 37; the rest is for your own checks in the Shop manager.
 */
const LIVE_API = 'https://rajaongkir.komerce.id/api/v1/';
const LIVE_COUNTRIES = ['United States', 'United Kingdom', 'Canada', 'Australia', 'Singapore', 'Malaysia', 'Japan', 'Germany', 'France', 'Netherlands',
  'Philippines', 'Thailand', 'Vietnam', 'Brunei', 'South Korea', 'China', 'Hong Kong', 'Taiwan', 'India', 'New Zealand', 'Mexico', 'Brazil', 'Ireland',
  'Belgium', 'Spain', 'Italy', 'Portugal', 'Sweden', 'Norway', 'Denmark', 'Finland', 'Poland', 'Switzerland', 'Austria', 'United Arab Emirates', 'Saudi Arabia'];
/* Which shop courier a RajaOngkir service belongs to. Other services are listed in the manager but not sold. */
const LIVE_MAP = [['ray', /exp/i, 'rsexp'], ['ray', /reg/i, 'rsreg'], ['lion', /interpack/i, 'lion'], ['pos', /ekspor/i, 'pos'], ['jne', /./, 'jne']];
const LIVE_COURIERS = ['ray:lion:pos:jne', 'ray:lion', 'ray']; // the next one is tried if RajaOngkir refuses a courier
/* Countries whose name can differ: what to search for, and which answer is right. */
const LIVE_NAMES = {
  'United States': ['united states', /^(united states( of america)?|usa|amerika serikat)$/], 'United Kingdom': ['united kingdom', /^(united kingdom|great britain|inggris)\b/],
  'South Korea': ['korea', /^(?!.*(north|democratic|utara)).*(south|republic|selatan)/], 'Hong Kong': ['hong', /hong ?kong/], 'Vietnam': ['viet', /viet ?nam/],
  'Brunei': ['brunei', /brunei/], 'Taiwan': ['taiwan', /taiwan/], 'China': ['china', /^(china|people|tiongkok)(?!.*(hong|macau|macao|taiwan))/],
  'Netherlands': ['netherlands', /^(the )?netherlands?( \(?the\)?)?$/], 'United Arab Emirates': ['arab emirates', /arab emirates/], 'Ireland': ['ireland', /^(?!.*north).*ireland/],
};
const LIVE_DAILY = 85, LIVE_MAX = 98, LIVE_KEEP_DAYS = 8, LIVE_MIN_RP = 30000, LIVE_MAX_RP = 8000000;

function liveProp_(k, d) { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(k) || 'null') || d; } catch (err) { return d; } }
function livePut_(k, v) { PropertiesService.getScriptProperties().setProperty(k, JSON.stringify(v)); if (k !== 'LIVE_USED') LIVE_MEMO_ = null; }
function liveCfg_() { return Object.assign({ on: true, post: '15111', grams: 500 }, liveProp_('LIVE_CFG', {})); }
function liveHasKey_() { return !!PropertiesService.getScriptProperties().getProperty('RAJAONGKIR_KEY'); }
function liveToday_() { return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd'); }
function liveUsed_() { const u = liveProp_('LIVE_USED', {}); return u.day === liveToday_() ? Number(u.n) || 0 : 0; }

/** One request. Returns the data (null = nothing found). err.stop: no point in asking again now; err.courier: courier code refused. */
function liveCall_(path, params, post) {
  const fail = (msg, extra) => { throw Object.assign(new Error(msg), extra); };
  const key = PropertiesService.getScriptProperties().getProperty('RAJAONGKIR_KEY');
  if (!key) fail('Add your RajaOngkir API key first', { stop: true });
  const used = liveUsed_();
  if (used >= LIVE_MAX) fail('Today\'s 100 free checks are used up. Try again tomorrow.', { stop: true });
  livePut_('LIVE_USED', { day: liveToday_(), n: used + 1 });
  const query = Object.keys(params).map(k => k + '=' + encodeURIComponent(params[k])).join('&');
  let res;
  try {
    res = UrlFetchApp.fetch(LIVE_API + path + (post ? '' : '?' + query), Object.assign({ method: post ? 'post' : 'get', headers: { key: key }, muteHttpExceptions: true },
      post ? { payload: params } : {}));
  } catch (err) { fail('RajaOngkir could not be reached. Your own prices are used.', { stop: true }); }
  const code = res.getResponseCode();
  let j = null;
  try { j = JSON.parse(res.getContentText()); } catch (err) { /* not JSON */ }
  const msg = String(j && j.meta && j.meta.message || '').slice(0, 140);
  if (code === 200 && j) return j.data || null;
  if (code === 404) return null;
  if (code === 429 || /limit|quota/i.test(msg)) fail('RajaOngkir says today\'s limit is reached. It continues tomorrow.', { stop: true, limit: true });
  if (code === 401 || code === 403 || /api ?key/i.test(msg)) fail('RajaOngkir did not accept this key. Copy the "Shipping Cost" key again.' + (msg ? ' (' + msg + ')' : ''), { stop: true });
  if (code >= 500 || !j) fail('RajaOngkir has a problem right now (' + code + '). Your own prices are used.', { stop: true });
  fail('RajaOngkir: ' + (msg || 'error ' + code), { courier: post && (code === 422 || /courier|kurir/i.test(msg)) });
}

/** Your area's id at RajaOngkir, looked up once per postcode. */
function liveOrigin_(cfg) {
  const ids = liveProp_('LIVE_IDS', {});
  if (ids.origin && ids.post === cfg.post) return ids.origin;
  const list = [].concat(liveCall_('destination/domestic-destination', { search: cfg.post, limit: 5, offset: 0 }) || []);
  const hit = list.find(x => String(x.zip_code || '') === cfg.post) || list[0];
  if (!hit || !hit.id) throw Object.assign(new Error('RajaOngkir does not know postcode ' + cfg.post), { stop: true });
  livePut_('LIVE_IDS', Object.assign(ids, { origin: String(hit.id), post: cfg.post }));
  return String(hit.id);
}
/** A country's id at RajaOngkir, remembered. '' = RajaOngkir doesn't list it (asked again after 30 days). */
function liveCountryId_(country) {
  const ids = liveProp_('LIVE_IDS', {}), map = ids.c || {}, old = map[country];
  if (old && (!/^no/.test(old) || Date.now() - Number(old.slice(2)) < 30 * 86400000)) return /^no/.test(old) ? '' : old;
  const known = LIVE_NAMES[country], want = country.toLowerCase();
  const rows = [].concat(liveCall_('destination/international-destination', { search: known ? known[0] : country, limit: 20, offset: 0 }) || [])
    .map(x => ({ id: String(x.country_id || x.id || ''), n: String(x.country_name || x.name || '').trim().toLowerCase() })).filter(x => x.id);
  const hit = rows.find(x => x.n === want) || rows.find(x => known ? known[1].test(x.n) : x.n.indexOf(want + ' (') === 0 || x.n.indexOf(want + ',') === 0);
  map[country] = hit ? hit.id : 'no' + Date.now();
  livePut_('LIVE_IDS', Object.assign(liveProp_('LIVE_IDS', {}), { c: map }));
  return hit ? hit.id : '';
}
/** Every courier's answer for one country: [{ id: shop courier or '', name, service, rp, days }]. null = country unknown. */
function liveAsk_(country, grams, cfg) {
  const origin = liveOrigin_(cfg), dest = liveCountryId_(country);
  if (!dest) return null;
  let at = Number(liveProp_('LIVE_META', {}).cour) || 0, data;
  for (;;) {
    try { data = liveCall_('calculate/international-cost', { origin: origin, destination: dest, weight: grams, courier: LIVE_COURIERS[at], price: 'lowest' }, true); break; }
    catch (err) {
      if (!err.courier || at >= LIVE_COURIERS.length - 1) throw err;
      at++;
      livePut_('LIVE_META', Object.assign(liveProp_('LIVE_META', {}), { cour: at }));
    }
  }
  return [].concat(data || []).map(x => {
    const code = String(x.code || '').toLowerCase(), service = String(x.service || '').trim(), cur = String(x.currency || 'IDR').toUpperCase();
    const fx = Number(x.currency_value) || 0, rp = Math.round((Number(x.cost) || 0) * (cur === 'IDR' ? 1 : fx > 1000 ? fx : 0)); // unknown currency: not used
    const n = (String(x.etd || '').match(/\d+/g) || []).map(Number);
    const m = LIVE_MAP.find(r => r[0] === code && r[1].test(service + ' ' + String(x.description || '')));
    return { id: m ? m[2] : '', name: String(x.name || code).slice(0, 40), service: service.slice(0, 40), rp: rp,
      days: n.length > 1 && n[1] !== n[0] ? n[0] + '-' + n[1] : n.length ? String(n[0]) : '' };
  }).filter(x => x.rp >= LIVE_MIN_RP && x.rp <= LIVE_MAX_RP);
}

/** "4-6" to "4 to 6 business days". Short in storage: one script property holds 9 KB at most. */
function liveDays_(d) { return !d ? '' : (/-/.test(d) ? d.replace('-', ' to ') : 'about ' + d) + ' business days'; }

/** Fetches the prices that are due, a few countries per run. Returns how many are still to do. */
function liveRefresh_(max, all) {
  const cfg = liveCfg_(), cache = CacheService.getScriptCache();
  if (!cfg.on || !liveHasKey_()) return 0;
  const saved = liveProp_('LIVE_RATES', {}), day = x => saved[x] && saved[x].g === cfg.grams ? saved[x].at * 1000 : 0;
  const due = LIVE_COUNTRIES.filter(c => Date.now() - day(c) > (all ? 3600000 : 20 * 3600000)).sort((a, b) => day(a) - day(b));
  if (!due.length || cache.get('live_busy')) return due.length;
  cache.put('live_busy', '1', 180);
  const started = Date.now();
  let left = due.length, error = '', limit = false;
  try {
    for (const c of due.slice(0, max)) {
      if (liveUsed_() >= LIVE_DAILY || Date.now() - started > 90000) break;
      try {
        const r = {};
        (liveAsk_(c, cfg.grams, cfg) || []).filter(x => x.id).forEach(x => { if (!r[x.id] || x.rp > r[x.id][0]) r[x.id] = [x.rp, x.days]; });
        saved[c] = { at: Math.floor(Date.now() / 1000), g: cfg.grams, r: r };
        left--;
      } catch (err) { error = err.message; limit = !!err.limit; if (err.stop) break; }
    }
    livePut_('LIVE_RATES', saved);
    livePut_('LIVE_META', Object.assign(liveProp_('LIVE_META', {}), { error: error, limit: limit, tried: Date.now() }));
  } finally { cache.remove('live_busy'); }
  return left;
}
/** Every 10 minutes with the other automatic work; after an error it waits 3 hours before trying again. */
function liveTick_() {
  const m = liveProp_('LIVE_META', {});
  if (m.error && Date.now() - (m.tried || 0) < 3 * 3600000) return;
  if (liveUsed_() < LIVE_DAILY) liveRefresh_(12);
}

/** The live price to use against your own price. use = what buyers pay; state: up, new, kept (yours is higher), check (over double, not used). */
function liveCompare_(rp, mine) {
  if (!(mine > 0)) return { use: rp, state: 'new' };
  if (rp > mine * 2) return { use: mine, state: 'check' };
  return rp > mine ? { use: rp, state: 'up' } : { use: mine, state: rp < mine ? 'kept' : 'same' };
}
let LIVE_MEMO_ = null;
function liveRates_() {
  if (LIVE_MEMO_ && Date.now() - LIVE_MEMO_.at < 30000) return LIVE_MEMO_.r;
  const r = {}, cfg = liveCfg_();
  if (cfg.on && liveHasKey_()) {
    const all = liveProp_('LIVE_RATES', {});
    Object.keys(all).forEach(c => { if (Date.now() - all[c].at * 1000 < LIVE_KEEP_DAYS * 86400000) r[c] = all[c].r || {}; });
  }
  LIVE_MEMO_ = { at: Date.now(), r: r };
  return r;
}
/** The couriers with today's live prices filled in. Your saved settings themselves never change. */
function liveCouriers_(s) {
  const live = liveRates_(), names = Object.keys(live);
  if (!names.length) return s.couriers;
  return s.couriers.map(c => {
    if (c.area !== 'abroad' || !names.some(n => live[n][c.id])) return c;
    const o = Object.assign({}, c, { rates: Object.assign({}, c.rates), daysBy: Object.assign({}, c.daysBy) });
    names.forEach(n => {
      const l = live[n][c.id];
      if (!l) return;
      const mine = shopCourierPrice_(c, n), use = liveCompare_(Number(l[0]), mine).use;
      const key = Object.keys(o.rates).find(k => k.toLowerCase() === n.toLowerCase());
      if (shopIsUS_(n) && !key) o.priceUS = use; else if (shopIsUK_(n) && !key) o.priceUK = use; else o.rates[key || n] = use;
      if (!mine) { // a country you had no price for: the courier's own delivery time, and no "US and UK only"
        if (!o.daysBy[n]) o.daysBy[n] = liveDays_(l[1]) || 'Delivery time not confirmed yet';
        o.terms = String(o.terms || '').replace(/US and UK only\.\s*/i, '');
      }
    });
    return o;
  });
}

/** What the Shop manager shows. Never contains the key itself. */
function liveStatus_(s) {
  const cfg = liveCfg_(), m = liveProp_('LIVE_META', {}), all = liveProp_('LIVE_RATES', {}), rows = [];
  const fresh = LIVE_COUNTRIES.filter(c => all[c] && Date.now() - all[c].at * 1000 < LIVE_KEEP_DAYS * 86400000);
  fresh.forEach(c => Object.keys(all[c].r || {}).forEach(id => {
    const cour = s.couriers.find(x => x.id === id);
    if (!cour) return;
    const mine = shopCourierPrice_(cour, c), rp = Number(all[c].r[id][0]);
    rows.push({ country: c, courier: cour.name, rp: rp, mine: mine, state: liveCompare_(rp, mine).state, on: !!cour.on });
  }));
  const last = fresh.reduce((t, c) => Math.max(t, all[c].at * 1000), 0);
  return { hasKey: liveHasKey_(), on: !!cfg.on, post: cfg.post, grams: cfg.grams, error: m.error || '', used: liveUsed_(), done: fresh.length, total: LIVE_COUNTRIES.length,
    last: last ? Utilities.formatDate(new Date(last), CONFIG.TIMEZONE, 'EEE d MMM, HH:mm') : '', rows: rows };
}

/** Shop manager: op "save" {key, on, post, grams}, "refresh", "check" {country, grams}, "forget" (deletes the key). */
function adminLive(key, op, x) {
  checkAdmin_(key);
  x = x || {};
  const props = PropertiesService.getScriptProperties(), s = shopSettings_();
  const grams = (v, d) => Math.min(30000, Math.max(50, parseInt(v, 10) || d));
  if (op === 'save') {
    const cur = liveCfg_(), k = String(x.key || '').trim(), post = String(x.post == null ? cur.post : x.post).trim();
    if (!/^\d{5}$/.test(post)) throw new Error('Your postcode needs 5 digits');
    if (k && !/^[\w.\-]{10,200}$/.test(k)) throw new Error('That doesn\'t look like an API key. Copy only the key itself.');
    if (k) props.setProperty('RAJAONGKIR_KEY', k);
    livePut_('LIVE_CFG', { on: x.on == null ? cur.on : !!x.on, post: post, grams: grams(x.grams, cur.grams) });
    livePut_('LIVE_META', { error: '' });
    return { live: liveStatus_(s) };
  }
  if (op === 'forget') {
    props.deleteProperty('RAJAONGKIR_KEY');
    LIVE_MEMO_ = null;
    return { live: liveStatus_(s) };
  }
  if (op === 'refresh') {
    const left = liveRefresh_(10, true);
    return { left: left, live: liveStatus_(s) };
  }
  if (op === 'check') {
    let country = String(x.country || '').trim().slice(0, 60);
    if (!country) throw new Error('Type a country first');
    country = shopIsUS_(country) ? 'United States' : shopIsUK_(country) ? 'United Kingdom' : LIVE_COUNTRIES.find(c => c.toLowerCase() === country.toLowerCase()) || country;
    const g = grams(x.grams, liveCfg_().grams), list = liveAsk_(country, g, liveCfg_());
    if (!list) throw new Error('RajaOngkir doesn\'t know "' + country + '". Write the country in English.');
    return { country: country, grams: g, used: liveUsed_(),
      list: list.map(r => ({ name: (s.couriers.find(c => c.id === r.id) || {}).name || r.name + ' ' + r.service, rp: r.rp, usd: shopUsd_(s, r.rp), days: liveDays_(r.days) })).sort((a, b) => a.rp - b.rp) };
  }
  throw new Error('Unknown request');
}

/* ---------------------------------------------------------------- seasonal gacha (free digital card)
 * One round = one season. Visitors draw a random card on gacha.html and get its file by email; the page then
 * offers the cards they are missing as one set, sold through the normal shop checkout (item id GSET-D.token / GSET-P.token).
 * Everything is edited in Shop manager > Gacha. Settings: script property GACHA. Draws: tab "Gacha draws".
 */

const GACHA_HEADERS = ['Token', 'Time', 'Season', 'Name', 'Email', 'Person', 'Card', 'Card name', 'File', 'Past buyer', 'Emailed'];
const GACHA_WHO = ['everyone', 'bonus', 'buyers']; // one draw each / one, and two for past buyers / past buyers only
const GACHA_LOOKS = ['christmas', 'everyday'];
const GACHA_MAIL_RESERVE = 30; // Gmail allows about 100 emails a day: these stay free for order emails
const GACHA_DEFAULTS = {
  on: false, season: 1, look: 'christmas', who: 'buyers', ends: '2026-12-31',
  title: 'Draw a free Eeveelution card',
  text: 'Turn the machine and get one digital card. Nine are on this page, and one is a secret you can only find by luck.',
  setName: 'Eeveelution', priceDigital: 20, physOn: true, pricePhys: 40,
  cards: ['Eevee', 'Vaporeon', 'Jolteon', 'Flareon', 'Espeon', 'Umbreon', 'Leafeon', 'Glaceon', 'Sylveon', 'Secret card']
    .map((n, i) => ({ key: 'c' + (i + 1), name: n, img: '', file: '', secret: i === 9 })),
  secretPct: 10, // chance in % that a draw is a secret card; the other cards share the rest equally
};

function gachaSettings_() {
  let g = {};
  try { g = JSON.parse(PropertiesService.getScriptProperties().getProperty('GACHA') || '{}'); } catch (err) { g = {}; }
  return Object.assign({}, GACHA_DEFAULTS, g);
}

/** 'on', 'ended' (no new draws, but people who drew can still buy their set) or 'off'. */
function gachaState_(g) {
  if (!g.on) return 'off';
  return g.ends && new Date() > new Date(g.ends + 'T23:59:59+07:00') ? 'ended' : 'on';
}

function gachaTab_() {
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
  let sh = ss.getSheetByName('Gacha draws');
  if (!sh) {
    sh = ss.insertSheet('Gacha draws');
    sh.getRange(1, 1, 1, GACHA_HEADERS.length).setValues([GACHA_HEADERS]).setFontWeight('bold').setBackground('#fde8ec');
    sh.setFrozenRows(1);
  }
  return sh;
}

/** The same inbox counts as the same person: a.b+x@gmail.com = ab@gmail.com. */
function gachaPerson_(email) {
  const at = email.lastIndexOf('@');
  let user = email.slice(0, at).toLowerCase().replace(/\+.*$/, ''), host = email.slice(at + 1).toLowerCase();
  if (host === 'googlemail.com') host = 'gmail.com';
  if (host === 'gmail.com') user = user.replace(/\./g, '');
  return user + '@' + host;
}

/** Has this person paid for a commission or shop order, or is their email on your own list? Tips and cancelled orders don't count. */
function gachaIsBuyer_(person) {
  const same = x => { const e = String(x || '').trim(); return e.indexOf('@') > 0 && gachaPerson_(e) === person; };
  const bought = o => o['Payment'] === 'Paid' && ['Cancelled', 'Tip / donation'].indexOf(o['Status']) < 0 && same(o['Email']);
  const list = String(PropertiesService.getScriptProperties().getProperty('GACHA_BUYERS') || '');
  if (list.split(/[\s,;]+/).some(same)) return true;
  if (shopRead_(shopTab_('Shop orders', SHOP_ORDER_HEADERS)).rows.some(bought)) return true;
  return shopRead_(ordersSheet_()).rows.some(bought);
}

/** Everything one person drew this season, found by the token of any of their draws. */
function gachaMine_(g, token, rows) {
  token = String(token || '');
  if (!/^[a-f0-9]{20}$/.test(token)) return null;
  rows = (rows || shopRead_(gachaTab_()).rows).filter(r => Number(r['Season']) === Number(g.season));
  const me = rows.find(r => String(r['Token']) === token);
  if (!me) return null;
  const got = rows.filter(r => r['Person'] === me['Person']).map(r => String(r['Card'])).filter(k => g.cards.some(c => c.key === k));
  return { token: token, got: got };
}

/** The cards as visitors may see them: a secret card stays unnamed and without its picture until this person draws it. */
function gachaCards_(g, got) {
  return g.cards.map(c => c.secret && got.indexOf(c.key) < 0 ? { key: c.key, name: 'Secret card', img: '', secret: true }
    : { key: c.key, name: c.name, img: shopImg_(c.img, 700), secret: !!c.secret });
}

/** One random card this person doesn't have yet. */
function gachaPick_(g, have) {
  const left = g.cards.filter(c => have.indexOf(c.key) < 0), sec = left.filter(c => c.secret), open = left.filter(c => !c.secret);
  const pool = !sec.length ? open : !open.length ? sec : Math.random() * 100 < Number(g.secretPct) ? sec : open;
  return pool[Math.floor(Math.random() * pool.length)];
}

/** Public: the gacha page and the shop banner. Never includes the file links. */
function gachaInfo(token) {
  const g = gachaSettings_(), state = gachaState_(g);
  if (state === 'off') return { state: state, look: g.look };
  const mine = token ? gachaMine_(g, token) : null;
  return {
    state: state, look: g.look, title: g.title, text: g.text, who: g.who, setName: g.setName,
    ends: g.ends ? Utilities.formatDate(new Date(g.ends + 'T12:00:00+07:00'), CONFIG.TIMEZONE, 'd MMMM yyyy') : '',
    priceDigital: g.priceDigital, physOn: !!g.physOn, pricePhys: g.pricePhys,
    secretPct: g.cards.some(c => c.secret) ? g.secretPct : 0, cards: gachaCards_(g, mine ? mine.got : []), mine: mine,
  };
}

/** Public: one draw. Drawing again with the same email returns the card(s) that person already has. */
function gachaDraw(p) {
  p = p || {};
  const g = gachaSettings_(), state = gachaState_(g);
  if (state !== 'on') throw new Error(state === 'ended' ? 'This gacha has ended. Thank you for playing!' : 'The gacha is closed right now.');
  const email = String(p.email || '').trim().slice(0, 200), name = String(p.name || '').trim().slice(0, 80);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Please check your email address');
  if (String(p.website || '')) throw new Error('Please try again'); // bot trap
  const person = gachaPerson_(email);
  const buyer = g.who === 'everyone' ? false : gachaIsBuyer_(person);
  if (g.who === 'buyers' && !buyer) throw new Error('I can\'t find a paid order with this email. Try the email you ordered with, or message me on Instagram @mewzu.id.');
  const limit = Math.min(g.cards.length, g.who === 'bonus' && buyer ? 2 : 1);

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let row = null, mine;
  try {
    const sh = gachaTab_(), data = shopRead_(sh);
    mine = data.rows.filter(r => Number(r['Season']) === Number(g.season) && r['Person'] === person);
    if (mine.length < limit) {
      const c = gachaPick_(g, mine.map(r => String(r['Card'])));
      row = { 'Token': Utilities.getUuid().replace(/-/g, '').slice(0, 20), 'Time': new Date(), 'Season': g.season, 'Name': gachaCell_(name), 'Email': gachaCell_(email), 'Person': gachaCell_(person),
        'Card': c.key, 'Card name': c.name, 'File': c.file, 'Past buyer': g.who === 'everyone' ? '' : buyer ? 'Yes' : 'No', 'Emailed': '' };
      shopAppend_(sh, data.head, row);
      SpreadsheetApp.flush();
      mine.push(row);
    }
  } finally {
    lock.releaseLock();
  }
  const emailed = row ? gachaMail_(g, row) : true;
  const got = mine.map(r => String(r['Card']));
  return { token: String(mine[0]['Token']), got: got, cards: gachaCards_(g, got), isNew: !!row, emailed: emailed, left: limit - mine.length };
}

/** Typed text that starts like a formula is stored as plain text. */
function gachaCell_(s) { return /^[=+\-@]/.test(s) ? "'" + s : s; }

/** Emails one drawn card. Returns false when today's emails are nearly used up: gachaTick_ sends it later. */
function gachaMail_(g, row) {
  if (MailApp.getRemainingDailyQuota() <= GACHA_MAIL_RESERVE) return false;
  let state = 'Yes';
  try {
    const url = String(row['File']), name = String(row['Card name']), site = siteUrl_();
    const n = g.cards.filter(c => !c.secret && c.key !== String(row['Card'])).length, secret = g.cards.some(c => c.secret && c.key === String(row['Card']) && c.name === name);
    shopShare_(url);
    const same = Number(row['Season']) === Number(g.season) && gachaState_(g) !== 'off';
    const link = k => `${site}/shop.html#set=${k}&t=${row['Token']}`;
    sendMail_({
      to: String(row['Email']).replace(/^'/, ''), name: CONFIG.ARTIST_NAME, subject: `Your free card from ${CONFIG.ARTIST_NAME}: ${name}`,
      htmlBody: mailLayout_({ preheader: `You drew ${name}. Your card is ready to download.`, kicker: secret ? 'You found the secret card' : 'You drew', title: name + '!', hi: String(row['Name']).replace(/^'/, ''),
        body: mP_(secret ? 'Lucky you! This card is not for sale anywhere. Here is your file:' : 'Here is your free digital card:') + mBtn_(url, 'Download ' + name) +
          mP_('It is for your personal use only. Please don\'t resell it, share the file or print it for sale.') +
          (same && n > 0 ? mP_(`<b>Want the whole set?</b> The other cards are waiting for you in my shop.`) +
            `<div style="margin:4px 0 14px">${mBtn_(link('digital'), `Digital set, ${shopMoney_(g.priceDigital)}`, 'ghost')}${g.physOn ? mBtn_(link('physical'), `Printed set, ${shopMoney_(g.pricePhys)} + shipping`, 'ghost') : ''}</div>` : '') }),
    });
  } catch (err) { state = 'Failed: ' + String(err.message).slice(0, 120); Logger.log('Gacha email: ' + err.message); }
  const sh = gachaTab_(), data = shopRead_(sh), r = data.rows.find(x => String(x['Token']) === String(row['Token']));
  if (r) shopWrite_(sh, data.head, r._row, { 'Emailed': state });
  return state === 'Yes';
}

/** Every 10 minutes (from tick): sends the cards that had to wait for the next day's emails. */
function gachaTick_() {
  if (!PropertiesService.getScriptProperties().getProperty('GACHA')) return;
  const old = Date.now() - 5 * 60000, g = gachaSettings_();
  shopRead_(gachaTab_()).rows.filter(r => !r['Emailed'] && r['Time'] instanceof Date && r['Time'].getTime() < old).slice(0, 20)
    .forEach(r => gachaMail_(g, r));
}

/** The "complete your set" cart item. Its files are saved with the order, so a later season can't change them. */
function gachaSetItem_(id) {
  const m = String(id).match(/^GSET-([DP])\.([a-f0-9]{20})$/), g = gachaSettings_();
  const mine = m && gachaState_(g) !== 'off' ? gachaMine_(g, m[2]) : null;
  if (!mine) throw new Error('This set offer has ended. Please remove it from your cart.');
  const phys = m[1] === 'P';
  if (phys && !g.physOn) throw new Error('The printed set is not available right now. The digital set is.');
  const sale = g.cards.filter(c => !c.secret); // a secret card is never sold
  const rest = sale.filter(c => mine.got.indexOf(c.key) < 0), have = sale.filter(c => mine.got.indexOf(c.key) > -1).map(c => c.name);
  if (!rest.length) throw new Error('You already have every card of this set.');
  return { id: 'GSET-' + m[1], name: `${g.setName} set: ${rest.length} cards${have.length ? ', without ' + have.join(' and ') : ''}`,
    type: phys ? 'Physical' : 'Digital', official: false, condition: phys ? 'Near Mint' : '', finish: '', price: Number(phys ? g.pricePhys : g.priceDigital) || 0, qty: 1,
    files: phys ? undefined : rest.map(c => ({ name: c.name, url: c.file })) }; // the printed set is print only
}

/* ---- Shop manager > Gacha */

function adminGacha(key) {
  checkAdmin_(key);
  const g = gachaSettings_();
  const rows = shopRead_(gachaTab_()).rows.filter(r => Number(r['Season']) === Number(g.season));
  return {
    settings: g, state: gachaState_(g), buyers: String(PropertiesService.getScriptProperties().getProperty('GACHA_BUYERS') || ''),
    total: rows.length, waiting: rows.filter(r => !r['Emailed']).length, failed: rows.filter(r => /^Failed/.test(String(r['Emailed']))).length,
    draws: rows.slice(-60).reverse().map(r => ({ name: String(r['Name'] || ''), email: String(r['Email'] || ''), card: String(r['Card name'] || ''), emailed: String(r['Emailed'] || ''),
      time: r['Time'] instanceof Date ? Utilities.formatDate(r['Time'], CONFIG.TIMEZONE, 'd MMM, HH:mm') : '' })),
  };
}

function adminGachaSave(key, s) {
  checkAdmin_(key);
  s = s || {};
  const cur = gachaSettings_();
  const str = (x, d, max) => String(x == null ? d : x).trim().slice(0, max);
  const usd = (x, d) => Math.max(0, Math.round(shopNum_(x, d) * 100) / 100);
  const seen = {};
  const cards = (Array.isArray(s.cards) ? s.cards : cur.cards).slice(0, 16).map((c, i) => {
    let k = String(c && c.key || '');
    if (!/^[\w-]{1,12}$/.test(k) || seen[k]) k = 'n' + Date.now().toString(36).slice(-6) + i;
    seen[k] = 1;
    return { key: k, name: str(c.name, '', 60), img: str(c.img, '', 200), file: str(c.file, '', 200), secret: !!c.secret };
  });
  const next = {
    on: s.on == null ? !!cur.on : !!s.on, season: cur.season, look: GACHA_LOOKS.indexOf(s.look) > -1 ? s.look : cur.look,
    who: GACHA_WHO.indexOf(s.who) > -1 ? s.who : cur.who, ends: s.ends == null ? cur.ends : /^\d{4}-\d{2}-\d{2}$/.test(s.ends) ? s.ends : '',
    title: str(s.title, cur.title, 80) || GACHA_DEFAULTS.title, text: str(s.text, cur.text, 400), setName: str(s.setName, cur.setName, 40) || 'Card',
    priceDigital: usd(s.priceDigital, cur.priceDigital), physOn: s.physOn == null ? !!cur.physOn : !!s.physOn, pricePhys: usd(s.pricePhys, cur.pricePhys), cards: cards,
    secretPct: Math.min(100, Math.max(0.1, shopNum_(s.secretPct, cur.secretPct))),
  };
  if (next.on) {
    if (!next.who) throw new Error('Choose who can draw first');
    if (cards.filter(c => !c.secret).length < 2) throw new Error('Add at least 2 cards that are not secret first');
    const bad = cards.filter(c => !c.name || !shopImg_(c.img) || !/^https:\/\//.test(c.file));
    if (bad.length) throw new Error('These cards still need a name or a picture: ' + bad.map((c, i) => c.name || 'card without a name').join(', '));
    if (!(next.priceDigital > 0) || (next.physOn && !(next.pricePhys > 0))) throw new Error('Add the set prices first');
    if (!cur.on && gachaState_(next) === 'ended') throw new Error('The last day is in the past. Pick a new date first.');
  }
  const props = PropertiesService.getScriptProperties();
  props.setProperty('GACHA', JSON.stringify(next));
  if (s.buyers != null) props.setProperty('GACHA_BUYERS', String(s.buyers).trim().slice(0, 8500));
  return adminGacha(key);
}

/** A new round: everyone can draw again. Turned off until the new cards are in. Past draws stay in the sheet. */
function adminGachaNew(key, keepCards) {
  checkAdmin_(key);
  const cur = gachaSettings_();
  const next = Object.assign({}, cur, { on: false, season: Number(cur.season) + 1, ends: '' });
  if (!keepCards) next.cards = [];
  PropertiesService.getScriptProperties().setProperty('GACHA', JSON.stringify(next));
  return adminGacha(key);
}

const EXPORTS_ = {
  doGet: doGet, doPost: doPost, submitOrder: submitOrder, trackOrder: trackOrder, onFormSubmit: onFormSubmit,
  setup: setup, fixResponseColumns: fixResponseColumns, tick: tick, sketchFeedback: sketchFeedback, slotsInfo: slotsInfo, newAdminLink: newAdminLink, testSender: testSender,
};

/* ---------------- Client reviews ----------------
 * Added, edited, hidden and deleted in the order manager (Reviews). Shown on the homepage.
 * Stored in the script property REVIEWS, newest first. Only real reviews you type in. */
const REVIEW_MAX = 40;
function reviewsAll_() {
  try { const r = JSON.parse(PropertiesService.getScriptProperties().getProperty('REVIEWS') || '[]'); return Array.isArray(r) ? r : []; } catch (err) { return []; }
}
function reviewsSave_(list) {
  PropertiesService.getScriptProperties().setProperty('REVIEWS', JSON.stringify(list.slice(0, REVIEW_MAX)));
}
function reviewsPublic() {
  return reviewsAll_().filter(r => r.show !== false && r.text)
    .map(r => ({ name: r.name, text: r.text, type: r.type || '', stars: r.stars || 5, when: r.when || '' }));
}
function adminReviews(key) {
  checkAdmin_(key);
  return { reviews: reviewsAll_() };
}
function adminReviewSave(key, r) {
  checkAdmin_(key);
  r = r || {};
  const str = (x, max) => String(x == null ? '' : x).replace(/\s+/g, ' ').trim().slice(0, max);
  const item = {
    id: str(r.id, 20) || ('R' + Date.now().toString(36)),
    name: str(r.name, 60), text: String(r.text == null ? '' : r.text).trim().slice(0, 600),
    type: str(r.type, 60), when: str(r.when, 30),
    stars: Math.max(1, Math.min(5, parseInt(r.stars, 10) || 5)), show: r.show !== false && r.show !== 'false',
  };
  if (!item.name) throw new Error('Please add the client name (a first name or @username is fine)');
  if (!item.text) throw new Error('Please add what they said');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const list = reviewsAll_(), i = list.findIndex(x => x.id === item.id);
    if (i > -1 && list[i].from === 'client') { item.from = 'client'; item.orderId = list[i].orderId; item.ok = list[i].ok; if (!item.ok) item.show = false; }
    if (i > -1) list[i] = item; else { if (list.length >= REVIEW_MAX) throw new Error('You have ' + REVIEW_MAX + ' reviews. Delete an old one first.'); list.unshift(item); }
    reviewsSave_(list);
    return { reviews: list };
  } finally { lock.releaseLock(); }
}
function adminReviewMove(key, id, dir) {
  checkAdmin_(key);
  const list = reviewsAll_(), i = list.findIndex(x => x.id === id), j = i + (dir < 0 ? -1 : 1);
  if (i > -1 && j > -1 && j < list.length) { const t = list[i]; list[i] = list[j]; list[j] = t; reviewsSave_(list); }
  return { reviews: list };
}
function adminReviewDelete(key, id) {
  checkAdmin_(key);
  const list = reviewsAll_().filter(x => x.id !== id);
  reviewsSave_(list);
  return { reviews: list };
}

/** A client's own review from the Track page, after their art is delivered. Saved hidden until you show it. */
function submitReview(id, email, r) {
  id = String(id || '').trim().toUpperCase();
  const test = isTestOrder_(id, email);
  const found = test ? null : findOrder(id);
  if (!found && !test) throw new Error('I couldn\'t find that order');
  const v = test ? testOrderRow_() : found.values;
  if (String(v[COL['Email'] - 1]).trim().toLowerCase() !== String(email || '').trim().toLowerCase()) throw new Error('I couldn\'t find that order');
  if (String(v[COL['Status'] - 1]) !== 'Delivered') throw new Error('Reviews open once your art is delivered');
  r = r || {};
  const text = String(r.text || '').trim().slice(0, 600), name = String(r.name || '').replace(/\s+/g, ' ').trim().slice(0, 60);
  if (text.length < 3) throw new Error('Please write a few words');
  const item = {
    id: 'C' + Date.now().toString(36), from: 'client', orderId: String(v[0]), ok: !!r.ok, show: false,
    name: name || String(v[COL['Client'] - 1] || 'A client').split(/\s+/)[0], text: text,
    type: String(v[COL['Commission'] - 1] || '').replace(/^Christmas bundle: /, '').slice(0, 60),
    when: Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'MMMM yyyy'),
    stars: Math.max(1, Math.min(5, parseInt(r.stars, 10) || 5)),
  };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const list = reviewsAll_().filter(x => x.orderId !== item.orderId);
    list.unshift(item);
    reviewsSave_(list);
  } finally { lock.releaseLock(); }
  try {
    sendMail_({ to: notifyEmail(), replyTo: String(v[COL['Email'] - 1]), subject: `New review from ${item.name} (${item.orderId})`,
      htmlBody: mailLayout_({ kicker: 'New review', title: '★'.repeat(item.stars) + ' from ' + esc(item.name),
        body: mP_('"' + esc(text) + '"') + mP_(item.ok ? 'They said it can be shown on your website. Open Reviews in your order manager and turn on "Show on my homepage".' : 'They asked to keep it private, so it stays hidden.') }) });
  } catch (err) { Logger.log('Review email: ' + err.message); }
  return { ok: true };
}

/* One test of the "Your art is ready" email with the review button, sent once to your own address.
 * The test order MZ-TEST lives nowhere in the sheet: it takes no spot and is never a sale. */
const TEST_ORDER_ = 'MZ-TEST';
function isTestOrder_(id, email) {
  return String(id || '').trim().toUpperCase() === TEST_ORDER_ && String(email || '').trim().toLowerCase() === String(notifyEmail()).toLowerCase();
}
function testOrderRow_() {
  const v = new Array(HEADERS.length).fill('');
  v[0] = TEST_ORDER_; v[COL['Client'] - 1] = 'MEWZU'; v[COL['Email'] - 1] = notifyEmail();
  v[COL['Commission'] - 1] = 'Test order'; v[COL['Status'] - 1] = 'Delivered';
  v[COL['Final link'] - 1] = 'https://drive.google.com/drive/my-drive';
  return v;
}
function sendReviewTest_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('REVIEW_TEST_SENT')) return;
  props.setProperty('REVIEW_TEST_SENT', new Date().toISOString());
  sendStatusEmail_(testOrderRow_(), 'Delivered', false);
}
/** Run from the editor to get the test email again. */
function sendReviewTestAgain() {
  PropertiesService.getScriptProperties().deleteProperty('REVIEW_TEST_SENT');
  sendReviewTest_();
}

/* ---------------- Printed copy of a custom card ----------------
 * +$5 for the print, plus shipping with the card shop's couriers, prices and insurance (Shop manager > Settings).
 * The digital files are still included. */
const PRINT_PRICE = 5; // per printed card
const PRINT_CARDS = { card: 1, bgift: 2 }; // Custom card and the Gift duo (two cards)
/** Public: the couriers and prices for one country, for the order form. */
function shipOptions(country) {
  const s = shopSettings_(), c = String(country || '').trim().slice(0, 60);
  if (!c) return { couriers: [], quote: false };
  if (shopNeedsQuote_(s, c)) return { couriers: [], quote: true, quoteNote: s.quoteNote || '' };
  return {
    quote: false,
    couriers: shopCouriersFor_(s, c).map(x => ({ id: x.id, name: x.name, price: x.price, days: (x.daysBy || {})[c] || x.days || '',
      terms: x.terms || '', note: (x.noteBy || {})[c] || x.note || '', ins: x.insurable ? shopInsUsd_(s, x, PRINT_PRICE * 2) : 0 })),
  };
}
/** The print part of an order, or null. Throws a friendly error when something is missing. */
function printFor_(p, t, str) {
  if (!p.print || !PRINT_CARDS[p.type]) return null;
  const n = PRINT_CARDS[p.type], printUsd = PRINT_PRICE * n;
  const country = str(p.country, 80), address = str(p.addr, 600), phone = str(p.phone, 40);
  if (!country) throw new Error('Please add your country for the printed card');
  if (address.length < 10) throw new Error('Please add your full shipping address for the printed card');
  const s = shopSettings_();
  let ship;
  try { ship = shopShipping_(s, 0, country, true, str(p.courier, 40)); }
  catch (err) { throw new Error(/locally/.test(err.message) ? 'Printed cards can\'t ship to ' + country + ' yet. Untick the printed copy to order digital only.' : err.message); }
  const ins = ship.courier && ship.courier.insurable && p.ins ? shopInsUsd_(s, ship.courier, printUsd) : 0;
  const total = printUsd + (Number(ship.price) || 0) + ins;
  const line = (n > 1 ? n + ' printed cards' : 'Yes') + ' (+$' + printUsd + ')' + (ship.quote ? ', shipping to ' + country + ': quote by email (not in total)'
    : ', ' + ship.courier.name + ' to ' + country + ' $' + ship.price + (ins ? ', insured +$' + ins : ''));
  return { total: total, line: line, address: [address, phone ? 'Phone: ' + phone : '', country].filter(String).join('\n'), quote: !!ship.quote };
}

/* ---------------- Website settings ----------------
 * Changed in the manager > Website: commissions open or closed, spots a month, prices, sale, bundles,
 * the three homepage pictures and the portfolio. Script properties SITE (settings) and SITE_WORKS (added pictures).
 * The pictures in assets/work are part of the website itself: they can be hidden, not deleted. */
const SITE_WORKS_MAX = 40; // a script property holds 9 KB
const SITE_KINDS = ['card', 'pfp', 'key', 'poko'];
let SITE_MEMO_ = null; // one lookup per script run
function siteSettings_() {
  if (SITE_MEMO_) return SITE_MEMO_;
  let s = {};
  try { s = JSON.parse(PropertiesService.getScriptProperties().getProperty('SITE') || '{}') || {}; } catch (err) { s = {}; }
  const prices = {};
  Object.keys(SITE_TYPES).forEach(k => { prices[k] = Number((s.prices || {})[k]) > 0 ? Number(s.prices[k]) : SITE_TYPES[k].base; });
  return SITE_MEMO_ = {
    open: s.open !== false, note: String(s.note || ''), slots: s.slots > 0 ? s.slots : CONFIG.MONTHLY_SLOTS, prices: prices,
    sale: Object.assign({ on: false, name: 'Christmas sale', pct: 0, ends: '' }, s.sale),
    bundles: Object.assign({ on: true, ends: '2027-01-01' }, s.bundles),
    hero: Array.isArray(s.hero) ? s.hero : [], hide: Array.isArray(s.hide) ? s.hide : [],
  };
}
function siteWorks_() {
  try { const w = JSON.parse(PropertiesService.getScriptProperties().getProperty('SITE_WORKS') || '[]'); return Array.isArray(w) ? w : []; } catch (err) { return []; }
}
function siteStore_(s) { PropertiesService.getScriptProperties().setProperty('SITE', JSON.stringify(s)); SITE_MEMO_ = null; }

/** Public: everything the homepage and the portfolio need. */
function sitePublic() {
  const s = siteSettings_();
  return { open: s.open, note: s.note, prices: s.prices, sale: s.sale, bundles: s.bundles, hero: s.hero, hide: s.hide,
    works: siteWorks_().filter(w => s.hide.indexOf(w.id) === -1) };
}
function adminSite(key) {
  checkAdmin_(key);
  return Object.assign({}, siteSettings_(), { works: siteWorks_() });
}
function adminSiteSave(key, x) {
  checkAdmin_(key);
  x = x || {};
  const str = (v, max) => String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, max);
  const day = (v, what) => { v = str(v, 10); if (!/^\d{4}-\d\d-\d\d$/.test(v)) throw new Error('Please pick the last day of the ' + what); return v; };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    SITE_MEMO_ = null;
    const s = siteSettings_(), sale = x.sale || {}, bun = x.bundles || {}, prices = {};
    Object.keys(SITE_TYPES).forEach(k => {
      const v = Math.round(shopNum_(String((x.prices || {})[k]).replace(',', '.'), NaN) * 100) / 100;
      if (!(v >= 1 && v <= 1000)) throw new Error('Please check the price of ' + SITE_TYPES[k].name + ' (1 to 1000)');
      prices[k] = v;
    });
    const slots = parseInt(x.slots, 10);
    if (!(slots >= 1 && slots <= 100)) throw new Error('Spots a month must be 1 to 100');
    const next = { open: !!x.open, note: str(x.note, 200), slots: slots, prices: prices, hide: s.hide,
      sale: s.sale, bundles: s.bundles, hero: (Array.isArray(x.hero) ? x.hero : []).slice(0, 3).map(k => str(k, 40)) };
    if (sale.on) {
      const pct = parseInt(sale.pct, 10);
      if (!(pct >= 1 && pct <= 90)) throw new Error('The sale must be 1 to 90 percent');
      next.sale = { on: true, name: str(sale.name, 40) || 'Sale', pct: pct, ends: day(sale.ends, 'sale') };
    } else next.sale = Object.assign({}, s.sale, { on: false });
    next.bundles = bun.on ? { on: true, ends: day(bun.ends, 'bundles') } : Object.assign({}, s.bundles, { on: false });
    siteStore_(next);
  } finally { lock.releaseLock(); }
  return adminSite(key);
}
/** Saves one portfolio picture (already small and watermarked by the manager page) and lets the website show it. */
function adminSiteUpload(key, name, b64) {
  checkAdmin_(key);
  const props = PropertiesService.getScriptProperties();
  let folder;
  try { folder = DriveApp.getFolderById(props.getProperty('SITE_FOLDER_ID')); } catch (err) { folder = null; }
  if (!folder) { folder = DriveApp.createFolder(CONFIG.ARTIST_NAME + ' website pictures'); props.setProperty('SITE_FOLDER_ID', folder.getId()); }
  const safe = String(name || 'picture.jpg').replace(/[^\w.\- ]+/g, '_').slice(0, 80);
  const file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(String(b64 || '')), 'image/jpeg', safe));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { img: file.getId() };
}
/** One portfolio picture: add (no id), rename, show or hide, or remove. Removing keeps the file in Drive. */
function adminSiteWork(key, w) {
  checkAdmin_(key);
  w = w || {};
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    SITE_MEMO_ = null;
    const s = siteSettings_(), id = String(w.id || '').slice(0, 40);
    let list = siteWorks_();
    const i = list.findIndex(x => x.id === id), mine = i > -1 || !id;
    if (w.del) {
      if (i < 0) throw new Error('This picture is part of the website. Hide it instead.');
      list.splice(i, 1);
    } else if (mine) {
      const item = { id: id || 'w' + Date.now().toString(36), c: SITE_KINDS.indexOf(w.c) > -1 ? w.c : 'card',
        t: String(w.t || '').replace(/\s+/g, ' ').trim().slice(0, 60), img: i > -1 ? list[i].img : String(w.img || '') };
      if (!item.t) throw new Error('Please give the picture a name');
      if (!/^[\w-]{10,}$/.test(item.img)) throw new Error('Please choose a picture');
      if (i > -1) list[i] = item;
      else { if (list.length >= SITE_WORKS_MAX) throw new Error('You have added ' + SITE_WORKS_MAX + ' pictures. Remove an old one first.'); list.unshift(item); }
    } else if (!/^(card|pfp|key|poko)-[a-z0-9-]+$/.test(id)) throw new Error('Picture not found');
    if (mine) PropertiesService.getScriptProperties().setProperty('SITE_WORKS', JSON.stringify(list));
    const gone = w.del || w.show === false;
    if (id) siteStore_(Object.assign({}, s, { hide: s.hide.filter(k => k !== id).concat(w.show === false && !w.del ? [id] : []), hero: gone && s.hero.indexOf(id) > -1 ? [] : s.hero }));
  } finally { lock.releaseLock(); }
  return adminSite(key);
}
