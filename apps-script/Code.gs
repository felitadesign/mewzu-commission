/**
 * AUTO UPDATE (version 3): this script keeps itself up to date from
 * https://github.com/felitadesign/mewzu-commission (folder apps-script), so you
 * never need to paste code again. One-time setup:
 *  1. Turn on "Google Apps Script API" at https://script.google.com/home/usersettings
 *  2. Project settings (gear icon) > tick "Show appsscript.json manifest file in editor".
 *  3. Replace Code.gs with this file and appsscript.json with the appsscript.json file. Save.
 *  4. Ko-fi token (if you use Ko-fi): Project settings > Script properties > Add:
 *     property KOFI_TOKEN, value = your Ko-fi verification token.
 *  5. Choose "installAutoUpdate" in the function menu, click Run, and allow the permissions.
 *     It updates the website files and your web app deployment, then checks GitHub every 15 minutes.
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
  SEND_CLIENT_CONFIRMATION: true,   // clients get an automatic "I got your request" email with their order code
  SITE_URL: 'https://commission.mewzu.com',                     // your website link for client emails, e.g. 'https://mewzu.com' (empty = this web app's link)
  PAYPAL_ME: 'highschool31',
  KOFI_URL: 'https://ko-fi.com/mewzu',
  KOFI_VERIFICATION_TOKEN: '',      // leave empty: put the token in Project settings > Script properties as KOFI_TOKEN
  GUIDELINES_URL: '',               // your public guidelines page link (shown in the form)
  TIMEZONE: 'Asia/Jakarta',
  SKETCH_DAYS: 4,                   // business days for the sketch stage
  FINAL_DAYS: 10,                   // business days until final (4 sketch + up to 6 coloring)
};

const STATUSES = ['New', 'Waiting for payment', 'Paid', 'Sketching', 'Sketch sent', 'Coloring',
  'Done', 'Delivered', 'Cancelled', 'Tip / donation'];
const PAYMENTS = ['To confirm', 'Unpaid', 'Paid', 'Refunded'];
const HEADERS = ['Order ID', 'Received', 'Source', 'Client', 'Contact', 'Email', 'Commission',
  'Details', 'Est. price (USD)', 'Paid via', 'Payment', 'Amount received', 'Status',
  'Sketch due', 'Final due', 'Notes', 'Response link'];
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
  MailApp.sendEmail({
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
      '\n\nI am based in Indonesia (GMT+7) and work Monday to Friday.')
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
    .setHelpText('Includes 3 human characters, 5 Pokémon, a detailed background and black outline. Free request for border color or template.');
  list('card_h', 'How many human characters?', range(1, 10), '3 included, +$5 for each extra.', true);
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
    .setHelpText('Includes 1 human character, 3 Pokémon and a simple background with a random pattern.');
  list('pfp_h', 'How many human characters?', range(1, 6), '1 included, +$5 for each extra.', true);
  list('pfp_p', 'How many Pokémon?', range(0, 10), '3 included, +$3 for each extra.', true);
  para('pfp_pw', 'Which Pokémon would you like?', '', false);
  para('pfp_bg', 'Background colors or pattern ideas', 'Optional. Otherwise I will choose a pattern that fits.', false);
  boxes('pfp_vibe', 'What vibe do you want?', VIBES, '', false);

  // Keychain
  const pKey = form.addPageBreakItem().setTitle(TYPES.key)
    .setHelpText('Includes 1 human character and 1 Pokémon in a template pose.');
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
  para('describe', 'Describe each character', 'Skin tone, eye color, hair style and color, outfit and body type. ' +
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
    card: [['card_h', 'Humans'], ['card_p', 'Pokémon'], ['card_pw', 'Which Pokémon'], ['card_concept', 'Concept'],
      ['card_idea', 'Idea'], ['card_persona', 'Personality'], ['card_vibe', 'Vibe'], ['card_outline', 'Outline'],
      ['card_title', 'Card name'], ['card_text', 'Card text'], ['card_border', 'Border']],
    pfp: [['pfp_h', 'Humans'], ['pfp_p', 'Pokémon'], ['pfp_pw', 'Which Pokémon'], ['pfp_bg', 'Background'], ['pfp_vibe', 'Vibe']],
    key: [['key_p', 'Pokémon'], ['key_pw', 'Which Pokémon'], ['key_pose', 'Details']],
    poko: [['poko_h', 'Characters'], ['poko_p', 'Pokémon'], ['poko_pw', 'Which Pokémon'], ['poko_clothes', 'Clothes'], ['poko_outfit', 'Outfit']],
  }[kind].concat([['refs', 'References'], ['describe', 'Characters'], ['date', 'Needed by'], ['payname', 'Payment name'], ['other', 'Other'], ['country', 'Country']]);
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
    MailApp.sendEmail({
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
  if (kind === 'card') return 25 + extra(n('card_h'), 3, 5) + extra(n('card_p'), 5, 3) + (v('card_outline').indexOf('+$10') > -1 ? 10 : 0);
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

function appendOrder(row) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const props = PropertiesService.getScriptProperties();
    const next = parseInt(props.getProperty('NEXT_ID') || '1', 10);
    const id = 'MZ-' + String(next).padStart(4, '0');
    props.setProperty('NEXT_ID', String(next + 1));
    row['Order ID'] = id;
    const sh = SpreadsheetApp.openById(props.getProperty('SHEET_ID')).getSheetByName('Orders');
    sh.appendRow(HEADERS.map(h => row[h] == null ? '' : row[h]));
    return { id: id, row: sh.getLastRow(), sheet: sh };
  } finally {
    lock.releaseLock();
  }
}

function notify(subject, id, row, replyTo) {
  const sheetUrl = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')).getUrl();
  const shown = ['Client', 'Contact', 'Email', 'Commission', 'Est. price (USD)', 'Paid via', 'Payment', 'Amount received', 'Sketch due', 'Final due', 'References', 'Details'];
  const fmt = x => x instanceof Date ? Utilities.formatDate(x, CONFIG.TIMEZONE, 'EEE d MMM') : String(x);
  const rows = shown.filter(h => row[h] !== '' && row[h] != null)
    .map(h => `<tr><td style="padding:4px 12px 4px 0;color:#7a4c58;vertical-align:top"><b>${esc(h)}</b></td>` +
      `<td style="padding:4px 0;white-space:pre-wrap">${esc(fmt(row[h]))}</td></tr>`).join('');
  const msg = {
    to: notifyEmail(), subject: subject,
    htmlBody: `<h2 style="color:#d9637f">${esc(id)}</h2><table>${rows}</table>` +
      `<p><a href="${sheetUrl}">Open your tracker</a></p>`,
  };
  if (replyTo) msg.replyTo = replyTo;
  MailApp.sendEmail(msg);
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
  card: { name: 'Custom card', base: 25, h: 3, p: 5, x: 10, xName: 'Colored outline', sketch: true },
  pfp: { name: 'Profile picture', base: 10, h: 1, p: 3 },
  key: { name: 'Keychain art', base: 10, h: 1, p: 1, fixH: true },
  poko: { name: 'Pokopia custom character', base: 10, h: 1, p: 0, x: 3, xName: 'Change clothes' },
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(CONFIG.ARTIST_NAME + ' commissions')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function priceFor(type, h, p, extra) {
  const t = SITE_TYPES[type];
  return t.base + (t.fixH ? 0 : Math.max(0, h - t.h) * 5) + Math.max(0, p - t.p) * 3 + (t.x && extra ? t.x : 0);
}

function submitOrder(p) {
  if (!p || typeof p !== 'object') throw new Error('No order details received');
  if (p.website) return { id: 'MZ-0000', price: 0 }; // spam bot filled the hidden field
  const t = SITE_TYPES[p.type];
  if (!t) throw new Error('Please choose a commission type');
  const str = (x, max) => String(x == null ? '' : x).trim().slice(0, max || 3000);
  const int = (x, lo, hi) => Math.min(hi, Math.max(lo, parseInt(x, 10) || 0));
  const name = str(p.name, 120), email = str(p.email, 200);
  if (!name) throw new Error('Please add your name');
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Please add a valid email');
  if (!p.agree) throw new Error('Please agree to the terms');

  const h = t.fixH ? 1 : int(p.h, 1, 20), pk = int(p.p, 0, 40), extra = !!(t.x && p.extra);
  const price = priceFor(p.type, h, pk, extra);
  const vibe = Array.isArray(p.vibe) ? p.vibe.map(v => str(v, 40)).join(', ') : '';
  const lines = [
    [!t.fixH && 'Characters', h], ['Pokémon', pk], ['Which Pokémon', str(p.pw)],
    [t.x && t.xName, extra ? 'Yes (+$' + t.x + ')' : ''],
    ['Concept', str(p.concept, 100)], ['Scene', str(p.idea)], ['Personality', str(p.persona)],
    ['Card name', str(p.title, 200)], ['Card text', str(p.ctext, 300)], ['Border', str(p.border, 300)],
    ['Background', str(p.bg, 300)], ['Details', str(p.pose, 300)], ['Outfit', str(p.outfit)], ['Vibe', vibe],
    ['Characters described', str(p.describe)], ['Needed by', str(p.date, 20)],
    ['Country', str(p.country, 80)], ['Other', str(p.other)],
  ].filter(l => l[0] && l[1] !== '' && l[1] != null).map(l => l[0] + ': ' + l[1]).join('\n');

  const now = new Date();
  const sketchDue = t.sketch ? addBusinessDays(now, CONFIG.SKETCH_DAYS) : '';
  const finalDue = addBusinessDays(now, CONFIG.FINAL_DAYS);
  const chat = str(p.chat, 40), handle = str(p.handle, 120);
  const row = {
    'Received': now, 'Source': 'Website', 'Client': name,
    'Contact': chat === 'Email only' ? 'Email' : chat + ': ' + handle, 'Email': email,
    'Commission': t.name, 'Details': lines, 'Est. price (USD)': price,
    'Paid via': str(p.pay, 20), 'Payment': 'Unpaid', 'Status': 'Waiting for payment',
    'Sketch due': sketchDue, 'Final due': finalDue,
  };
  const saved = appendOrder(row);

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
  notify(`New commission ${saved.id}: ${t.name} from ${name} ($${price})`, saved.id, row, email);

  const fmt = d => d ? Utilities.formatDate(d, CONFIG.TIMEZONE, 'EEE d MMM') : '';
  if (CONFIG.SEND_CLIENT_CONFIRMATION) {
    try { sendClientConfirmation(email, name, saved.id, t.name, price, fmt(sketchDue), fmt(finalDue)); }
    catch (err) { saved.sheet.getRange(saved.row, COL['Notes']).setValue('Client email failed: ' + err.message); }
  }

  return { id: saved.id, price: price, sketchDue: fmt(sketchDue), finalDue: fmt(finalDue) };
}

function trackOrder(id, email) {
  const found = findOrder(String(id || '').trim().toUpperCase());
  if (!found) return null;
  const v = found.values;
  const em = String(v[COL['Email'] - 1]).trim().toLowerCase();
  if (!em || em !== String(email || '').trim().toLowerCase()) return null;
  const d = v[COL['Final due'] - 1];
  return {
    id: v[0], commission: String(v[COL['Commission'] - 1]), status: String(v[COL['Status'] - 1]),
    payment: String(v[COL['Payment'] - 1]),
    finalDue: d instanceof Date ? Utilities.formatDate(d, CONFIG.TIMEZONE, 'EEE d MMM') : '',
  };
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

function sendClientConfirmation(email, name, id, typeName, price, sketchDue, finalDue) {
  const site = CONFIG.SITE_URL || ScriptApp.getService().getUrl();
  const paypal = `https://paypal.me/${CONFIG.PAYPAL_ME}/${price}USD`;
  const btn = (href, label) => `<a href="${href}" style="display:inline-block;background:#d9637f;color:#ffffff;text-decoration:none;font-weight:bold;padding:12px 22px;border-radius:999px;margin:4px 6px 4px 0">${label}</a>`;
  const when = finalDue ? `<p>Once your payment arrives I'll get started. I aim to finish by <b>${esc(finalDue)}</b>` +
    (sketchDue ? `, with your sketch ready by <b>${esc(sketchDue)}</b>` : '') + '.</p>' : '';
  MailApp.sendEmail({
    to: email,
    name: CONFIG.ARTIST_NAME,
    subject: `Your ${CONFIG.ARTIST_NAME} commission request ${id}`,
    htmlBody:
      `<div style="font-family:Arial,sans-serif;max-width:560px;color:#4a2430;line-height:1.55">` +
      `<p>Hi ${esc(name)}!</p>` +
      `<p>Thank you for your <b>${esc(typeName)}</b> request. I've received it, and here is your order code:</p>` +
      `<p style="font-size:30px;font-weight:bold;color:#c24c69;background:#fbe7ea;display:inline-block;padding:8px 20px;border-radius:14px;margin:4px 0">${esc(id)}</p>` +
      `<p>Total: <b>$${price}</b>. Please pay in full to confirm your spot, and include <b>${esc(id)}</b> in the payment note.</p>` +
      `<p>${btn(paypal, 'Pay $' + price + ' with PayPal')}${btn(CONFIG.KOFI_URL, 'Pay with Ko-fi')}</p>` +
      when +
      `<p>You can check your order status anytime with your code and this email at <a href="${site}" style="color:#c24c69">my commission page</a> (Track my order).</p>` +
      `<p>Thank you for supporting my art!<br>${esc(CONFIG.ARTIST_NAME)}</p></div>`,
  });
}

/* ---------------------------------------------------------------- auto update from GitHub */

const REPO_RAW = 'https://raw.githubusercontent.com/felitadesign/mewzu-commission/main/apps-script/';

/** Run once by hand. Installs a 15-minute check and applies the latest code right away. */
function installAutoUpdate() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'autoUpdate')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('autoUpdate').timeBased().everyMinutes(15).create();
  autoUpdate(true);
}

function autoUpdate(force) {
  const props = PropertiesService.getScriptProperties();
  const download = file => {
    const r = UrlFetchApp.fetch(REPO_RAW + file + '?t=' + Date.now(), { muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) throw new Error('Could not download ' + file + ' (' + r.getResponseCode() + ')');
    return r.getContentText();
  };
  const version = download('VERSION').trim();
  if (force !== true && version === props.getProperty('CODE_VERSION')) return;

  const files = [['Code', 'SERVER_JS', 'Code.gs'], ['Index', 'HTML', 'Index.html'], ['appsscript', 'JSON', 'appsscript.json']]
    .map(f => ({ name: f[0], type: f[1], source: download(f[2]) }));
  if (files[0].source.indexOf('function autoUpdate(') < 0) throw new Error('Downloaded code has no updater; not applying it');

  const scriptId = ScriptApp.getScriptId();
  const api = (method, path, body) => {
    const opts = { method: method, headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true };
    if (body) { opts.contentType = 'application/json'; opts.payload = JSON.stringify(body); }
    const r = UrlFetchApp.fetch('https://script.googleapis.com/v1/projects/' + scriptId + path, opts);
    if (r.getResponseCode() >= 300) throw new Error(method.toUpperCase() + ' ' + path + ' failed (' + r.getResponseCode() + '): ' + r.getContentText().slice(0, 400));
    return JSON.parse(r.getContentText() || '{}');
  };

  api('put', '/content', { files: files });
  const v = api('post', '/versions', { description: 'Auto update ' + version });
  const webApps = (api('get', '/deployments').deployments || []).filter(d =>
    d.deploymentConfig && d.deploymentConfig.versionNumber &&
    (d.entryPoints || []).some(e => e.entryPointType === 'WEB_APP'));
  webApps.forEach(d => api('put', '/deployments/' + d.deploymentId, {
    deploymentConfig: {
      scriptId: scriptId, versionNumber: v.versionNumber, manifestFileName: 'appsscript',
      description: d.deploymentConfig.description || 'Commission website',
    },
  }));
  props.setProperty('CODE_VERSION', version);

  MailApp.sendEmail({
    to: notifyEmail(),
    subject: 'Commission system updated (' + version + ')',
    htmlBody: '<p>Your commission system was updated to <b>' + esc(version) + '</b> and ' + webApps.length +
      ' web app deployment(s) now use it. Changes: ' +
      '<a href="https://github.com/felitadesign/mewzu-commission/commits/main">see the list on GitHub</a>.</p>',
  });
}
