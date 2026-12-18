/**
 * MEWZU commission system: loader.
 *
 * You don't need to edit this file again. The real code lives on GitHub
 * (felitadesign/mewzu-commission, folder apps-script) and this loader runs the
 * latest version. Changes there go live within about 10 minutes, with no redeploy.
 * If GitHub can't be reached, the last working copy is used.
 *
 * One-time setup (version 2, adds sketch/final updates):
 *  1. Replace everything in Code.gs with this file. Save.
 *  2. Choose "refreshNow" in the function menu and click Run (allow permissions if asked).
 *  3. Deploy > Manage deployments > pencil icon > Version: New version > Deploy.
 */

const APP_BASE_ = 'https://raw.githubusercontent.com/felitadesign/mewzu-commission/main/apps-script/';
const CACHE_SECONDS_ = 600;
let APP_ = null;

/* Entry points: Google calls these by name, so they stay here and pass the call on. */
function doGet(e) { return app_().doGet(e); }
function doPost(e) { return app_().doPost(e); }
function submitOrder(p) { return app_().submitOrder(p); }
function trackOrder(id, email) { return app_().trackOrder(id, email); }
function onFormSubmit(e) { return app_().onFormSubmit(e); }
function setup() { return app_().setup(); }
function fixResponseColumns() { return app_().fixResponseColumns(); }
function tick() { return call_('tick', []); }
function sketchFeedback(id, email, approve, comment) { return call_('sketchFeedback', [id, email, approve, comment]); }
function slotsInfo() { return call_('slotsInfo', []); }
/** Run once after setting SENDER_EMAIL: checks the sender and emails you a test. (GmailApp here lets Google ask for the Gmail permission.) */
function testSender() { if (false) GmailApp.getAliases(); return call_('testSender', []); }
/** Any newer feature: runs it if the code on GitHub has it. */
function call_(name, args) { const a = app_(); return a[name] ? a[name].apply(null, args) : null; }

/** Run by hand to load the newest code right now instead of waiting for the cache. */
function refreshNow() {
  const files = ['app.js', 'Index.html'];
  CacheService.getScriptCache().removeAll(files.map(f => 'src:' + f + ':n'));
  files.forEach(f => loadText_(f));
  cleanOldTriggers_();
  // Every 10 minutes: share new sketch/final uploads, email clients about status changes, make web copies.
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'tick')) {
    ScriptApp.newTrigger('tick').timeBased().everyMinutes(10).create();
  }
  tick();
  Logger.log('Loaded the latest code from GitHub. Automatic updates run every 10 minutes.');
}

/** An older version installed an "autoUpdate" trigger; this removes it. */
function autoUpdate() { cleanOldTriggers_(); }
function cleanOldTriggers_() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'autoUpdate')
    .forEach(t => ScriptApp.deleteTrigger(t));
}

function app_() {
  if (!APP_) {
    APP_ = new Function(loadText_('app.js') +
      '\n;return typeof EXPORTS_ !== "undefined" ? EXPORTS_ : {doGet: doGet, doPost: doPost, submitOrder: submitOrder,' +
      ' trackOrder: trackOrder, onFormSubmit: onFormSubmit, setup: setup, fixResponseColumns: fixResponseColumns};')();
  }
  return APP_;
}

/** Newest text of a file: from the 10-minute cache, else GitHub, else the last working copy. */
function loadText_(file) {
  const cache = CacheService.getScriptCache();
  const cached = getChunks_(k => cache.get(k), 'src:' + file);
  if (cached) return cached;
  let text = null;
  try {
    const r = UrlFetchApp.fetch(APP_BASE_ + file + '?t=' + Date.now(), { muteHttpExceptions: true });
    if (r.getResponseCode() === 200 && r.getContentText().length > 100) text = r.getContentText();
  } catch (err) { /* GitHub unreachable: fall back below */ }
  const props = PropertiesService.getScriptProperties();
  if (text) {
    putChunks_((k, v) => cache.put(k, v, CACHE_SECONDS_), 'src:' + file, text, 50000);
    if (text !== getChunks_(k => props.getProperty(k), 'bak:' + file)) {
      putChunks_((k, v) => props.setProperty(k, v), 'bak:' + file, text, 4000);
    }
    return text;
  }
  const backup = getChunks_(k => props.getProperty(k), 'bak:' + file);
  if (backup) return backup;
  throw new Error('Could not load ' + file + ' from GitHub and there is no saved copy yet.');
}

function putChunks_(set, key, text, size) {
  const n = Math.ceil(text.length / size);
  for (let i = 0; i < n; i++) set(key + ':' + i, text.slice(i * size, (i + 1) * size));
  set(key + ':n', String(n));
}

function getChunks_(get, key) {
  const n = parseInt(get(key + ':n'), 10);
  if (!n) return null;
  const parts = [];
  for (let i = 0; i < n; i++) {
    const p = get(key + ':' + i);
    if (p == null) return null;
    parts.push(p);
  }
  return parts.join('');
}
