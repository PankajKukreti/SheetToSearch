/**
 * SheetToSearch — Server Side (Google Apps Script)
 * MIT License — Instant Google Drive & Link Search + Drive Storage Analytics
 *
 * Automatically creates a private index Sheet ("SheetToSearch — data") on first run.
 *
 * Optional Script Properties (Project Settings -> Script Properties):
 *   APP_PASSWORD  = optional login password (leave blank for instant access)
 *   SHEET_ID      = optional existing index Spreadsheet ID
 *   MANUAL_URL    = optional link to your documentation or Notion guide
 *   DASHBOARD_URL = optional link to your companion SheetToDashboard Web App
 */

const VERSION = 'v1.0 MIT';
const SHEET_NAME = 'Items';
const HEAD = ['id', 'date', 'client', 'job', 'medium', 'size', 'path', 'tags', 'folder', 'type', 'notes', 'fav', 'added', 'seen'];
const COL = {};
HEAD.forEach((h, i) => (COL[h] = i));

const NO_FOLDER = '(My Drive, no folder)';
const SKIP = /\.(tmp|ini|db|ds_store)$|^~\$|^desktop\.ini$/i;
const RUN_LIMIT = 270000;
const SCAN_EVERY_DAYS = 7;

const LOGIN_DAYS = 30;
const MAX_TRIES = 5;

const OWN_NAMES = /^(SheetToSearch( — data)?|sheettosearch-export.*)$/i;
let OWN_IDS = null;
function isOwn_(name, url) {
  if (!OWN_IDS) OWN_IDS = [PropertiesService.getScriptProperties().getProperty('SHEET_ID') || '-', ScriptApp.getScriptId()];
  url = String(url);
  return OWN_NAMES.test(String(name).replace(/\.[a-z0-9]+$/i, '')) || url.indexOf(OWN_IDS[0]) >= 0 || url.indexOf(OWN_IDS[1]) >= 0;
}

// ---------- web app entry ----------

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('SheetToSearch')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function sheet_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  let ss = null;
  if (id) {
    try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) props.setProperty('SHEET_ID', ss.getId());
  }
  if (!ss) {
    ss = SpreadsheetApp.create('SheetToSearch — data');
    props.setProperty('SHEET_ID', ss.getId());
    const sh = ss.getSheets()[0];
    sh.setName(SHEET_NAME);
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  let sh = ss.getSheetByName(SHEET_NAME) || ss.getSheetByName('Jobs') || ss.getSheets()[0];
  if (sh.getLastColumn() < HEAD.length) {
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

// ---------- Rules tab ----------

const RULE_DEFAULTS = [
  ['shortform', 'lp', 'landing page'], ['shortform', 'bg', 'background'], ['shortform', 'qr', 'qr code'],
  ['shortform', 'dr', 'doctor'], ['shortform', 'fb', 'facebook'], ['shortform', 'ig', 'instagram'],
  ['shortform', 'yt', 'youtube'], ['shortform', 'vc', 'visiting card'], ['shortform', 'fin', 'final'],
  ['shortform', 'cs', 'case study'], ['shortform', 'ad', 'ads adaptations'], ['shortform', 'ads', 'ads adaptations'],
  ['shortform', 'visting', 'visiting'], ['shortform', 'baner', 'banner'], ['shortform', 'thumnail', 'thumbnail'],
  ['shortform', 'mockp', 'mockup'], ['shortform', 'inforgraphics', 'infographics'],
  ['size', '1080x1080', 'Instagram post (square)'], ['size', '1080x1350', 'Instagram post (portrait)'],
  ['size', '1080x1920', 'Story / Reel'], ['size', '1920x1080', 'YouTube / landscape video'],
  ['size', '1200x628', 'Facebook / link ad'], ['size', '300x250', 'Display banner'], ['size', '728x90', 'Display banner']
];

function rules_() {
  const ss = sheet_().getParent();
  let r = ss.getSheetByName('Rules');
  if (!r) {
    r = ss.insertSheet('Rules');
    r.getRange(1, 1, 1, 4).setValues([['type', 'find', 'value', 'How to use: type = shortform, group, size, tag']]).setFontWeight('bold');
    r.getRange(2, 1, RULE_DEFAULTS.length, 3).setNumberFormat('@').setValues(RULE_DEFAULTS);
    r.setFrozenRows(1);
    r.setColumnWidth(4, 420);
  }
  if (r.getLastRow() < 2) return [];
  return r.getRange(2, 1, r.getLastRow() - 1, 3).getDisplayValues().filter(x => x[0] && x[1] && x[2]);
}

// ---------- optional password & access ----------

function hash_(t) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(t)));
}

function getPassword_() {
  return (PropertiesService.getScriptProperties().getProperty('APP_PASSWORD') || '').trim();
}

function login(pw) {
  const real = getPassword_();
  if (!real) return { token: 'open-mode', openMode: true, days: LOGIN_DAYS };
  const cache = CacheService.getScriptCache();
  const fails = +(cache.get('fails') || 0);
  if (fails >= MAX_TRIES) throw new Error('Too many wrong passwords. Try again in 15 minutes.');
  Utilities.sleep(450);
  if (String(pw) !== real) {
    cache.put('fails', String(fails + 1), 900);
    throw new Error('Wrong password.' + (fails + 1 >= MAX_TRIES ? ' Locked for 15 minutes.' : ''));
  }
  cache.remove('fails');
  return issueToken_(real);
}

function autoLogin() {
  const real = getPassword_();
  if (!real) return { token: 'open-mode', openMode: true, days: LOGIN_DAYS };
  const me = Session.getEffectiveUser().getEmail();
  const who = Session.getActiveUser().getEmail();
  if (!who || !me || who !== me) return null;
  return issueToken_(real);
}

function issueToken_(real) {
  const props = PropertiesService.getScriptProperties();
  const token = Utilities.getUuid() + Utilities.getUuid();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const all = tokens_(), now = Date.now();
    Object.keys(all).forEach(k => { if (all[k].exp < now) delete all[k]; });
    all[hash_(token)] = { exp: now + LOGIN_DAYS * 864e5, pw: hash_(real) };
    props.setProperty('TOKENS', JSON.stringify(all));
  } finally {
    lock.releaseLock();
  }
  return { token: token, openMode: false, days: LOGIN_DAYS };
}

function logout(token) {
  if (!getPassword_()) return true;
  const all = tokens_();
  delete all[hash_(token)];
  PropertiesService.getScriptProperties().setProperty('TOKENS', JSON.stringify(all));
  return true;
}

function check_(token) {
  const real = getPassword_();
  if (!real) return;
  const t = tokens_()[hash_(token || '')];
  if (!token || !t || t.exp < Date.now() || t.pw !== hash_(real)) throw new Error('LOCKED');
}

function tokens_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('TOKENS') || '{}'); } catch (e) { return {}; }
}

function adminOnly_() {
  const me = Session.getEffectiveUser().getEmail();
  const who = Session.getActiveUser().getEmail();
  if (!who || who !== me) throw new Error('Run this from the Apps Script editor.');
}

// ---------- client endpoints ----------

function getJobs(token) {
  check_(token);
  const sh = sheet_();
  let mod = '';
  try { mod = String(DriveApp.getFileById(sh.getParent().getId()).getLastUpdated().getTime()); } catch (e) {}
  const hit = mod && cacheGet_(mod);
  if (hit) return hit;
  const res = readJobs_();
  if (mod) cachePut_(mod, res);
  return res;
}

function readJobs_() {
  const sh = sheet_();
  const rules = rules_();
  if (sh.getLastRow() < 2) return { cols: HEAD.slice(0, 13), rows: [], rules: rules };
  const tz = Session.getScriptTimeZone();
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, HEAD.length).getValues().map(r => r.map(x => x instanceof Date ? Utilities.formatDate(x, tz, 'yyyy-MM-dd') : String(x)));
  const rows = v.filter(r => r[0] && !(r[9] !== 'Folder' && isOwn_(r[3], r[6]))).map(r => r.slice(0, 13));
  return { cols: HEAD.slice(0, 13), rows: rows, rules: rules };
}

function cachePut_(mod, res) {
  try {
    const json = JSON.stringify(res), size = 40000, parts = {}, keys = [];
    for (let i = 0; i * size < json.length; i++) { keys.push('jobs_' + i); parts['jobs_' + i] = json.substr(i * size, size); }
    if (keys.length > 200) return;
    const c = CacheService.getScriptCache();
    c.putAll(parts, 21600);
    c.put('jobs_meta', JSON.stringify({ mod: mod, keys: keys }), 21600);
  } catch (e) {}
}

function cacheGet_(mod) {
  try {
    const c = CacheService.getScriptCache(), meta = JSON.parse(c.get('jobs_meta') || 'null');
    if (!meta || meta.mod !== mod) return null;
    const got = c.getAll(meta.keys);
    if (meta.keys.some(k => got[k] == null)) return null;
    return JSON.parse(meta.keys.map(k => got[k]).join(''));
  } catch (e) { return null; }
}

function getSettings(token) {
  check_(token);
  const sh = sheet_();
  const props = PropertiesService.getScriptProperties();
  return {
    version: VERSION,
    openMode: !getPassword_(),
    sheetUrl: sh.getParent().getUrl(),
    lastScan: props.getProperty('LAST_FULL_SCAN') || '',
    manualUrl: props.getProperty('MANUAL_URL') || '',
    dashboardUrl: props.getProperty('DASHBOARD_URL') || '',
    scanning: CacheService.getScriptCache().get('SCAN_ACTIVE') === '1',
    nightly: ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'autoScan')
  };
}

function saveJob(token, j) {
  check_(token);
  const sh = sheet_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let row;
  try {
    const n = j.id ? findRow_(sh, j.id) : 0;
    const old = n ? sh.getRange(n, 1, 1, HEAD.length).getValues()[0] : null;
    row = [
      j.id || newId_(), j.date, j.client, j.job, j.med, j.size, j.path, j.tags, j.folder || '', j.type || 'Link',
      j.notes || '', old ? old[COL.fav] : '', old ? old[COL.added] : today_(), old ? old[COL.seen] : 'manual'
    ];
    if (n) writeRow_(sh, n, row); else addRows_(sh, [row]);
  } finally {
    lock.releaseLock();
  }
  return { id: row[0], date: row[1], client: row[2], job: row[3], med: row[4], size: row[5], path: row[6], tags: row[7], folder: row[8], type: row[9], notes: row[10], fav: row[11], added: row[12] };
}

function setFav(token, id, on) {
  check_(token);
  const sh = sheet_(), n = findRow_(sh, id);
  if (n) sh.getRange(n, COL.fav + 1).setNumberFormat('@').setValue(on ? 'yes' : '');
  return true;
}

function deleteJob(token, id) {
  check_(token);
  const sh = sheet_(), n = findRow_(sh, id);
  if (n) sh.deleteRow(n);
  return true;
}

// ---------- Drive scanner + Storage analyzer ----------

function scanNow(token) {
  check_(token);
  const cache = CacheService.getScriptCache();
  if (cache.get('SCAN_ACTIVE') === '1') throw new Error('A Drive scan is already running. Please wait for it to finish.');
  return scanStep_(true);
}

function setupNightlyScan() {
  adminOnly_();
  stopNightlyScan();
  ScriptApp.newTrigger('autoScan').timeBased().everyHours(1).create();
  Logger.log('Weekly Drive scan trigger installed.');
}

function stopNightlyScan() {
  adminOnly_();
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'autoScan') ScriptApp.deleteTrigger(t); });
}

function autoScan(e) {
  const id = e && e.triggerUid;
  if (!id || !ScriptApp.getProjectTriggers().some(t => t.getUniqueId() === id)) return;
  scanStep_(false);
}

function scanStep_(force) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) throw new Error('A Drive scan is already running.');
  const cache = CacheService.getScriptCache();
  cache.put('SCAN_ACTIVE', '1', 360);
  try {
    const props = PropertiesService.getScriptProperties();
    const tz = Session.getScriptTimeZone();
    const me = (Session.getEffectiveUser().getEmail() || Session.getActiveUser().getEmail() || '').toLowerCase();
    const sh = sheet_(), ss = sh.getParent();
    let q = ss.getSheetByName('_scan');
    let queue = q && q.getLastRow() ? q.getRange(1, 1, q.getLastRow(), Math.max(2, q.getLastColumn())).getValues() : [];

    if (!queue.length) {
      const hour = +Utilities.formatDate(new Date(), tz, 'H');
      const last = props.getProperty('LAST_FULL_SCAN');
      const daysSince = last ? (new Date(today_()) - new Date(last)) / 864e5 : 999;
      if (!force && (hour < 1 || hour > 5 || daysSince < SCAN_EVERY_DAYS)) return { added: 0, updated: 0, removed: 0, done: true, left: 0 };
      queue = [[DriveApp.getRootFolder().getId(), '', '0']];
      const shared = DriveApp.searchFolders('sharedWithMe');
      while (shared.hasNext()) { const f = shared.next(); queue.push([f.getId(), 'SHARED::' + f.getName(), '1']); }
      props.setProperty('PASS', 'p' + Date.now());
    }
    const pass = props.getProperty('PASS') || ('p' + Date.now());

    const last = sh.getLastRow();
    const data = last > 1 ? sh.getRange(2, 1, last - 1, HEAD.length).getValues() : [];
    const byUrl = new Map();
    data.forEach((r, i) => byUrl.set(String(r[COL.path]), i));
    const changed = new Set(), out = [], start = Date.now();
    let updated = 0;
    let store = {}, typeStore = {}, sharedStore = {}, sharedSkipped = [0, 0];
    try {
      const sp = JSON.parse(props.getProperty('STORE_PASS') || '{}');
      if (sp.pass === pass) { store = sp.m || {}; typeStore = sp.types || {}; sharedStore = sp.mShared || {}; sharedSkipped = sp.sharedSkipped || [0, 0]; }
    } catch (e) {}

    function typeGroup_(ext) {
      ext = String(ext || '').toLowerCase();
      if (ext === 'psd' || ext === 'psb') return 'Photoshop (.PSD)';
      if (ext === 'ai' || ext === 'eps') return 'Illustrator (.AI)';
      if (ext === 'pdf') return 'PDF';
      if (ext === 'mp4' || ext === 'mov' || ext === 'avi') return 'Video';
      if (ext === 'png' || ext === 'jpg' || ext === 'jpeg' || ext === 'webp' || ext === 'svg') return 'Images';
      if (ext === 'indd' || ext === 'cdr') return 'InDesign / Corel';
      return 'Other';
    }

    function touch(i, parts, title) {
      const r = data[i], client = parts[0] || NO_FOLDER, folder = parts.join(' / ');
      if (String(r[COL.job]) !== title || String(r[COL.folder]) !== folder || String(r[COL.client]) !== client) {
        r[COL.job] = title; r[COL.folder] = folder; r[COL.client] = client; updated++;
      }
      if (r[COL.seen] !== 'manual') r[COL.seen] = pass;
      changed.add(i);
    }

    while (queue.length && Date.now() - start < RUN_LIMIT) {
      let [fid, path, sharedFlag] = queue.shift();
      let folder;
      try { folder = DriveApp.getFolderById(fid); } catch (e) { continue; }
      const isShared = String(sharedFlag) === '1' || String(path).indexOf('SHARED::') === 0;
      if (String(path).indexOf('SHARED::') === 0) path = String(path).slice(8);
      const parts = path ? String(path).split(' / ') : [];
      if (isShared && parts.length === 1) {
        const u = folder.getUrl();
        if (byUrl.has(u)) touch(byUrl.get(u), parts, folder.getName());
        else { byUrl.set(u, -1); out.push(row_(folder.getLastUpdated(), parts, folder.getName(), u, 'Folder', '', pass)); }
      }

      const files = folder.getFiles();
      while (files.hasNext()) {
        const f = files.next(), name = f.getName(), url = f.getUrl();
        if (SKIP.test(name) || isOwn_(name, url)) continue;
        let mime = '';
        try { mime = String(f.getMimeType() || ''); } catch (e0) {}
        if (mime === 'application/vnd.google-apps.shortcut') continue;
        const ext = (name.match(/\.([a-z0-9]+)$/i) || [, ''])[1].toLowerCase();
        try {
          const fSize = f.getSize() || 0;
          let owEmail = '';
          if (!isShared && me) {
            try {
              const ow = f.getOwner();
              if (ow && ow.getEmail) owEmail = String(ow.getEmail() || '').toLowerCase();
            } catch (e2) {}
          }
          const ownedByMe = !isShared && !!me && owEmail === me;
          if (ownedByMe) {
            const top = parts[0] || NO_FOLDER, st = store[top] || (store[top] = [0, 0, 0]);
            st[0] += fSize; st[1]++; st[2] = Math.max(st[2] || 0, f.getLastUpdated().getTime());
            const tg = typeGroup_(ext), ts = typeStore[tg] || (typeStore[tg] = [0, 0]);
            ts[0] += fSize; ts[1]++;
          } else {
            sharedSkipped[0] += fSize; sharedSkipped[1]++;
            const top = parts[0] || NO_FOLDER, ss2 = sharedStore[top] || (sharedStore[top] = [0, 0, 0]);
            ss2[0] += fSize; ss2[1]++; ss2[2] = Math.max(ss2[2] || 0, f.getLastUpdated().getTime());
          }
        } catch (e) {}
        const title = name.replace(/\.[^.]+$/, '');
        if (byUrl.has(url)) { const i = byUrl.get(url); if (i >= 0) touch(i, parts, title); continue; }
        byUrl.set(url, -1);
        out.push(row_(f.getLastUpdated(), parts, title, url, ext ? ext.toUpperCase() : 'Doc / other', name, pass));
      }
      const subs = folder.getFolders();
      while (subs.hasNext()) {
        const s = subs.next(), sp = parts.concat(s.getName()), url = s.getUrl();
        if (byUrl.has(url)) { const i = byUrl.get(url); if (i >= 0) touch(i, sp, s.getName()); }
        else { byUrl.set(url, -1); out.push(row_(s.getLastUpdated(), sp, s.getName(), url, 'Folder', '', pass)); }
        queue.push([s.getId(), sp.join(' / '), isShared ? '1' : '0']);
      }
    }

    if (changed.size) {
      const cols = ['client', 'job', 'folder', 'seen'];
      cols.forEach(c => sh.getRange(2, COL[c] + 1, data.length, 1).setNumberFormat('@').setValues(data.map(r => [safe_(r[COL[c]])])));
    }
    addRows_(sh, out);

    try {
      props.setProperty('STORE_PASS', JSON.stringify({ pass: pass, m: store, mShared: sharedStore, types: typeStore, sharedSkipped: sharedSkipped }));
      if (!queue.length) props.setProperty('STORAGE', JSON.stringify({ at: today_(), m: store, mShared: sharedStore, types: typeStore, sharedSkipped: sharedSkipped }));
    } catch (e) {}
    if (!q) { q = ss.insertSheet('_scan'); q.hideSheet(); }
    q.clearContents();
    let removed = 0;
    if (queue.length) {
      q.getRange(1, 1, queue.length, 3).setNumberFormat('@').setValues(queue);
    } else {
      props.setProperty('LAST_FULL_SCAN', today_());
      removed = moveRemoved_(sh, pass);
    }
    return { added: out.length, updated: updated, removed: removed, done: !queue.length, left: queue.length };
  } finally {
    cache.remove('SCAN_ACTIVE');
    lock.releaseLock();
  }
}

function moveRemoved_(sh, pass) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const data = sh.getRange(2, 1, last - 1, HEAD.length).getValues();
  const scanned = data.filter(r => r[COL.seen] && r[COL.seen] !== 'manual');
  const gone = scanned.filter(r => r[COL.seen] !== pass);
  if (!gone.length || gone.length > scanned.length * 0.3) return 0;
  const keep = data.filter(r => !(r[COL.seen] && r[COL.seen] !== 'manual' && r[COL.seen] !== pass));
  const ss = sh.getParent();
  let rm = ss.getSheetByName('Removed');
  if (!rm) { rm = ss.insertSheet('Removed'); rm.getRange(1, 1, 1, HEAD.length + 1).setValues([HEAD.concat('removed on')]).setFontWeight('bold'); rm.setFrozenRows(1); }
  rm.getRange(rm.getLastRow() + 1, 1, gone.length, HEAD.length + 1).setNumberFormat('@').setValues(gone.map(r => r.map(String).concat(today_())));
  sh.getRange(2, 1, last - 1, HEAD.length).clearContent();
  if (keep.length) sh.getRange(2, 1, keep.length, HEAD.length).setNumberFormat('@').setValues(keep.map(r => r.map(v => safe_(v))));
  return gone.length;
}

function getStorage(token) {
  check_(token);
  return readStorage_();
}

function readStorage_() {
  let s = null;
  try { s = JSON.parse(PropertiesService.getScriptProperties().getProperty('STORAGE') || 'null'); } catch (e) {}
  let quota = null;
  try { quota = { used: DriveApp.getStorageUsed(), limit: DriveApp.getStorageLimit() }; } catch (e) {}
  if (!s || !s.m) return { at: '', rows: [], sharedRows: [], types: [], sharedSkipped: [0, 0], quota: quota };
  const groups = rules_().filter(r => r[0] === 'group').map(r => [String(r[1]).toLowerCase(), r[2]]);
  const mainOf = c => { const l = String(c).toLowerCase(); const g = groups.find(x => l.indexOf(x[0]) >= 0); return g ? g[1] : c; };
  const t = {}, tsMap = {};
  Object.keys(s.m).forEach(k => { const c = mainOf(k), v = t[c] || (t[c] = [0, 0, 0]); v[0] += +s.m[k][0] || 0; v[1] += +s.m[k][1] || 0; v[2] = Math.max(v[2], +s.m[k][2] || 0); });
  if (s.mShared) {
    Object.keys(s.mShared).forEach(k => { const c = mainOf(k), v = tsMap[c] || (tsMap[c] = [0, 0, 0]); v[0] += +s.mShared[k][0] || 0; v[1] += +s.mShared[k][1] || 0; v[2] = Math.max(v[2], +s.mShared[k][2] || 0); });
  }
  const day = ms => ms ? Utilities.formatDate(new Date(ms), Session.getScriptTimeZone(), 'yyyy-MM-dd') : '';
  const types = s.types ? Object.keys(s.types).map(k => [k, s.types[k][0], s.types[k][1]]).sort((a, b) => b[1] - a[1]) : [];
  const folderUrls = {};
  try {
    const sh = sheet_();
    if (sh.getLastRow() >= 2) {
      const vals = sh.getRange(2, 1, sh.getLastRow() - 1, HEAD.length).getValues();
      vals.forEach(r => {
        if (String(r[COL.type]) === 'Folder' && String(r[COL.folder]) === mainOf(r[COL.client])) {
          folderUrls[mainOf(r[COL.client])] = String(r[COL.path]);
        }
      });
    }
  } catch (e) {}
  return {
    at: s.at,
    quota: quota,
    sharedSkipped: s.sharedSkipped || [0, 0],
    types: types,
    rows: Object.keys(t).map(c => [c, t[c][0], t[c][1], day(t[c][2]), folderUrls[c] || '']).sort((a, b) => b[1] - a[1]),
    sharedRows: Object.keys(tsMap).map(c => [c, tsMap[c][0], tsMap[c][1], day(tsMap[c][2]), folderUrls[c] || '']).sort((a, b) => b[1] - a[1])
  };
}

function getFolderItems(token, client, folderPath) {
  check_(token);
  const sh = sheet_();
  if (sh.getLastRow() < 2) return { folderUrl: '', subfolders: [], files: [] };
  const tz = Session.getScriptTimeZone();
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, HEAD.length).getValues();
  const groups = rules_().filter(r => r[0] === 'group').map(r => [String(r[1]).toLowerCase(), r[2]]);
  const mainOf = c => { const l = String(c).toLowerCase(); const g = groups.find(x => l.indexOf(x[0]) >= 0); return g ? g[1] : String(c).trim(); };
  const targetMain = String(client || '').trim();
  const basePath = String(folderPath || targetMain).trim();
  const prefix = basePath + ' / ';
  const day = d => d instanceof Date ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : String(d).slice(0, 10);

  let folderUrl = '';
  const subMap = {};
  const files = [];

  v.forEach(r => {
    const cMain = mainOf(r[COL.client]);
    if (cMain !== targetMain || isOwn_(r[COL.job], r[COL.path])) return;
    const fPath = String(r[COL.folder] || '');
    const type = String(r[COL.type] || '');
    const url = String(r[COL.path] || '');
    if (type === 'Folder' && fPath === basePath) { folderUrl = url; return; }
    if (fPath.indexOf(prefix) === 0) {
      const subName = fPath.slice(prefix.length).split(' / ')[0];
      const subFull = prefix + subName;
      const cur = subMap[subName] || (subMap[subName] = { name: subName, path: subFull, url: '', items: 0, date: '' });
      if (type === 'Folder' && fPath === subFull) cur.url = url;
      else cur.items++;
      const d = day(r[COL.date]);
      if (d > cur.date) cur.date = d;
    } else if (type !== 'Folder' && (fPath === basePath || (!fPath && basePath === targetMain))) {
      files.push({ name: String(r[COL.job]), type: type, url: url, date: day(r[COL.date]) });
    }
  });

  const subfolders = Object.keys(subMap).map(k => subMap[k]).sort((a, b) => a.name.localeCompare(b.name));
  files.sort((a, b) => b.date.localeCompare(a.date));
  return { folderUrl: folderUrl, path: basePath, subfolders: subfolders, files: files };
}

function row_(updated, parts, title, url, type, fullName, pass) {
  const text = (fullName + ' ' + title + ' ' + parts.join(' ')).toLowerCase();
  const ext = type === 'Folder' || type === 'Doc / other' ? '' : type.toLowerCase();
  return [
    newId_(),
    Utilities.formatDate(updated, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
    parts[0] || NO_FOLDER,
    title,
    type === 'Folder' ? 'Not set' : guessMedium_(text, ext),
    type === 'Folder' ? '' : guessSize_(text),
    url,
    parts.slice(1).concat(ext ? [ext] : []).join(', ').toLowerCase(),
    parts.join(' / '),
    type,
    '', '', today_(), pass || ''
  ];
}

function guessMedium_(t, ext) {
  if (/\b(lp|landing|web|website|insta|instagram|social|post|story|reel|banner|ads?|figma|ui|thumbnail|youtube)\b/.test(t)) return 'Web';
  if (/\b(print|a[0-6]|brochure|flyer|leaflet|card|label|box|pouch|packaging|hoarding|catalogue|menu|letterhead|standee|poster|signage|sticker)\b/.test(t)) return 'Print';
  if (['png', 'jpg', 'jpeg', 'gif', 'mp4', 'mov', 'webp', 'fig', 'html'].includes(ext)) return 'Web';
  if (['indd', 'cdr', 'idml', 'eps', 'tif', 'tiff'].includes(ext)) return 'Print';
  return 'Not set';
}

function guessSize_(t) {
  const a = t.match(/\ba([0-6])\b/);
  if (a) return 'A' + a[1];
  if (/visiting|business card|\bvc\b/.test(t)) return 'Visiting card';
  if (/letterhead/.test(t)) return 'Letterhead';
  if (/\blp\b|landing/.test(t)) return 'Landing page';
  if (/story|reel/.test(t)) return 'Instagram story';
  if (/insta|\bpost\b/.test(t)) return 'Instagram post';
  if (/thumbnail/.test(t)) return 'YouTube thumbnail';
  if (/banner/.test(t)) return 'Banner';
  if (/box|pouch|label|die/.test(t)) return 'Custom die';
  if (/website|\bweb\b/.test(t)) return 'Website';
  return '';
}

function newId_() { return Utilities.getUuid().slice(0, 8); }
function today_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function safe_(v) { v = String(v == null ? '' : v); return /^[=+\-@]/.test(v) ? "'" + v : v; }

function addRows_(sh, rows) {
  if (!rows.length) return;
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, HEAD.length).setNumberFormat('@').setValues(rows.map(x => x.map(safe_)));
}
function writeRow_(sh, n, row) {
  sh.getRange(n, 1, 1, HEAD.length).setNumberFormat('@').setValues([row.map(safe_)]);
}
function findRow_(sh, id) {
  const hit = sh.getRange('A:A').createTextFinder(String(id)).matchEntireCell(true).findNext();
  return hit ? hit.getRow() : 0;
}
