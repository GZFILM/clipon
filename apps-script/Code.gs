/**
 * קליפון — הסקריפט שמקבל את החומרים מדף הלקוח ושומר אותם ב-Google Drive.
 *
 * מבנה התיקיות שנוצר ב-Drive:
 *   קליפון/
 *     זהר_סנדר_יום_הולדת_60/
 *       01_ינקות/001.jpg, 002.jpg ...
 *       02_גן/...
 *       NN_השלמות/
 *       AI_סרטון/
 *       מוזיקה_והערות.txt   (כל משלוח נוסף מתווסף לסוף הקובץ)
 *
 * התקנה: ראו README.md במאגר.
 */

const ROOT_NAME = 'קליפון';            // התיקייה הראשית ב-Drive
const NOTES_FILE = 'מוזיקה_והערות.txt';
const NOTIFY_BY_EMAIL = true;           // מייל אליך בכל פעם שלקוח שולח
const TZ = 'Asia/Jerusalem';

/* ---------- כניסה ---------- */

function doGet() {
  return out({ ok: true, msg: 'קליפון פועל' });
}

function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents);
    switch (b.action) {
      case 'begin':  return out(begin(b));
      case 'file':   return out(saveFile(b));
      case 'start':  return out(startUpload(b));
      case 'starts': return out(startUploads(b));
      case 'chunk':  return out(putChunk(b));
      case 'status': return out(uploadStatus(b));
      case 'notes':  return out(addNotes(b));
    }
    return out({ ok: false, error: 'unknown action' });
  } catch (err) {
    return out({ ok: false, error: String((err && err.message) || err) });
  }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ---------- Drive ---------- */

// Every call goes through the Drive API, because the narrow drive.file permission
// (only files this script created) does not work with DriveApp.
const API = 'https://www.googleapis.com/drive/v3/';
const FOLDER = 'application/vnd.google-apps.folder';

function auth() { return { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }; }

function check(res) {
  const code = res.getResponseCode();
  if (code < 200 || code > 299) throw new Error('drive ' + code + ' ' + res.getContentText().slice(0, 200));
  return res;
}

function drive(method, path, body) {
  const o = { method: method, headers: auth(), muteHttpExceptions: true };
  if (body) { o.contentType = 'application/json; charset=UTF-8'; o.payload = JSON.stringify(body); }
  return JSON.parse(check(UrlFetchApp.fetch(API + path, o)).getContentText() || '{}');
}

// All files that match a Drive query, across pages.
function find(q) {
  let out = [], token = '';
  do {
    const r = drive('get', 'files?spaces=drive&pageSize=1000&orderBy=createdTime&fields=' +
      encodeURIComponent('nextPageToken,files(id,name,mimeType)') + '&q=' + encodeURIComponent(q) +
      (token ? '&pageToken=' + encodeURIComponent(token) : ''));
    out = out.concat(r.files || []); token = r.nextPageToken || '';
  } while (token);
  return out;
}

function esc(s) { return String(s).replace(/\\/g, '\\\\').replace(/'/g, "\\'"); }

/* ---------- תיקיות ---------- */

function clean(s) {
  return String(s || '').replace(/[\/\\]/g, '-').trim().slice(0, 120) || 'ללא_שם';
}

function checkId(id) {
  if (!/^[\w-]{10,}$/.test(String(id))) throw new Error('bad folder');
  return String(id);
}

function createFolder(name, parentId) {
  return drive('post', 'files?fields=id', { name: name, mimeType: FOLDER, parents: [parentId] }).id;
}

function rootId() {
  const props = PropertiesService.getScriptProperties();
  const saved = props.getProperty('ROOT');
  if (saved) {
    const res = UrlFetchApp.fetch(API + 'files/' + saved + '?fields=trashed', { headers: auth(), muteHttpExceptions: true });
    if (res.getResponseCode() === 200) { if (!JSON.parse(res.getContentText()).trashed) return saved; }
    else if (res.getResponseCode() !== 404) check(res);   // a passing Drive error must not create a second folder
  }
  const hit = find("name = '" + esc(ROOT_NAME) + "' and mimeType = '" + FOLDER + "' and 'root' in parents and trashed = false")[0];
  const id = hit ? hit.id : createFolder(ROOT_NAME, 'root');
  props.setProperty('ROOT', id);
  return id;
}

// Only accept folders that sit inside the Clipon root, `depth` levels down,
// so nobody can use the page to write anywhere else in your Drive.
function assertInRoot(id, depth) {
  let f = checkId(id);
  for (let i = 0; i < depth; i++) {
    const p = drive('get', 'files/' + f + '?fields=parents').parents;
    if (!p || !p.length) throw new Error('bad folder');
    f = p[0];
  }
  if (f !== rootId()) throw new Error('bad folder');
}

/* ---------- פעולות ---------- */

// Creates the client folder and all chapter folders; returns their ids and how
// many files each already holds (so new files continue the numbering).
function begin(b) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const root = rootId(), name = clean(b.client);
    const hit = find("name = '" + esc(name) + "' and mimeType = '" + FOLDER + "' and '" + root + "' in parents and trashed = false")[0];
    const clientId = hit ? hit.id : createFolder(name, root);
    const have = {};
    if (hit) find("'" + clientId + "' in parents and mimeType = '" + FOLDER + "' and trashed = false")
      .forEach(function (f) { if (!have[f.name]) have[f.name] = f.id; });
    const names = (b.folders || []).slice(0, 80).map(clean);
    const count = {}, missing = [];
    names.forEach(function (n) {
      if (count[n] !== undefined) return;
      count[n] = 0;
      if (have[n]) count[n] = find("'" + have[n] + "' in parents and trashed = false").length;
      else missing.push(n);
    });
    // All new chapter folders are created in parallel, so the client does not wait for them one by one.
    if (missing.length) UrlFetchApp.fetchAll(missing.map(function (n) {
      return { url: API + 'files?fields=id', method: 'post', headers: auth(), contentType: 'application/json; charset=UTF-8',
        payload: JSON.stringify({ name: n, mimeType: FOLDER, parents: [clientId] }), muteHttpExceptions: true };
    })).forEach(function (res, i) {
      have[missing[i]] = res.getResponseCode() === 200 ? JSON.parse(res.getContentText()).id : createFolder(missing[i], clientId);
    });
    const folders = names.map(function (n) { return have[n]; }), counts = names.map(function (n) { return count[n]; });
    return { ok: true, clientId: clientId, folders: folders, counts: counts };
  } finally { lock.releaseLock(); }
}

// A small file in one request.
function saveFile(b) {
  const bytes = Utilities.base64Decode(b.data);
  const session = startUpload({ folderId: b.folderId, name: b.name, mime: b.mime, size: bytes.length }).session;
  check(UrlFetchApp.fetch(session, { method: 'put', contentType: b.mime || 'application/octet-stream', payload: bytes, muteHttpExceptions: true }));
  return { ok: true };
}

// Opens a Drive resumable upload; the bytes then come through putChunk.
function startUpload(b) { return { ok: true, session: openUploads([b])[0] }; }

// Opens uploads for several files at once. The page then sends the bytes straight to Drive,
// which allows it only when the upload was opened with the page's own address as Origin.
function startUploads(b) { return { ok: true, sessions: openUploads((b.items || []).slice(0, 20), b.origin) }; }

const PAGES = /^(https:\/\/gzfilm\.github\.io|http:\/\/(localhost|127\.0\.0\.1):\d+)$/;

function openUploads(items, origin) {
  const seen = {};
  items.forEach(function (f) { if (!seen[f.folderId]) { assertInRoot(f.folderId, 2); seen[f.folderId] = true; } });
  return UrlFetchApp.fetchAll(items.map(function (f) {
    const headers = auth();
    headers['X-Upload-Content-Type'] = f.mime || 'application/octet-stream';
    headers['X-Upload-Content-Length'] = String(f.size);
    if (PAGES.test(String(origin))) headers.Origin = origin;
    return {
      url: 'https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable', method: 'post', headers: headers,
      contentType: 'application/json; charset=UTF-8', muteHttpExceptions: true,
      payload: JSON.stringify({ name: clean(f.name), parents: [checkId(f.folderId)] })
    };
  })).map(function (res) {
    if (res.getResponseCode() !== 200) throw new Error('start ' + res.getResponseCode() + ' ' + res.getContentText().slice(0, 200));
    return lower(res.getAllHeaders())['location'];
  });
}

function putChunk(b) {
  checkSession(b.session);
  const bytes = Utilities.base64Decode(b.data);
  const res = UrlFetchApp.fetch(b.session, {
    method: 'put',
    contentType: 'application/octet-stream',
    payload: bytes,
    headers: { 'Content-Range': 'bytes ' + b.start + '-' + (b.start + bytes.length - 1) + '/' + b.size },
    muteHttpExceptions: true,
    followRedirects: false
  });
  return progress(res);
}

// Asks Drive how much of a big file already arrived (used after a dropped connection).
function uploadStatus(b) {
  checkSession(b.session);
  const res = UrlFetchApp.fetch(b.session, {
    method: 'put',
    headers: { 'Content-Range': 'bytes */' + b.size },
    muteHttpExceptions: true,
    followRedirects: false
  });
  return progress(res);
}

function progress(res) {
  const code = res.getResponseCode();
  if (code === 200 || code === 201) return { ok: true, done: true };
  if (code === 308) {
    const r = lower(res.getAllHeaders())['range'];
    const m = r && String(r).match(/bytes=0-(\d+)/);
    return { ok: true, done: false, next: m ? Number(m[1]) + 1 : 0 };
  }
  throw new Error('chunk ' + code + ' ' + res.getContentText().slice(0, 200));
}

function checkSession(s) {
  if (!/^https:\/\/www\.googleapis\.com\/upload\/drive\/v3\/files\?/.test(String(s))) throw new Error('bad session');
}

function lower(h) {
  const o = {}; Object.keys(h).forEach(function (k) { o[k.toLowerCase()] = h[k]; }); return o;
}

// Appends this send's title, songs and notes to the client's text file.
function addNotes(b) {
  assertInRoot(b.clientId, 1);
  const text = String(b.text || '').slice(0, 100000);
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    let id = (find("name = '" + esc(NOTES_FILE) + "' and '" + b.clientId + "' in parents and trashed = false")[0] || {}).id, before = '';
    if (id) before = check(UrlFetchApp.fetch(API + 'files/' + id + '?alt=media', { headers: auth(), muteHttpExceptions: true })).getContentText('UTF-8');
    else id = drive('post', 'files?fields=id', { name: NOTES_FILE, mimeType: 'text/plain', parents: [b.clientId] }).id;
    check(UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files/' + id + '?uploadType=media', {
      method: 'patch', headers: auth(), contentType: 'text/plain; charset=UTF-8',
      payload: before ? before + '\n\n' + text : text, muteHttpExceptions: true
    }));
  } finally { lock.releaseLock(); }

  if (NOTIFY_BY_EMAIL) {
    try {
      const client = drive('get', 'files/' + b.clientId + '?fields=name');
      const me = drive('get', 'about?fields=user').user.emailAddress;
      // authuser opens the folder in this account, also on a phone signed in to several accounts.
      const link = 'https://drive.google.com/drive/folders/' + b.clientId + '?authuser=' + encodeURIComponent(me);
      MailApp.sendEmail(me,
        'קליפון: הגיעו חומרים — ' + client.name,
        text + '\n\nהתיקייה ב-Drive: ' + link + '\n' +
        Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm'));
    } catch (e) { console.error(e); }
  }
  return { ok: true };
}

// Run this once from the editor (▶) to approve Drive + email access before deploying.
function setup() {
  Logger.log('תיקיית קליפון: https://drive.google.com/drive/folders/' + rootId());
}
