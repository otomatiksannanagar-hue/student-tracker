// @ts-nocheck
/* =====================================================================
 *  STUDENT PROGRESS TRACKER — Supabase Edge Function "app"
 *  Paste this whole file as the function "app" (or let GitHub deploy it).
 *  Settings come from Edge Function secrets (see the guide).
 * ===================================================================== */
import postgres from 'npm:postgres@3.4.5';
import { createClient } from 'npm:@supabase/supabase-js@2.45.4';

/* =====================================================================
 *  PLATFORM LAYER — runs the app's business logic (Code.gs) on Supabase.
 *  The logic was written for Google Sheets; this layer gives it the same
 *  "SpreadsheetApp / DriveApp / ..." it expects, backed by Postgres tables
 *  and Supabase Storage. Every request:
 *    1. loads only the tables the action needs (learned automatically),
 *    2. runs the action in memory,
 *    3. saves only the rows that changed, inside one database transaction.
 * ===================================================================== */

class NeedTable { constructor(name) { this.name = name; } }
class NeedFile { constructor(id) { this.id = id; } }

function b64ToBytes(s) {
  const bin = atob(String(s || ''));
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}
function bytesToB64(b) {
  if (typeof b === 'string') return b;
  let s = '';
  const CH = 0x8000;
  for (let i = 0; i < b.length; i += CH) s += String.fromCharCode.apply(null, b.subarray(i, i + CH));
  return btoa(s);
}

/** Builds Google-Apps-Script-like services over in-memory copies of the tables. */
function createServices(ctx) {
  const { env } = ctx;
  const sheetApi = (name) => {
    if (!ctx.schema[name]) return null;
    if (!ctx.work.has(name)) {
      if (!ctx.base.has(name)) throw new NeedTable(name);
      ctx.work.set(name, { rows: ctx.base.get(name).map((r) => ({ id: r.id, vals: r.vals.slice(), dirty: false })), deleted: [] });
    }
    const t = ctx.work.get(name), head = ctx.schema[name], n = head.length;
    const range = (r, c, nr, nc) => ({
      setValues(v) {
        for (let i = 0; i < nr; i++) {
          const idx = r - 2 + i;
          if (idx < 0) continue;                       // header row: fixed by the database schema
          while (t.rows.length <= idx) t.rows.push({ id: null, vals: new Array(n).fill(''), dirty: true });
          const row = t.rows[idx];
          for (let j = 0; j < nc; j++) if (c - 1 + j < n) row.vals[c - 1 + j] = v[i][j] === null || v[i][j] === undefined ? '' : String(v[i][j]);
          row.dirty = true;
        }
        return this;
      },
      getValues() {
        const out = [];
        for (let i = 0; i < nr; i++) {
          const idx = r - 2 + i;
          out.push(idx < 0 ? head.slice(c - 1, c - 1 + nc) : (t.rows[idx] ? t.rows[idx].vals.slice(c - 1, c - 1 + nc) : new Array(nc).fill('')));
        }
        return out;
      },
      setNumberFormat() { return this; }, setFontWeight() { return this; },
    });
    const api = {
      getName: () => name,
      getDataRange: () => ({ getValues: () => [head.slice()].concat(t.rows.map((x) => x.vals.slice())) }),
      getRange: (r, c, nr, nc) => range(r, c, nr || 1, nc || 1),
      getLastRow: () => t.rows.length + 1,
      getMaxRows: () => t.rows.length + 1000,
      setFrozenRows() {}, setName() { return api; },
      deleteRow: (r) => { const x = t.rows.splice(r - 2, 1)[0]; if (x && x.id) t.deleted.push(x.id); },
    };
    return api;
  };
  const ss = {
    getSheetByName: sheetApi, insertSheet: sheetApi, getSheets: () => [], deleteSheet() {},
    getSpreadsheetTimeZone: () => env.TZ || 'Asia/Kolkata', getId: () => 'db', getUrl: () => '',
  };
  const SpreadsheetApp = {
    getActive: () => ss, getActiveSpreadsheet: () => ss, flush() {},
    create() { throw new Error('Excel files are made in the browser in this version.'); },
  };
  const fmtCache = {};
  const Utilities = {
    formatDate(d, tz, p) {
      const f = fmtCache[tz] || (fmtCache[tz] = new Intl.DateTimeFormat('en-CA', { timeZone: tz, year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', hourCycle: 'h23' }));
      const x = {}; f.formatToParts(d).forEach((q) => { x[q.type] = q.value; });
      return x.year + '-' + x.month + '-' + x.day + (p.indexOf('HH') >= 0 ? ' ' + x.hour + ':' + x.minute : '');
    },
    getUuid: () => crypto.randomUUID(),
    base64Decode: (s) => b64ToBytes(s),
    base64Encode: (b) => bytesToB64(b),
    newBlob: (data, mime, name) => ({ bytes: data, mime, name }),
  };
  const CacheService = { getScriptCache: () => ({
    get: (k) => (ctx.cache.has(k) ? ctx.cache.get(k) : null),
    put: (k, v, ttl) => { ctx.cache.set(k, v); ctx.out.sessPut.push({ k, v, ttl: ttl || 21600 }); },
    remove: (k) => { ctx.cache.delete(k); ctx.out.sessDel.push(k); },
  }) };
  const LockService = { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) };
  const fileObj = (id) => {
    const parts = String(id).split(':'), bucket = parts[0], path = parts.slice(1).join(':');
    const known = bucket === 'files' || bucket === 'private';
    const need = () => { if (!known) throw new Error('This file is not stored in this app'); const f = ctx.files.get(id); if (!f) throw new NeedFile(id); return f; };
    return {
      getId: () => id, getMimeType: () => need().mime,
      getBlob: () => { const f = need(); return { getBytes: () => f.bytes, getContentType: () => f.mime }; },
      getAs: () => { const f = need(); if (f.mime !== 'application/pdf') throw new Error('Only PDF can be shown'); return { getBytes: () => f.bytes, getContentType: () => f.mime }; },
      setSharing() {}, moveTo() {}, getOwner: () => ({ getEmail: () => env.OWNER_EMAIL || 'owner' }),
      setTrashed: (v) => { if (v && known) ctx.out.fileDel.push({ bucket, path }); },
    };
  };
  const folder = (id) => ({
    getId: () => id, getName: () => id,
    getFoldersByName: (n) => { let used = false; return { hasNext: () => !used, next: () => { used = true; return folder(id + '/' + n); } }; },
    createFolder: (n) => folder(id + '/' + n),
    createFile: (blob) => { const path = id + '/' + Utilities.getUuid().slice(0, 8) + '-' + String(blob.name || 'file').replace(/[^\w.\-]+/g, '_'); ctx.out.uploads.push({ bucket: 'files', path, bytes: blob.bytes, mime: blob.mime }); return fileObj('files:' + path); },
  });
  const DriveApp = {
    createFolder: (n) => folder('app'), getFolderById: () => folder('app'),
    getFileById: (id) => fileObj(id),
    Access: { ANYONE_WITH_LINK: 1, PRIVATE: 0 }, Permission: { VIEW: 1, NONE: 0 },
  };
  const ScriptApp = { getProjectTriggers: () => [{ getHandlerFunction: () => 'cleanupRecordings' }], newTrigger: () => ({ timeBased: () => ({ everyDays: () => ({ atHour: () => ({ create() {} }) }) }) }) };
  const Session = { getEffectiveUser: () => ({ getEmail: () => env.OWNER_EMAIL || 'owner' }) };
  const HtmlService = { createHtmlOutputFromFile: () => ({ setTitle() { return this; }, addMetaTag() { return this; } }) };
  const Logger = { log: (...a) => console.log(...a) };
  const PLATFORM = {
    upload: (bucket, path, bytes, mime) => ctx.out.uploads.push({ bucket, path, bytes, mime }),
    url: (bucket, path) => bucket === 'private'
      ? env.SUPABASE_URL + '/storage/v1/object/private/' + path
      : env.SUPABASE_URL + '/storage/v1/object/public/files/' + path,
  };
  return { SpreadsheetApp, DriveApp, Utilities, CacheService, LockService, ScriptApp, Session, HtmlService, Logger, PLATFORM };
}

/* --------------------------------------------------------------------- */

/** The request handler. `db` and `storage` are small adapters (Postgres + Supabase Storage in production). */
function createDispatcher({ db, storage, env, makeApp }) {
  const learned = {};            // action -> tables it used last time (loaded in advance next time)
  let schema = null, ready = false;
  const probe = () => makeApp(createServices({ env, schema: {}, base: new Map(), work: new Map(), cache: new Map(), files: new Map(), out: {} }));
  const getSchema = () => schema || (schema = probe().SCHEMA);

  async function run(key, fn, { write, token, preload } = {}) {
    const sch = getSchema();
    const exec = async (tx) => {
      const base = new Map(), files = new Map(), cache = new Map();
      const want = new Set([...(learned[key] || []), ...(preload || [])]);
      await Promise.all([...want].filter((n) => sch[n]).map(async (n) => base.set(n, await db.load(tx, n, sch[n]))));
      if (token) { const sess = await db.getSession(tx, token); if (sess) cache.set('t_' + token, sess); }
      let ctx, result;
      for (let attempt = 0; attempt < 60; attempt++) {
        ctx = { env, schema: sch, base, work: new Map(), cache: new Map(cache), files, out: { uploads: [], fileDel: [], sessPut: [], sessDel: [] } };
        try { result = fn(makeApp(createServices(ctx))); break; }
        catch (e) {
          if (e instanceof NeedTable) { base.set(e.name, await db.load(tx, e.name, sch[e.name])); continue; }
          if (e instanceof NeedFile) {
            const p = String(e.id).split(':');
            const f = await storage.download(p[0], p.slice(1).join(':'));
            if (!f) throw new Error('The file is missing from storage');
            files.set(e.id, f); continue;
          }
          throw e;
        }
      }
      learned[key] = [...base.keys()];
      // save files first, then the changed rows
      for (const u of ctx.out.uploads) await storage.upload(u.bucket, u.path, u.bytes, u.mime);
      for (const [name, t] of ctx.work) {
        const ins = t.rows.filter((r) => !r.id).map((r) => r.vals);
        const upd = t.rows.filter((r) => r.id && r.dirty).map((r) => ({ id: r.id, vals: r.vals }));
        if (ins.length || upd.length || t.deleted.length) await db.save(tx, name, sch[name], ins, upd, t.deleted);
      }
      for (const s of ctx.out.sessPut) if (s.k.indexOf('t_') === 0) await db.putSession(tx, s.k.slice(2), s.v, s.ttl);
      for (const k of ctx.out.sessDel) if (k.indexOf('t_') === 0) await db.delSession(tx, k.slice(2));
      for (const d of ctx.out.fileDel) { try { await storage.remove(d.bucket, d.path); } catch (e) { /* already gone */ } }
      return result;
    };
    return write ? db.transaction(exec, true) : db.transaction(exec, false);
  }

  async function ensureSetup() {
    if (ready) return;
    const n = await db.count('Settings');
    if (!n) await run('setup', (app) => app.setup(), { write: true, preload: Object.keys(getSchema()) });
    ready = true;
  }

  const roleOf = async (token) => { const s = await db.transaction((tx) => db.getSession(tx, token), false); if (!s) return null; const u = JSON.parse(s); if (u.role === 'superadmin') { u.role = 'admin'; u.superadmin = true; } return u; };

  /* WhatsApp Cloud API (optional). Needs WA_TOKEN, WA_PHONE_ID and an approved template (WA_TEMPLATE, 2 text variables: institute, message). */
  const waOn = () => !!(env.WA_TOKEN && env.WA_PHONE_ID);
  async function waSend(phone, text, institute) {
    let to = String(phone || '').replace(/\D/g, '');
    if (to.length === 11 && to[0] === '0') to = to.slice(1);
    if (to.length === 10) to = (env.COUNTRY_CODE || '91') + to;
    const clean = (s) => String(s).replace(/[\n\t]+/g, ' ').replace(/ {4,}/g, '   ').slice(0, 1000);
    const res = await fetch('https://graph.facebook.com/v21.0/' + env.WA_PHONE_ID + '/messages', {
      method: 'POST', headers: { Authorization: 'Bearer ' + env.WA_TOKEN, 'Content-Type': 'application/json' },
      body: JSON.stringify({ messaging_product: 'whatsapp', to, type: 'template', template: { name: env.WA_TEMPLATE || 'institute_update',
        language: { code: env.WA_LANG || 'en' }, components: [{ type: 'body', parameters: [{ type: 'text', text: clean(institute) }, { type: 'text', text: clean(text) }] }] } }),
    });
    const j = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error('WhatsApp: ' + ((j.error && j.error.message) || res.status));
    return j;
  }

  /* Razorpay Payment Links (optional). Needs RAZORPAY_KEY_ID + RAZORPAY_KEY_SECRET; RAZORPAY_WEBHOOK_SECRET marks payments as paid automatically. */
  const rzpOn = () => !!(env.RAZORPAY_KEY_ID && env.RAZORPAY_KEY_SECRET);
  const phoneE164 = (p) => { let t = String(p || '').replace(/\D/g, ''); if (t.length === 11 && t[0] === '0') t = t.slice(1); if (t.length === 10) t = (env.COUNTRY_CODE || '91') + t; return t ? '+' + t : ''; };
  async function makePayLink(a, by) {
    const prep = await run('paylink-prep', (app) => app.payLinkPrep_(a));
    if (prep.existing && prep.existing.ShortURL) return Object.assign({ url: prep.existing.ShortURL, reused: true }, prep);
    const linkId = 'PL' + crypto.randomUUID().replace(/-/g, '').slice(0, 14).toUpperCase();
    const customer = { name: String(prep.student.ParentName || prep.student.Name).slice(0, 60) };
    const ph = phoneE164(prep.student.Phone1); if (ph) customer.contact = ph;
    if (/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(prep.student.Email)) customer.email = prep.student.Email;
    const body = { amount: Math.round(prep.amount * 100), currency: 'INR', accept_partial: false, reference_id: linkId,
      description: (prep.institute + ' – ' + prep.student.Name + ' – ' + prep.label).slice(0, 2048), customer,
      notify: { sms: false, email: false }, reminder_enable: false, notes: { StudentID: prep.student.StudentID, LinkID: linkId },
      expire_by: Math.floor(Date.now() / 1000) + 30 * 86400 };
    const res = await fetch('https://api.razorpay.com/v1/payment_links', { method: 'POST',
      headers: { Authorization: 'Basic ' + btoa(env.RAZORPAY_KEY_ID + ':' + env.RAZORPAY_KEY_SECRET), 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
    const j = await res.json().catch(() => ({}));
    if (!res.ok || !j.short_url) throw new Error('Razorpay: ' + ((j.error && j.error.description) || res.status));
    await run('paylink-save', (app) => app.savePayLink_({ LinkID: linkId, RzpID: j.id, StudentID: prep.student.StudentID, Amount: prep.amount, Towards: prep.towards,
      PurchaseID: prep.purchaseId, Label: prep.label, ShortURL: j.short_url, CreatedBy: by || '', LateFee: prep.late || 0 }), { write: true });
    return Object.assign({ url: j.short_url, reused: false }, prep);
  }
  async function hmacHex(secret, text) {
    const k = await crypto.subtle.importKey('raw', new TextEncoder().encode(secret), { name: 'HMAC', hash: 'SHA-256' }, false, ['sign']);
    const sig = await crypto.subtle.sign('HMAC', k, new TextEncoder().encode(text));
    return Array.from(new Uint8Array(sig)).map((b) => b.toString(16).padStart(2, '0')).join('');
  }
  /** Razorpay calls this when a link is paid: the payment is recorded and a receipt number is made. */
  async function razorpayWebhook(raw, signature) {
    if (!env.RAZORPAY_WEBHOOK_SECRET) throw new Error('Webhook secret not set');
    const expected = await hmacHex(env.RAZORPAY_WEBHOOK_SECRET, raw);
    if (!signature || expected.length !== String(signature).length || expected !== String(signature)) throw new Error('Bad signature');
    const ev = JSON.parse(raw);
    if (ev.event !== 'payment_link.paid') return { ignored: ev.event };
    const pl = (ev.payload && ev.payload.payment_link && ev.payload.payment_link.entity) || {};
    const pay = (ev.payload && ev.payload.payment && ev.payload.payment.entity) || {};
    const amount = (Number(pl.amount_paid) || Number(pay.amount) || 0) / 100;
    return run('rzp-paid', (app) => app.recordOnlinePayment_({ LinkID: pl.reference_id, RzpID: pl.id, PaymentID: pay.id, Amount: amount }), { write: true });
  }

  /* Google Drive for class recordings (optional). Needs GOOGLE_CLIENT_ID, GOOGLE_CLIENT_SECRET, GOOGLE_REFRESH_TOKEN (scope drive.file). */
  const driveOn = () => !!(env.GOOGLE_CLIENT_ID && env.GOOGLE_CLIENT_SECRET && env.GOOGLE_REFRESH_TOKEN);
  let gTok = null;
  async function gToken() {
    if (gTok && gTok.exp > Date.now() + 60000) return gTok.t;
    const res = await fetch('https://oauth2.googleapis.com/token', { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({ client_id: env.GOOGLE_CLIENT_ID, client_secret: env.GOOGLE_CLIENT_SECRET, refresh_token: env.GOOGLE_REFRESH_TOKEN, grant_type: 'refresh_token' }) });
    const j = await res.json().catch(() => ({}));
    if (!res.ok || !j.access_token) throw new Error('Google sign-in failed: ' + (j.error_description || j.error || res.status) + '. Check the Google secrets in Supabase.');
    gTok = { t: j.access_token, exp: Date.now() + (Number(j.expires_in) || 3000) * 1000 };
    return gTok.t;
  }
  async function gApi(path, opt = {}) {
    const t = await gToken();
    const res = await fetch('https://www.googleapis.com/drive/v3/' + path, Object.assign({}, opt, { headers: Object.assign({ Authorization: 'Bearer ' + t }, opt.json ? { 'Content-Type': 'application/json' } : {}, opt.headers || {}),
      body: opt.json ? JSON.stringify(opt.json) : opt.body }));
    if (res.status === 204) return {};
    const j = await res.json().catch(() => ({}));
    if (!res.ok) { const e = new Error('Google Drive: ' + ((j.error && j.error.message) || res.status)); e.status = res.status; throw e; }
    return j;
  }
  const FOLDER = 'application/vnd.google-apps.folder';
  const qs = (v) => String(v).replace(/\\/g, '\\\\').replace(/'/g, "\\'");
  async function driveFolder(name, parent) {
    const q = "name='" + qs(name) + "' and mimeType='" + FOLDER + "' and trashed=false" + (parent ? " and '" + parent + "' in parents" : '');
    const l = await gApi('files?fields=files(id)&q=' + encodeURIComponent(q));
    if (l.files && l.files.length) return l.files[0].id;
    return (await gApi('files?fields=id', { method: 'POST', json: Object.assign({ name, mimeType: FOLDER }, parent ? { parents: [parent] } : {}) })).id;
  }
  async function driveRoot(prep) {
    if (prep.root) { try { const f = await gApi('files/' + prep.root + '?fields=id,trashed'); if (!f.trashed) return prep.root; } catch (e) { if (e.status !== 404) throw e; } }
    const id = await driveFolder(prep.rootName, '');
    await run('drive-root', (app) => app.setSetting_('DriveRecFolder', id), { write: true });
    return id;
  }
  async function driveStart(a, u) {
    const prep = await run('drive-prep', (app) => app.drivePrep_(a, u));
    const origin = String(a.Origin || '').replace(/[/]+$/, '');
    if (!/^https?:[/][/][^/]+$/.test(origin)) throw new Error('Bad page address');
    const root = await driveRoot(prep), sub = await driveFolder(prep.folder, root);
    const ext = (String(a.Name || '').match(/\.(\w{2,5})$/) || ['', 'mp4'])[1];
    const res = await fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&fields=id', { method: 'POST',
      headers: { Authorization: 'Bearer ' + await gToken(), 'Content-Type': 'application/json; charset=UTF-8', 'X-Upload-Content-Type': a.Mime || 'video/mp4',
        'X-Upload-Content-Length': String(Number(a.Size) || 0), Origin: origin },
      body: JSON.stringify({ name: (prep.file + '.' + ext).slice(0, 200), parents: [sub] }) });
    const loc = res.headers.get('location');
    if (!res.ok || !loc) { const j = await res.json().catch(() => ({})); throw new Error('Google Drive: ' + ((j.error && j.error.message) || res.status)); }
    return { uploadUrl: loc, folder: prep.folder };
  }
  async function driveDone(a, u, token) {
    const prep = await run('drive-prep', (app) => app.drivePrep_(a, u));
    const id = String(a.FileId || '');
    if (!/^[\w-]{10,}$/.test(id)) throw new Error('Bad file id');
    await gApi('files/' + id + '/permissions?fields=id', { method: 'POST', json: { role: 'reader', type: 'anyone' } });
    const f = await gApi('files/' + id + '?fields=id,webViewLink');
    await run('api-saveOnlineClass', (app) => app.api(token, 'saveOnlineClass', { ClassID: a.ClassID, DriveFileId: id, RecordingURL: f.webViewLink }), { write: true, token });
    const old = String(prep.old || '');
    if (/^gdrive:/.test(old) && old.slice(7) !== id) { try { await gApi('files/' + old.slice(7), { method: 'DELETE' }); } catch (e) { /* already gone */ } }
    return { url: f.webViewLink, folder: prep.folder };
  }
  /** Nightly: deletes recordings past their date, plus anything older than RecordingDays left in the recordings folder. */
  async function driveClean(ids) {
    if (!driveOn()) return null;
    const out = { deleted: 0 };
    for (const id of ids || []) { try { await gApi('files/' + id, { method: 'DELETE' }); out.deleted++; } catch (e) { if (e.status !== 404) console.log('drive delete', id, e.message); } }
    const st = await run('settings', (app) => app.settings_());
    if (!st.DriveRecFolder) return out;
    const days = Math.max(1, parseInt(st.RecordingDays, 10) || 30);
    const cutoff = new Date(Date.now() - (days + 1) * 86400000).toISOString();
    const subs = await gApi('files?pageSize=1000&fields=files(id,createdTime)&q=' + encodeURIComponent("'" + st.DriveRecFolder + "' in parents and mimeType='" + FOLDER + "' and trashed=false"));
    for (const fo of subs.files || []) {
      const old = await gApi('files?pageSize=1000&fields=files(id)&q=' + encodeURIComponent("'" + fo.id + "' in parents and trashed=false and createdTime < '" + cutoff + "'"));
      for (const f of old.files || []) { try { await gApi('files/' + f.id, { method: 'DELETE' }); out.deleted++; } catch (e) { /* skip */ } }
      if (fo.createdTime < cutoff) {
        const left = await gApi('files?pageSize=1&fields=files(id)&q=' + encodeURIComponent("'" + fo.id + "' in parents and trashed=false"));
        if (!(left.files || []).length) { try { await gApi('files/' + fo.id, { method: 'DELETE' }); } catch (e) { /* skip */ } }
      }
    }
    return out;
  }

  const autoOn = () => String(env.AUTO_REMINDERS || '').toLowerCase() === 'yes';
  /** Which days get an automatic reminder: the chosen days before the due date (0 = due day), then every `repeat` days after it until paid. */
  function remindToday(daysTo, sentToday, before, repeat) {
    if (sentToday) return false;
    if (daysTo >= 0) return before.indexOf(daysTo) >= 0;
    return (-daysTo) % repeat === 0;
  }
  const niceDate = (d) => { const x = new Date(d + 'T00:00:00Z'); return isNaN(x) ? d : x.toLocaleDateString('en-IN', { day: 'numeric', month: 'short', year: 'numeric', timeZone: 'UTC' }); };
  /** Daily job: delete old recordings and (if WhatsApp API is set up and AUTO_REMINDERS=yes) send fee reminders. */
  async function nightly() {
    const out = { recordings: await run('cron-clean', (app) => app.cleanupRecordings(), { write: true }) };
    try { out.drive = await driveClean(out.recordings && out.recordings.drive); } catch (e) { console.log('drive clean', e.message); out.drive = { error: e.message }; }
    try { out.lateFees = (await run('cron-latefees', (app) => app.applyLateFees_(), { write: true })).added; } catch (e) { console.log('late fees', e.message); }
    if (waOn() && autoOn()) {
      const data = await run('cron-fees', (app) => ({ rows: app.feeOverview_(), st: app.settings_(), today: app.today_() }));
      const before = String(data.st.ReminderDaysBefore || '3,1,0').split(',').map((x) => parseInt(x, 10)).filter((x) => x >= 0);
      const repeat = Math.max(1, parseInt(data.st.ReminderRepeatDays, 10) || 2);
      const sent = [];
      for (const r of data.rows) {
        if (r.Status !== 'Active' || !r.Pending || !r.Next || !r.Next.Due || !r.Phone1) continue;
        const due = r.Next.Due, last = (r.LastReminder || '').slice(0, 10);
        const daysTo = Math.round((new Date(due) - new Date(data.today)) / 86400000);
        if (!remindToday(daysTo, last === data.today, before, repeat)) continue;
        let link = data.st.PaymentLink || '';
        if (rzpOn()) { try { link = (await makePayLink({ StudentID: r.StudentID, Amount: r.Next.Amount, Label: r.Next.Label }, 'auto')).url; } catch (e) { console.log('pay link failed', r.StudentID, e.message); } }
        const tpl = daysTo < 0 && data.st.MsgFeeOverdue ? data.st.MsgFeeOverdue : data.st.MsgFeeReminder;
        let msg = String(tpl || '').replace(/\{(\w+)\}/g, (m, k) => ({ parent: r.ParentName || 'Parent', student: r.Name, amount: Number(r.Next.Amount).toLocaleString('en-IN'),
          label: r.Next.Label, due: niceDate(due), pending: Number(r.Pending).toLocaleString('en-IN'), institute: data.st.InstituteName, paylink: link,
          when: daysTo > 1 ? 'is due in ' + daysTo + ' days, on ' + niceDate(due) : daysTo === 1 ? 'is due tomorrow, ' + niceDate(due) : daysTo === 0 ? 'is due today, ' + niceDate(due) : 'was due on ' + niceDate(due) + ' and is overdue by ' + (-daysTo) + ' day' + (daysTo === -1 ? '' : 's'),
          latefee: r.LateFee ? 'Late fee: Rs. ' + Number(r.LateFee).toLocaleString('en-IN') + '. ' : '' })[k] ?? m);
        msg = msg.replace(/\s*\{paylink\}/g, '');
        if (link && msg.indexOf(link) < 0) msg += ' Pay online: ' + link;
        try { await waSend(r.Phone1, msg, data.st.InstituteName); sent.push({ StudentID: r.StudentID, Phone: r.Phone1, Message: msg }); } catch (e) { console.log('reminder failed', r.StudentID, e.message); }
      }
      if (sent.length) await run('cron-log', (app) => sent.forEach((x) => app.logReminder_({ StudentID: x.StudentID, Type: 'Auto fee reminder', Phone: x.Phone, Message: x.Message, Channel: 'WhatsApp API' },
        { username: 'auto', name: 'Auto reminder' })), { write: true });
      out.reminders = sent.length;
    }
    return out;
  }

  /** Handles one call from the web page: { fn, args }. */
  async function handle(body) {
    const fn = body && body.fn, args = (body && body.args) || [];
    await ensureSetup();
    if (fn === 'publicInfo') return run('publicInfo', (app) => app.publicInfo());
    if (fn === 'login') {
      // Lock a login for 15 minutes after 5 wrong PINs in a row (stops PIN guessing).
      const key = 'login-fail:' + String(args[0] || '').trim().toLowerCase();
      const fails = Number(await db.transaction((tx) => db.getSession(tx, key), false)) || 0;
      if (fails >= 5) throw new Error('Too many wrong PINs. This login is locked for 15 minutes — or ask the admin to reset the PIN.');
      try {
        const res = await run('login', (app) => app.login(args[0], args[1]), { write: true });
        if (fails) await db.transaction((tx) => db.delSession(tx, key), false);
        return res;
      } catch (e) {
        if (/Wrong username or PIN/.test(e.message)) {
          await db.transaction((tx) => db.putSession(tx, key, String(fails + 1), 900), false);
          if (fails + 1 >= 5) throw new Error('Too many wrong PINs. This login is locked for 15 minutes — or ask the admin to reset the PIN.');
          throw new Error('Wrong username or PIN (' + (5 - fails - 1) + ' tries left)');
        }
        throw e;
      }
    }
    if (fn === 'cron' || fn === 'task') {
      if (!env.CRON_SECRET || args[0] !== env.CRON_SECRET) throw new Error('Not allowed');
      if (fn === 'cron') return nightly();
      const name = args[1];
      if (name === 'backup') return run('task-backup', (app) => app.exportAll_(), { preload: Object.keys(getSchema()) });
      if (['loadDemoData', 'clearDemoData'].indexOf(name) < 0) throw new Error('Unknown task');
      return run('task-' + name, (app) => app[name](), { write: true, preload: Object.keys(getSchema()) });
    }
    if (fn !== 'api') throw new Error('Unknown request');
    const token = args[0], action = args[1], a = args[2] || {};
    if (!/^[0-9a-f-]{36}$/i.test(String(token || ''))) throw new Error('Please log in again');
    // --- extra actions that only exist on this platform ---
    if (action === 'fileLink') {
      const u = await roleOf(token);
      if (!u || u.role !== 'admin') throw new Error('Only the admin can download study materials');
      const m = String(a.url || '').match(/\/storage\/v1\/object\/(?:public\/)?(files|private)\/(.+)$/);
      if (!m) return { url: a.url };
      return { url: await storage.signedUrl(m[1], decodeURIComponent(m[2]), 120) };
    }
    if (action === 'payLink') {
      const u = await roleOf(token);
      if (!u || ['admin', 'manager', 'frontdesk', 'teacher', 'billing'].indexOf(u.role) < 0) throw new Error('Not allowed');
      if (!rzpOn()) throw new Error('Razorpay is not set up (add RAZORPAY_KEY_ID and RAZORPAY_KEY_SECRET in Supabase secrets)');
      return makePayLink(a, u.username);
    }
    if (action === 'driveStart' || action === 'driveDone') {
      const u = await roleOf(token);
      if (!u || ['admin', 'onlinetrainer'].indexOf(u.role) < 0) throw new Error('Not allowed');
      if (!driveOn()) throw new Error('Google Drive is not set up (add the GOOGLE_ secrets in Supabase, see the guide)');
      return action === 'driveStart' ? driveStart(a, u) : driveDone(a, u, token);
    }
    if (action === 'waSend') {
      const u = await roleOf(token);
      if (!u || ['admin', 'manager', 'frontdesk', 'teacher', 'onlinetrainer', 'billing'].indexOf(u.role) < 0) throw new Error('Not allowed');
      if (!waOn()) throw new Error('WhatsApp API is not set up');
      const st = await run('settings', (app) => app.settings_());
      await waSend(a.Phone, a.Message, st.InstituteName);
      await run('api-logReminder', (app) => app.api(token, 'logReminder', { StudentID: a.StudentID, Type: a.Type, Phone: a.Phone, Message: a.Message, Channel: 'WhatsApp API' }), { write: true, token });
      return { ok: true };
    }
    const isWrite = !!((probe().ACTIONS[action] || {}).write);
    const result = await run('api-' + action, (app) => app.api(token, action, a), { write: isWrite, token });
    if (action === 'bootstrap' && result && result.settings) {
      result.settings.WhatsAppAPI = waOn();
      result.settings.Platform = 'supabase';
      result.settings.RazorpayAPI = rzpOn();
      result.settings.AutoReminders = autoOn();
      result.settings.DriveAPI = driveOn();
    }
    return result;
  }
  return { handle, nightly, run, razorpayWebhook, remindToday };
}

/* Postgres adapter (works with postgres.js — the same code runs in Node tests and on Supabase). */
function createPgDb(sql) {
  const q = (tx) => tx || sql;
  return {
    async load(tx, name, cols) {
      const rows = await q(tx)`select * from ${sql(name)} order by id`;
      return rows.map((r) => ({ id: Number(r.id), vals: cols.map((c) => (r[c] === null || r[c] === undefined ? '' : String(r[c]))) }));
    },
    async save(tx, name, cols, ins, upd, del) {
      const t = q(tx);
      if (del.length) await t`delete from ${sql(name)} where id in ${sql(del)}`;
      for (const u of upd) {
        const o = {}; cols.forEach((c, i) => { o[c] = u.vals[i]; });
        await t`update ${sql(name)} set ${sql(o, cols)} where id = ${u.id}`;
      }
      for (let i = 0; i < ins.length; i += 500) {
        const objs = ins.slice(i, i + 500).map((v) => { const o = {}; cols.forEach((c, k) => { o[c] = v[k]; }); return o; });
        await t`insert into ${sql(name)} ${sql(objs, cols)}`;
      }
    },
    async count(name) { const r = await sql`select count(*)::int as n from ${sql(name)}`; return r[0].n; },
    async getSession(tx, token) {
      const r = await q(tx)`select data from app_sessions where token = ${String(token || '')} and expires > now()`;
      return r.length ? r[0].data : null;
    },
    async putSession(tx, token, data, ttl) {
      await q(tx)`insert into app_sessions (token, data, expires) values (${token}, ${data}, now() + make_interval(secs => ${ttl}))
        on conflict (token) do update set data = excluded.data, expires = excluded.expires`;
      await q(tx)`delete from app_sessions where expires < now() - interval '1 day'`;
    },
    async delSession(tx, token) { await q(tx)`delete from app_sessions where token = ${token}`; },
    async transaction(fn, lock) {
      return sql.begin(async (tx) => { if (lock) await tx`select pg_advisory_xact_lock(424242)`; return fn(tx); });
    },
  };
}


/* =====================================================================
 *  APP LOGIC — the same code as Code.gs (Google Apps Script version).
 * ===================================================================== */
function makeApp(SpreadsheetApp, DriveApp, Utilities, CacheService, LockService, ScriptApp, Session, HtmlService, Logger, PLATFORM) {
/**
 * ==========================================================================
 *  STUDENT PROGRESS TRACKER  v6  —  SERVER CODE  (Google Apps Script / Supabase)
 * ==========================================================================
 *  Copy this WHOLE file into "Code.gs" in your Apps Script project.
 *  Your data is stored in the Google Sheet this script is attached to.
 *
 *  First time only:  choose the function "setup" at the top and press ▶ Run.
 *  Updating from an older version? Paste the new code, then run "setup" again
 *  (it is safe: it only adds the new columns and tabs, your data stays).
 *  Optional demo:    run "loadDemoData" to see sample courses and students
 *                    (remove them later with "clearDemoData").
 *
 *  Default admin login:  username  admin   PIN  1234   (change it in Users!)
 * ==========================================================================
 */

const APP_NAME = 'Student Progress Tracker';
const ALL = ['superadmin', 'admin', 'manager', 'frontdesk', 'teacher', 'onlinetrainer', 'billing', 'parent', 'student'];
const STAFF = ['superadmin', 'admin', 'manager', 'frontdesk', 'teacher', 'onlinetrainer', 'billing'];  // people who work at the institute
const TUTORS = ['admin', 'manager', 'teacher', 'onlinetrainer'];                      // can give module marks
const ABSENT_VIEW = ['admin', 'manager', 'frontdesk', 'teacher', 'onlinetrainer'];     // "who did not come" list
const BILLERS = ['admin', 'manager', 'frontdesk', 'teacher', 'billing'];  // can make bills (billing = shared counter login)
const ADMIN = ['admin'];
const MGMT = ['superadmin', 'admin', 'manager'];                            // management
const SALES = ['superadmin', 'admin', 'manager', 'frontdesk'];              // admissions & fees
const CLASS = ['admin', 'teacher'];                           // run classes
const VIEWSTAFF = ['admin', 'manager', 'teacher'];            // see student progress
const ROLE_NAMES = { superadmin: 'Super admin', admin: 'Admin', manager: 'Manager', frontdesk: 'Front desk', teacher: 'Trainer', onlinetrainer: 'Online tutor', billing: 'Billing counter', parent: 'Parent', student: 'Student' };
const RATINGS = ['Excellent', 'Good', 'Average', 'Needs improvement'];
const STATUSES = ['Active', 'On hold', 'Completed', 'Discontinued'];

/* Every sheet (tab) and its columns. Do not re-order columns in the Sheet. */
const SCHEMA = {
  Settings:     ['Key', 'Value'],
  Users:        ['Username', 'PIN', 'Role', 'Name', 'StudentID', 'Phone', 'Active', 'Courses'],
  Courses:      ['CourseID', 'Name', 'Description', 'Active'],
  Levels:       ['LevelID', 'CourseID', 'LevelNo', 'Name', 'Months', 'Projects', 'PPTs'],
  Curriculum:   ['LevelID', 'Day', 'Topic', 'Details', 'MaterialName', 'MaterialURL', 'Outcome'],
  Students:     ['StudentID', 'Name', 'Grade', 'Age', 'School', 'ParentName', 'ParentPhone1', 'ParentPhone2',
                 'CourseID', 'FromLevel', 'ToLevel', 'CurrentLevel', 'LevelStartDate', 'Status', 'StatusDate', 'JoinDate', 'Notes',
                 'DOB', 'Email', 'FatherName', 'MotherName', 'FatherOccupation', 'MotherOccupation', 'Address', 'DurationMonths',
                 'ClosedBy', 'AdmissionDate', 'Source', 'ReferredBy', 'SourceNote', 'Mode', 'OnlineBatch', 'Extra'],
  LevelHistory: ['RecordID', 'StudentID', 'CourseID', 'LevelNo', 'StartDate', 'DueDate', 'TestDate', 'TestScore', 'Result',
                 'CompletedDate', 'Remarks'],
  Sessions:     ['SessionID', 'Date', 'Batch', 'Teacher', 'Status', 'CreatedAt', 'CompletedAt'],
  Attendance:   ['SessionID', 'Date', 'Batch', 'StudentID', 'Teacher', 'Timestamp'],
  Progress:     ['EntryID', 'SessionID', 'Date', 'Batch', 'StudentID', 'Teacher', 'CourseID', 'LevelNo', 'Day', 'Topic',
                 'Rating', 'Notes', 'PhotoURL', 'Timestamp'],
  Tasks:        ['TaskID', 'StudentID', 'CourseID', 'LevelNo', 'Type', 'Topic', 'AssignedDate', 'DueDate', 'Status', 'Reassigned',
                 'CompletedDate', 'Remarks', 'Teacher', 'SessionID', 'FromTaskID', 'PhotoURL'],
  Comments:     ['CommentID', 'EntryID', 'StudentID', 'ByUser', 'ByRole', 'ByName', 'Text', 'Timestamp'],
  FeePlans:     ['StudentID', 'PlanType', 'Total', 'AdmissionFee', 'Installments', 'Notes', 'UpdatedBy', 'UpdatedAt', 'GapDays'],
  Payments:     ['PayID', 'ReceiptNo', 'StudentID', 'Date', 'Amount', 'Mode', 'Towards', 'PurchaseID', 'Reference', 'ReceivedBy', 'Note', 'Timestamp', 'BillNo', 'EnteredBy'],
  Purchases:    ['PurchaseID', 'StudentID', 'Type', 'Item', 'Amount', 'Provided', 'ProvidedDate', 'Date', 'AddedBy', 'Note', 'ProductID', 'Qty', 'DueDate', 'BillNo', 'EnteredBy'],
  Products:     ['ProductID', 'Name', 'Type', 'Price', 'CourseID', 'Active', 'Notes'],
  Modules:      ['ModuleID', 'LevelID', 'ModuleNo', 'Name', 'Days'],
  Marks:        ['MarkID', 'StudentID', 'ModuleID', 'Marks', 'Remarks', 'By', 'Date'],
  Questions:    ['QID', 'LevelID', 'Day', 'No', 'Question', 'A', 'B', 'C', 'D', 'Answer'],
  Attempts:     ['AttemptID', 'StudentID', 'LevelID', 'Day', 'Score', 'Total', 'Passed', 'Timestamp'],
  OnlineBatches:['BatchID', 'Name', 'CourseID', 'LevelNo', 'Trainer', 'Schedule', 'MeetLink', 'Capacity', 'Active'],
  OnlineClasses:['ClassID', 'BatchID', 'Date', 'Day', 'Topic', 'Trainer', 'Status', 'RecordingURL', 'RecordingFileId', 'ExpiresOn', 'CreatedAt'],
  OnlineAttendance: ['ClassID', 'StudentID', 'Date', 'Joined', 'Timestamp'],
  Announcements:['AnnID', 'Title', 'Body', 'ImageURL', 'Audience', 'Mode', 'CourseID', 'LevelNo', 'BatchID', 'StartDate', 'EndDate', 'CreatedBy', 'CreatedAt'],
  PayLinks:     ['LinkID', 'RzpID', 'StudentID', 'Amount', 'Towards', 'PurchaseID', 'Label', 'ShortURL', 'Status', 'CreatedBy', 'CreatedAt', 'PaidAt', 'PaymentRef', 'PayID', 'LateFee'],
  AuditLog:     ['LogID', 'At', 'Username', 'Name', 'Role', 'Action', 'Target', 'Details'],
  Reminders:    ['ReminderID', 'StudentID', 'Type', 'Channel', 'Phone', 'Message', 'SentBy', 'Timestamp'],
};

/* Default rules. Change them later from the Settings page of the admin portal. */
const DEFAULT_SETTINGS = {
  InstituteName: 'My Academy',
  Batches: 'Saturday Morning,Saturday Evening,Sunday Morning,Sunday Evening',
  DefaultMonths: '4',       // new levels: duration in months
  DefaultProjects: '8',     // new levels: projects per level
  DefaultPPTs: '8',         // new levels: PPTs per level
  MonthlyTarget: '2',       // projects and PPTs expected each month
  AbsentIrregular: '1',     // weekends missed in a row -> "Not regular"
  AbsentAction: '2',        // -> "Take action"
  AbsentInactive: '3',      // -> "Inactive"   (then admin marks Discontinued)
  RequirePhoto: 'Yes',      // every student update / submission needs a photo
  Sources: 'Board,Walk-in,Google Ads,Meta Ads,Referral,Call,DM,Other branch',
  PaymentModes: 'Cash,UPI,Card,Bank transfer,Cheque',
  CountryCode: '91',
  MsgFeeReminder: 'Dear {parent}, greetings from {institute}. {student}\'s fee of Rs. {amount} ({label}) {when}. Total pending: Rs. {pending}. Thank you.',
  MsgFeeOverdue: 'Dear {parent}, greetings from {institute}. {student}\'s fee of Rs. {amount} ({label}) {when}. {latefee}Total pending: Rs. {pending}. Kindly pay at the earliest. Thank you.',
  ReminderDaysBefore: '3,1,0',   // automatic WhatsApp fee reminders: days before the due date (0 = on the due date)
  ReminderRepeatDays: '2',       // after the due date: repeat every N days until paid
  MsgReceipt: 'Dear {parent}, we have received Rs. {amount} for {student} on {date}. Receipt no: {receipt}. Pending balance: Rs. {pending}. Thank you - {institute}',
  MsgAbsent: 'Dear {parent}, {student} has not attended class for the last {weeks} weekend(s). Please let us know if everything is fine. - {institute}',
  MsgPurchase: 'Dear {parent}, {student}\'s {item} costs Rs. {amount}. Pending payment: Rs. {pending}. Kindly pay at the next class. - {institute}',
  PhotoTemplateId: '',
  TestQuestions: '5',       // online daily test: questions per test
  TestPassMark: '4',        // ... correct answers needed to unlock the next day
  RecordingDays: '30',      // online class recordings are deleted after this many days
  BatchCapacity: '10',      // students per online batch
  PaymentLink: '',
  LateFeePerWeek: '100',    // late fee added for every full week a course-fee payment is overdue (0 = off)
  LateFeeFrom: '',          // late fees count from this date (set automatically the first time)         // optional fixed online payment link (Razorpay Payment Page / UPI) added to fee reminders as {paylink}
  OnlineLockSlides: 'Yes',  // online students see a day's slides only after that day is unlocked
  AppLogo: '',              // set from Settings (small image)
  ReceiptLogo: '',
  PartnerName: '',          // collaborating company shown beside yours (optional)
  PartnerLogo: '',
  SealImage: '',            // seal printed on every receipt and bill
  CustomFields: '[]',       // extra admission form fields added by the super admin
  DriveRecFolder: '',       // Google Drive folder for class recordings (made automatically)
  Permissions: '{"deleteStudent":[],"deletePayment":[],"deleteSetup":[],"removeLateFee":["admin","manager"],"deleteItems":[]}',
  DriveFolderId: '',
};

/* ======================= WEB APP ENTRY ======================= */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(settings_().InstituteName || APP_NAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function publicInfo() {
  const st = settings_();
  return { name: st.InstituteName || APP_NAME, logo: st.AppLogo || '', partnerName: st.PartnerName || '', partnerLogo: st.PartnerLogo || '' };
}

/* ======================= ONE-TIME SETUP ======================= */

function setup() {
  const ss = ss_();
  Object.keys(SCHEMA).forEach(function (name) {
    let s = ss.getSheetByName(name);
    if (!s) s = ss.insertSheet(name);
    const n = SCHEMA[name].length;
    s.getRange(1, 1, 1, n).setValues([SCHEMA[name]]).setFontWeight('bold');
    s.getRange(1, 1, s.getMaxRows(), n).setNumberFormat('@');
    s.setFrozenRows(1);
  });
  CACHE_ = {};
  const have = {};
  readTable_('Settings').forEach(function (r) { have[r.Key] = true; });
  appendObjs_('Settings', Object.keys(DEFAULT_SETTINGS).filter(function (k) { return !have[k]; })
    .map(function (k) { return { Key: k, Value: DEFAULT_SETTINGS[k] }; }));
  if (!settings_().DriveFolderId) {
    const f = DriveApp.createFolder(APP_NAME + ' Files');
    setSetting_('DriveFolderId', f.getId());
  }
  if (!readTable_('Users').some(function (u) { return u.Role === 'admin'; })) {
    appendObjs_('Users', [{ Username: 'admin', PIN: '1234', Role: 'admin', Name: 'Administrator', Active: 'Yes' }]);
  }
  lockMaterials_();
  try {   // daily clean-up of old online class recordings
    if (!ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'cleanupRecordings'; })) {
      ScriptApp.newTrigger('cleanupRecordings').timeBased().everyDays(1).atHour(2).create();
    }
  } catch (e) { Logger.log('Could not create the daily trigger: ' + e); }
  const s1 = ss.getSheetByName('Sheet1');
  if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s1);
  Logger.log('Setup complete. Now Deploy > New deployment > Web app.');
  return 'Setup complete';
}

/* ======================= LOGIN / API ======================= */

function login(username, pin) {
  const un = String(username || '').trim().toLowerCase();
  const p = String(pin || '').trim();
  const u = readTable_('Users').find(function (x) {
    return x.Username.toLowerCase() === un && x.PIN === p && x.Active !== 'No';
  });
  if (!u) throw new Error('Wrong username or PIN');
  // The first time after this update, the main 'admin' login becomes the super admin.
  if (u.Role === 'admin' && u.Username.toLowerCase() === 'admin' && !readTable_('Users').some(function (x) { return x.Role === 'superadmin'; })) {
    u.Role = 'superadmin'; updateObj_('Users', u);
  }
  const token = Utilities.getUuid();
  const user = { username: u.Username, role: u.Role, name: u.Name || u.Username, studentId: u.StudentID };
  if (ALL.indexOf(u.Role) < 0) throw new Error('This login has an unknown role');
  CacheService.getScriptCache().put('t_' + token, JSON.stringify(user), 21600); // 6 hours
  return { token: token, user: user };
}

const ACTIONS = {
  bootstrap:        { roles: ALL,   fn: bootstrap_ },
  logout:           { roles: ALL,   fn: function (a, u, tok) { CacheService.getScriptCache().remove('t_' + tok); return true; } },
  dashboard:        { roles: MGMT,  fn: dashboard_ },
  studentList:      { roles: VIEWSTAFF.concat(['onlinetrainer']), fn: studentList_ },
  studentReport:    { roles: ['admin', 'manager', 'teacher', 'onlinetrainer', 'parent', 'student'], fn: studentReport_ },
  saveStudent:      { roles: SALES, write: true, fn: saveStudent_ },
  deleteStudent:    { roles: STAFF, perm: 'deleteStudent', write: true, fn: deleteStudent_ },
  importStudents:   { roles: MGMT,  write: true, fn: importStudents_ },
  setStudentStatus: { roles: MGMT,  write: true, fn: setStudentStatus_ },
  listUsers:        { roles: MGMT,  fn: listUsers_ },
  saveUser:         { roles: ADMIN, write: true, fn: saveUser_ },
  createStaff:      { roles: ADMIN, write: true, fn: createStaff_ },
  createTrainer:    { roles: ADMIN, write: true, fn: function (a, u) { return createStaff_(Object.assign({}, a, { Role: 'teacher' }), u); } },
  setUserCourses:   { roles: ADMIN, write: true, fn: setUserCourses_ },
  resetPin:         { roles: ADMIN, write: true, fn: resetPin_ },
  deleteUser:       { roles: ADMIN, perm: 'deleteSetup', write: true, fn: deleteUser_ },
  savePermissions:  { roles: ADMIN, superadmin: true, write: true, fn: savePermissions_ },
  auditLog:         { roles: ADMIN, superadmin: true, fn: auditLog_ },
  exportAll:        { roles: ADMIN, superadmin: true, fn: function () { return exportAll_(); } },
  restoreAll:       { roles: ADMIN, superadmin: true, write: true, fn: restoreAll_ },
  getSettings:      { roles: ADMIN, fn: function () { return settings_(); } },
  saveSettings:     { roles: ADMIN, write: true, fn: saveSettings_ },
  setPhotoTemplate: { roles: ADMIN, write: true, fn: setPhotoTemplate_ },
  getPhotoTemplate: { roles: CLASS, fn: getPhotoTemplate_ },
  saveCourse:       { roles: ADMIN, write: true, fn: saveCourse_ },
  deleteCourse:     { roles: ADMIN, perm: 'deleteSetup', write: true, fn: deleteCourse_ },
  saveLevel:        { roles: ADMIN, write: true, fn: saveLevel_ },
  deleteLevel:      { roles: ADMIN, perm: 'deleteSetup', write: true, fn: deleteLevel_ },
  saveCurriculum:   { roles: ADMIN, write: true, fn: saveCurriculum_ },
  importCurriculum: { roles: ADMIN, write: true, fn: importCurriculum_ },
  deleteCurriculum: { roles: ADMIN, perm: 'deleteSetup', write: true, fn: deleteCurriculum_ },
  openSession:      { roles: CLASS, write: true, fn: openSession_ },
  sessions:         { roles: VIEWSTAFF, fn: sessions_ },
  sessionDetail:    { roles: VIEWSTAFF, fn: sessionDetail_ },
  markPresent:      { roles: CLASS, write: true, fn: markPresent_ },
  removePresent:    { roles: CLASS, write: true, fn: removePresent_ },
  saveProgress:     { roles: CLASS, write: true, fn: saveProgress_ },
  completeSession:  { roles: CLASS, write: true, fn: completeSession_ },
  assignTask:       { roles: ['admin', 'manager', 'teacher', 'onlinetrainer'], write: true, fn: assignTask_ },
  updateTask:       { roles: ['admin', 'manager', 'teacher', 'onlinetrainer'], write: true, fn: updateTask_ },
  tasksReport:      { roles: MGMT, fn: tasksReport_ },
  analytics:        { roles: SALES, fn: analytics_ },
  saveCustomFields: { roles: ADMIN, superadmin: true, write: true, fn: saveCustomFields_ },
  dmTables:         { roles: ADMIN, superadmin: true, fn: dmTables_ },
  dmRows:           { roles: ADMIN, superadmin: true, fn: dmRows_ },
  dmSave:           { roles: ADMIN, superadmin: true, write: true, fn: dmSave_ },
  dmDelete:         { roles: ADMIN, superadmin: true, write: true, fn: dmDelete_ },
  testDue:          { roles: VIEWSTAFF, fn: testDue_ },
  recordTest:       { roles: VIEWSTAFF, write: true, fn: recordTest_ },
  attendanceReport: { roles: MGMT,  fn: attendanceReport_ },
  trainerReport:    { roles: MGMT,  fn: trainerReport_ },
  addComment:       { roles: ['admin', 'manager', 'teacher', 'parent', 'student'], write: true, fn: addComment_ },
  exportXlsx:       { roles: ['admin', 'manager', 'frontdesk', 'teacher', 'onlinetrainer'], write: true, fn: exportXlsx_ },
  feeOverview:      { roles: SALES, fn: feeOverview_ },
  feeDetail:        { roles: SALES.concat(['parent']), fn: feeDetail_ },
  saveFeePlan:      { roles: SALES, write: true, fn: saveFeePlan_ },
  addPayment:       { roles: SALES, write: true, fn: addPayment_ },
  deletePayment:    { roles: ADMIN, perm: 'deletePayment', write: true, fn: deletePayment_ },
  savePurchase:     { roles: SALES, write: true, fn: savePurchase_ },
  deletePurchase:   { roles: SALES, perm: 'deleteItems', write: true, fn: deletePurchase_ },
  removeLateFee:    { roles: SALES, perm: 'removeLateFee', write: true, fn: removeLateFee_ },
  applyLateFees:    { roles: SALES.concat(['billing', 'teacher']), write: true, fn: function () { return applyLateFees_(); } },
  setJoinDate:      { roles: SALES, write: true, fn: setJoinDate_ },
  collectionReport: { roles: SALES, fn: collectionReport_ },
  marketingReport:  { roles: SALES, fn: marketingReport_ },
  logReminder:      { roles: BILLERS, write: true, fn: logReminder_ },
  logReminders:     { roles: BILLERS, write: true, fn: function (a, u) { (a.items || []).slice(0, 2000).forEach(function (x) { logReminder_(x, u); }); return { count: (a.items || []).length }; } },
  payLinks:         { roles: SALES, fn: payLinks_ },
  getMaterial:      { roles: ['admin', 'manager', 'teacher', 'onlinetrainer', 'parent', 'student'], fn: getMaterial_ },
  saveModules:      { roles: ADMIN, write: true, fn: saveModules_ },
  marksSheet:       { roles: TUTORS, fn: marksSheet_ },
  saveMarks:        { roles: TUTORS, write: true, fn: saveMarks_ },
  questions:        { roles: ADMIN, fn: questions_ },
  saveQuestions:    { roles: ADMIN, write: true, fn: saveQuestions_ },
  importQuestions:  { roles: ADMIN, write: true, fn: importQuestions_ },
  onlineBatches:    { roles: ['admin', 'manager', 'onlinetrainer'], fn: onlineBatches_ },
  saveOnlineBatch:  { roles: MGMT, write: true, fn: saveOnlineBatch_ },
  deleteOnlineBatch: { roles: MGMT, perm: 'deleteSetup', write: true, fn: deleteOnlineBatch_ },
  assignOnline:     { roles: MGMT, write: true, fn: assignOnline_ },
  startOnlineClass: { roles: ['admin', 'onlinetrainer'], write: true, fn: startOnlineClass_ },
  saveOnlineClass:  { roles: ['admin', 'onlinetrainer'], write: true, fn: saveOnlineClass_ },
  onlineClasses:    { roles: ['admin', 'manager', 'onlinetrainer'], fn: onlineClasses_ },
  onlineHome:       { roles: ['student', 'parent'], fn: onlineHome_ },
  getTest:          { roles: ['student'], fn: getTest_ },
  submitTest:       { roles: ['student'], write: true, fn: submitTest_ },
  announcements:    { roles: ALL, fn: announcements_ },
  saveAnnouncement: { roles: MGMT, write: true, fn: saveAnnouncement_ },
  deleteAnnouncement: { roles: MGMT, write: true, fn: deleteAnnouncement_ },
  leaderboard:      { roles: ['admin', 'manager', 'teacher', 'onlinetrainer', 'parent', 'student'], fn: leaderboard_ },
  absentees:        { roles: ABSENT_VIEW, fn: absentees_ },
  saveLogo:         { roles: ADMIN, write: true, fn: saveLogo_ },
  saveProduct:      { roles: ADMIN, write: true, fn: saveProduct_ },
  deleteProduct:    { roles: ADMIN, perm: 'deleteItems', write: true, fn: deleteProduct_ },
  createBill:       { roles: BILLERS, write: true, fn: createBill_ },
  studentItems:     { roles: BILLERS, fn: studentItems_ },
  collectItem:      { roles: BILLERS, write: true, fn: collectItem_ },
  giveItem:         { roles: BILLERS, write: true, fn: giveItem_ },
  bills:            { roles: BILLERS, fn: bills_ },
  billingSummary:   { roles: SALES, fn: billingSummary_ },
};

/** Every screen of the app talks to the server through this one function. */
function api(token, action, args) {
  const raw = CacheService.getScriptCache().get('t_' + token);
  if (!raw) throw new Error('SESSION_EXPIRED');
  let user = JSON.parse(raw);
  // The super admin works with every admin power, plus the super admin pages.
  if (user.role === 'superadmin') user = Object.assign({}, user, { role: 'admin', superadmin: true });
  const h = ACTIONS[action];
  if (!h) throw new Error('Unknown action: ' + action);
  CACHE_ = {};
  if (h.superadmin && !user.superadmin) throw new Error('Only the super admin can do this.');
  if (h.perm) {
    if (!user.superadmin && !permAllowed_(h.perm, user.role)) throw new Error('You do not have permission to do this. Ask the super admin to allow it.');
  } else if (h.roles.indexOf(user.role) < 0) throw new Error('You are not allowed to do this.');
  let lock = null;
  if (h.write) { lock = LockService.getScriptLock(); lock.waitLock(30000); }
  try {
    CACHE_ = {};
    const res = h.fn(args || {}, user, token);
    if (h.write && NO_LOG_.indexOf(action) < 0) { readTable_('AuditLog'); try { auditWrite_(user, action, args || {}, res); } catch (e) { /* never block the work */ } }
    return JSON.parse(JSON.stringify(res));
  } finally {
    if (lock) lock.releaseLock();
  }
}

/* ======================= SHEET HELPERS ======================= */

let CACHE_ = {};
function ss_() { return SpreadsheetApp.getActive(); }
function tz_() { return ss_().getSpreadsheetTimeZone() || 'Asia/Kolkata'; }
function sheet_(name) {
  const s = ss_().getSheetByName(name);
  if (!s) throw new Error('Sheet "' + name + '" not found. Please run setup first.');
  return s;
}
function norm_(v, tz) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  return String(v).trim();
}
function readTable_(name) {
  if (CACHE_[name]) return CACHE_[name];
  const s = sheet_(name), tz = tz_();
  const vals = s.getDataRange().getValues();
  const head = (vals[0] || []).map(String);
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    if (!r.some(function (c) { return c !== '' && c !== null; })) continue;
    const o = { _row: i + 1 };
    head.forEach(function (h, j) { if (h) o[h] = norm_(r[j], tz); });
    out.push(o);
  }
  CACHE_[name] = out;
  return out;
}
function toRow_(name, o) {
  return SCHEMA[name].map(function (h) { return (o[h] === undefined || o[h] === null) ? '' : String(o[h]); });
}
function appendObjs_(name, objs) {
  if (!objs || !objs.length) return;
  const s = sheet_(name), n = SCHEMA[name].length;
  const r = s.getRange(s.getLastRow() + 1, 1, objs.length, n);
  r.setNumberFormat('@');
  r.setValues(objs.map(function (o) { return toRow_(name, o); }));
  delete CACHE_[name];
}
function updateObj_(name, o) {
  const r = sheet_(name).getRange(o._row, 1, 1, SCHEMA[name].length);
  r.setNumberFormat('@');
  r.setValues([toRow_(name, o)]);
  delete CACHE_[name];
}
function deleteRows_(name, objs) {
  if (!objs.length) return;
  const s = sheet_(name);
  objs.map(function (o) { return o._row; }).sort(function (a, b) { return b - a; })
    .forEach(function (r) { s.deleteRow(r); });
  delete CACHE_[name];
}
function clean_(o) { const c = Object.assign({}, o); delete c._row; return c; }
function groupBy_(arr, key) {
  const m = {};
  arr.forEach(function (x) { (m[x[key]] = m[x[key]] || []).push(x); });
  return m;
}
function num_(v, d) { const n = Number(v); return (v === '' || v === null || v === undefined || isNaN(n)) ? d : n; }
function uid_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 10).toUpperCase(); }
function pin_(len) { let p = ''; for (let i = 0; i < (len || 4); i++) p += Math.floor(Math.random() * 10); return p.charAt(0) === '0' ? '7' + p.slice(1) : p; }
function byName_(a, b) { return String(a.Name).localeCompare(String(b.Name)); }
function nextId_(prefix, ids) {
  let max = 0;
  ids.forEach(function (id) {
    if (String(id).toUpperCase().indexOf(prefix.toUpperCase()) !== 0) return;
    const n = parseInt(String(id).slice(prefix.length), 10); if (n > max) max = n;
  });
  return prefix + String(max + 1).padStart(3, '0');
}
function key_(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]/g, ''); }

/* ======================= SETTINGS ======================= */

function settings_() {
  const out = Object.assign({}, DEFAULT_SETTINGS);
  if (ss_().getSheetByName('Settings')) readTable_('Settings').forEach(function (r) { if (r.Key) out[r.Key] = r.Value; });
  return out;
}
function setSetting_(k, v) {
  const row = readTable_('Settings').find(function (r) { return r.Key === k; });
  if (row) { row.Value = v; updateObj_('Settings', row); } else appendObjs_('Settings', [{ Key: k, Value: v }]);
}
function batches_() {
  return String(settings_().Batches).split(',').map(function (b) { return b.trim(); }).filter(String);
}
function publicSettings_(st) {
  return {
    InstituteName: st.InstituteName, DefaultMonths: num_(st.DefaultMonths, 4), DefaultProjects: num_(st.DefaultProjects, 8),
    DefaultPPTs: num_(st.DefaultPPTs, 8), MonthlyTarget: num_(st.MonthlyTarget, 2), RequirePhoto: st.RequirePhoto !== 'No',
    AbsentIrregular: num_(st.AbsentIrregular, 1), AbsentAction: num_(st.AbsentAction, 2), AbsentInactive: num_(st.AbsentInactive, 3),
    Sources: list_(st.Sources), PaymentModes: list_(st.PaymentModes), CountryCode: st.CountryCode || '91', HasTemplate: !!st.PhotoTemplateId,
    Msg: { FeeReminder: st.MsgFeeReminder, FeeOverdue: st.MsgFeeOverdue, Receipt: st.MsgReceipt, Absent: st.MsgAbsent, Purchase: st.MsgPurchase },
    TestQuestions: num_(st.TestQuestions, 5), TestPassMark: num_(st.TestPassMark, 4), RecordingDays: num_(st.RecordingDays, 30),
    BatchCapacity: num_(st.BatchCapacity, 10), AppLogo: st.AppLogo || '', ReceiptLogo: st.ReceiptLogo || '', PartnerName: st.PartnerName || '', PartnerLogo: st.PartnerLogo || '', SealImage: st.SealImage || '', Permissions: perms_(), OnlineLockSlides: st.OnlineLockSlides !== 'No',
    PaymentLink: st.PaymentLink || '',
    LateFeePerWeek: num_(st.LateFeePerWeek, 0),
    CustomFields: customFields_(st),
  };
}
function list_(v) { return String(v || '').split(',').map(function (x) { return x.trim(); }).filter(String); }
function money_(v) { const n = Number(String(v === undefined || v === null ? '' : v).replace(/[^0-9.\-]/g, '')); return isNaN(n) ? 0 : Math.round(n * 100) / 100; }
function saveSettings_(a) {
  const v = a.values || {};
  Object.keys(DEFAULT_SETTINGS).forEach(function (k) {
    if (['DriveFolderId', 'PhotoTemplateId', 'AppLogo', 'ReceiptLogo', 'PartnerLogo', 'SealImage', 'Permissions', 'CustomFields', 'DriveRecFolder', 'LateFeeFrom'].indexOf(k) >= 0 || v[k] === undefined) return;
    const val = String(v[k]).trim();
    if (!val && (k === 'PaymentLink' || k === 'PartnerName')) { setSetting_(k, ''); return; }
    if (!val) throw new Error('"' + k + '" cannot be empty');
    setSetting_(k, val);
  });
  return settings_();
}

/* ======================= DATES ======================= */

function today_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'); }
function now_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm'); }
function isDate_(s) { return /^\d{4}-\d{2}-\d{2}$/.test(String(s || '')); }
function parseD_(s) { const p = String(s).split('-').map(Number); return new Date(Date.UTC(p[0], p[1] - 1, p[2])); }
function fmtD_(d) { return d.toISOString().slice(0, 10); }
function dow_(s) { return parseD_(s).getUTCDay(); }
function addDays_(s, n) { if (!isDate_(s)) return ''; const d = parseD_(s); d.setUTCDate(d.getUTCDate() + n); return fmtD_(d); }
function addMonths_(s, n) {
  if (!isDate_(s)) return '';
  const p = s.split('-').map(Number);
  return fmtD_(new Date(Date.UTC(p[0], p[1] - 1 + n, p[2])));
}
function daysBetween_(a, b) { return Math.round((parseD_(b) - parseD_(a)) / 86400000); }
/** The Saturday that starts the weekend a date belongs to (Mon–Fri belong to the weekend before). */
function wk_(s) { return addDays_(s, -((dow_(s) + 1) % 7)); }
/** Number of weekends (Saturdays) between two dates, both included. */
function countSats_(from, to) {
  if (!isDate_(from) || !isDate_(to) || to < from) return 0;
  const first = addDays_(from, (6 - dow_(from) + 7) % 7);
  return first > to ? 0 : Math.floor(daysBetween_(first, to) / 7) + 1;
}
/** Parse a date typed in many ways (2026-11-01, 01/11/2026, 1-11-2026) into yyyy-MM-dd. */
function toIsoDate_(v) {
  const s = String(v || '').trim();
  if (!s) return '';
  if (isDate_(s)) return s;
  const m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/);
  if (m) return m[3] + '-' + String(m[2]).padStart(2, '0') + '-' + String(m[1]).padStart(2, '0');
  throw new Error('Date "' + s + '" not understood. Use YYYY-MM-DD or DD/MM/YYYY');
}

/* ======================= DRIVE FILES ======================= */

function folder_(sub) {
  const root = DriveApp.getFolderById(settings_().DriveFolderId);
  if (!sub) return root;
  const it = root.getFoldersByName(sub);
  return it.hasNext() ? it.next() : root.createFolder(sub);
}
function fileId_(url) { const m = String(url || '').match(/\/d\/([\w-]+)/) || String(url || '').match(/[?&]id=([\w-]+)/); return m ? m[1] : ''; }
function saveFile_(file, sub, keepPrivate) {
  const blob = Utilities.newBlob(Utilities.base64Decode(file.data), file.mime || 'application/octet-stream', file.name || 'file');
  const f = folder_(sub).createFile(blob);
  if (!keepPrivate) { try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { /* domain may block */ } }
  return 'https://drive.google.com/file/d/' + f.getId() + '/view';
}

/* ======================= COURSES ======================= */

function coursesFull_() {
  const levels = readTable_('Levels'), cur = groupBy_(readTable_('Curriculum'), 'LevelID'), mods = groupBy_(readTable_('Modules'), 'LevelID');
  const qc = {}; readTable_('Questions').forEach(function (q) { const k = q.LevelID + '|' + Number(q.Day); qc[k] = (qc[k] || 0) + 1; });
  return readTable_('Courses').map(function (c) {
    return Object.assign(clean_(c), {
      levels: levels.filter(function (l) { return l.CourseID === c.CourseID; })
        .sort(function (a, b) { return Number(a.LevelNo) - Number(b.LevelNo); })
        .map(function (l) {
          return Object.assign(clean_(l), {
            days: (cur[l.LevelID] || []).map(function (d) { return Object.assign(clean_(d), { QCount: qc[l.LevelID + '|' + Number(d.Day)] || 0 }); })
              .sort(function (a, b) { return Number(a.Day) - Number(b.Day); }),
            modules: moduleRanges_(mods[l.LevelID] || []),
          });
        }),
    });
  });
}
function findCourse_(v) {
  const k = key_(v);
  return readTable_('Courses').find(function (c) { return c.CourseID === v || key_(c.Name) === k; });
}
function findLevel_(courseId, v) {
  const lv = readTable_('Levels').filter(function (l) { return l.CourseID === courseId; });
  const k = key_(v), n = Number(String(v).replace(/^\s*level\s*/i, ''));
  return lv.find(function (l) { return String(l.LevelNo) === String(v); }) ||
    lv.find(function (l) { return key_(l.Name) === k; }) ||
    lv.find(function (l) { return n && Number(l.LevelNo) === n; });
}
function levelRow_(courseId, no) {
  return readTable_('Levels').find(function (l) { return l.CourseID === courseId && String(l.LevelNo) === String(no); });
}
function saveCourse_(a) {
  const name = String(a.Name || '').trim();
  if (!name) throw new Error('Course name is required');
  const rows = readTable_('Courses');
  if (rows.some(function (c) { return key_(c.Name) === key_(name) && c.CourseID !== a.CourseID; })) throw new Error('A course with this name already exists');
  if (a.CourseID) {
    const c = rows.find(function (x) { return x.CourseID === a.CourseID; });
    if (!c) throw new Error('Course not found');
    c.Name = name; c.Description = a.Description || ''; c.Active = a.Active === 'No' ? 'No' : 'Yes';
    updateObj_('Courses', c);
    return { CourseID: c.CourseID, courses: coursesFull_() };
  }
  const id = nextId_('C', rows.map(function (r) { return r.CourseID; }));
  appendObjs_('Courses', [{ CourseID: id, Name: name, Description: a.Description || '', Active: 'Yes' }]);
  // Optionally create N levels at once
  const n = Math.min(20, num_(a.LevelCount, 0));
  const st = settings_(), add = [];
  for (let i = 1; i <= n; i++) {
    add.push({ LevelID: id + '-' + uid_().slice(0, 5), CourseID: id, LevelNo: i, Name: 'Level ' + i,
      Months: num_(a.Months, num_(st.DefaultMonths, 4)), Projects: num_(st.DefaultProjects, 8), PPTs: num_(st.DefaultPPTs, 8) });
  }
  appendObjs_('Levels', add);
  return { CourseID: id, courses: coursesFull_() };
}
function deleteCourse_(a) {
  if (readTable_('Students').some(function (s) { return s.CourseID === a.CourseID; })) {
    throw new Error('Students are enrolled in this course. Set it to Active = No instead of deleting.');
  }
  const c = readTable_('Courses').find(function (x) { return x.CourseID === a.CourseID; });
  if (!c) throw new Error('Course not found');
  const lv = readTable_('Levels').filter(function (l) { return l.CourseID === a.CourseID; });
  const ids = {}; lv.forEach(function (l) { ids[l.LevelID] = 1; });
  deleteRows_('Curriculum', readTable_('Curriculum').filter(function (m) { return ids[m.LevelID]; }));
  deleteRows_('Modules', readTable_('Modules').filter(function (m) { return ids[m.LevelID]; }));
  deleteRows_('Questions', readTable_('Questions').filter(function (m) { return ids[m.LevelID]; }));
  deleteRows_('Levels', lv);
  deleteRows_('Courses', [c]);
  return { courses: coursesFull_() };
}
function saveLevel_(a) {
  const c = readTable_('Courses').find(function (x) { return x.CourseID === a.CourseID; });
  if (!c) throw new Error('Course not found');
  const no = Number(a.LevelNo), months = Number(a.Months);
  if (!(no >= 1)) throw new Error('Level number must be 1 or more');
  if (!(months > 0 && months <= 36)) throw new Error('Duration must be between 1 and 36 months');
  const name = String(a.Name || '').trim() || ('Level ' + no);
  const rows = readTable_('Levels');
  if (rows.some(function (l) { return l.CourseID === a.CourseID && String(l.LevelNo) === String(no) && l.LevelID !== a.LevelID; })) {
    throw new Error('Level number ' + no + ' already exists in this course');
  }
  const o = { CourseID: a.CourseID, LevelNo: no, Name: name, Months: months,
    Projects: num_(a.Projects, 8), PPTs: num_(a.PPTs, 8) };
  if (a.LevelID) {
    const l = rows.find(function (x) { return x.LevelID === a.LevelID; });
    if (!l) throw new Error('Level not found');
    if (String(l.LevelNo) !== String(no) && readTable_('Students').some(function (s) {
      return s.CourseID === l.CourseID && [s.FromLevel, s.ToLevel, s.CurrentLevel].map(String).indexOf(String(l.LevelNo)) >= 0;
    })) throw new Error('Students use this level number, so it cannot be renumbered. You can still rename it.');
    Object.assign(l, o); updateObj_('Levels', l);
  } else appendObjs_('Levels', [Object.assign({ LevelID: a.CourseID + '-' + uid_().slice(0, 5) }, o)]);
  return { courses: coursesFull_() };
}
function deleteLevel_(a) {
  const l = readTable_('Levels').find(function (x) { return x.LevelID === a.LevelID; });
  if (!l) throw new Error('Level not found');
  if (readTable_('Students').some(function (s) {
    return s.CourseID === l.CourseID && Number(s.FromLevel) <= Number(l.LevelNo) && Number(s.ToLevel) >= Number(l.LevelNo);
  })) throw new Error('Students are enrolled in this level, so it cannot be deleted.');
  deleteRows_('Curriculum', readTable_('Curriculum').filter(function (m) { return m.LevelID === l.LevelID; }));
  deleteRows_('Modules', readTable_('Modules').filter(function (m) { return m.LevelID === l.LevelID; }));
  deleteRows_('Questions', readTable_('Questions').filter(function (m) { return m.LevelID === l.LevelID; }));
  deleteRows_('Levels', [l]);
  return { courses: coursesFull_() };
}
function saveCurriculum_(a) {
  const D = Number(a.Day);
  if (!readTable_('Levels').some(function (l) { return l.LevelID === a.LevelID; })) throw new Error('Level not found');
  if (!D) throw new Error('Day number is required');
  if (!String(a.Topic || '').trim()) throw new Error('Topic is required');
  let url = String(a.MaterialURL || '').trim();
  if (a.file && a.file.data) url = saveFile_(a.file, 'Materials', true);   // study materials stay PRIVATE
  const ex = readTable_('Curriculum').find(function (r) { return r.LevelID === a.LevelID && Number(r.Day) === D; });
  const o = { LevelID: a.LevelID, Day: D, Topic: String(a.Topic).trim(), Details: a.Details || '', Outcome: a.Outcome || '',
    MaterialName: a.MaterialName || (a.file && a.file.name) || (ex && ex.MaterialName) || '',
    MaterialURL: url || (ex && ex.MaterialURL) || '' };
  if (ex) { Object.assign(ex, o); updateObj_('Curriculum', ex); } else appendObjs_('Curriculum', [o]);
  return { courses: coursesFull_() };
}
/** Paste many rows at once: each line "Day | Topic | Learning outcome | Details | Material link" (tab or |) */
function importCurriculum_(a) {
  let n = 0;
  String(a.text || '').split(/\r?\n/).forEach(function (line) {
    const p = line.split(/\t|\|/).map(function (x) { return x.trim(); });
    const d = Number(String(p[0]).replace(/^day\s*/i, ''));
    if (p.length < 2 || !d) return;
    saveCurriculum_({ LevelID: a.LevelID, Day: d, Topic: p[1], Outcome: p[2] || '', Details: p[3] || '', MaterialURL: p[4] || '' });
    n++;
  });
  if (!n) throw new Error('No rows found. Each line should start with the day number, then the topic.');
  return { count: n, courses: coursesFull_() };
}
function deleteCurriculum_(a) {
  deleteRows_('Curriculum', readTable_('Curriculum').filter(function (r) { return r.LevelID === a.LevelID && Number(r.Day) === Number(a.Day); }));
  return { courses: coursesFull_() };
}

/* ======================= PROGRESS ENGINE ======================= */

function ctx_() {
  const c = {
    st: settings_(), today: today_(), students: readTable_('Students'), att: readTable_('Attendance'),
    prog: readTable_('Progress'), tasks: readTable_('Tasks'), hist: readTable_('LevelHistory'),
    sessions: readTable_('Sessions'), users: readTable_('Users'),
  };
  c.courseMap = {}; readTable_('Courses').forEach(function (x) { c.courseMap[x.CourseID] = x; });
  c.levelMap = {}; readTable_('Levels').forEach(function (l) { c.levelMap[l.CourseID + '|' + l.LevelNo] = l; });
  c.curBy = groupBy_(readTable_('Curriculum'), 'LevelID');
  c.attBy = groupBy_(c.att, 'StudentID');
  c.progBy = groupBy_(c.prog, 'StudentID');
  c.tasksBy = groupBy_(c.tasks, 'StudentID');
  c.histBy = groupBy_(c.hist, 'StudentID');
  c.names = {}; c.users.forEach(function (u) { c.names[u.Username] = u.Name || u.Username; });
  // Weekends on which the institute actually held classes (holidays are not counted as absence)
  const wks = {}; c.att.forEach(function (a) { wks[wk_(a.Date)] = 1; });
  c.classWks = Object.keys(wks).sort();
  const d = dow_(c.today);
  c.ongoingWk = (d === 6 || d === 0) ? wk_(c.today) : '';
  c.lastDoneWk = c.ongoingWk ? addDays_(c.ongoingWk, -7) : wk_(c.today);
  c.modsBy = {}; const mg = groupBy_(readTable_('Modules'), 'LevelID');
  Object.keys(mg).forEach(function (k) { c.modsBy[k] = moduleRanges_(mg[k]); });
  c.marksBy = groupBy_(readTable_('Marks'), 'StudentID');
  c.attemptsBy = groupBy_(readTable_('Attempts'), 'StudentID');
  c.qCount = {}; readTable_('Questions').forEach(function (q) { const k = q.LevelID + '|' + Number(q.Day); c.qCount[k] = (c.qCount[k] || 0) + 1; });
  c.oclsBy = groupBy_(readTable_('OnlineClasses'), 'BatchID');
  c.oattBy = groupBy_(readTable_('OnlineAttendance'), 'StudentID');
  c.batchMap = {}; readTable_('OnlineBatches').forEach(function (b) { c.batchMap[b.BatchID] = b; });
  return c;
}
function needPhoto_(c) { return (c ? c.st : settings_()).RequirePhoto !== 'No'; }
function entryDone_(e, c) { return !!e && (!!e.PhotoURL || !needPhoto_(c)); }

/** Works out everything about one student. */
function summarize_(s, c) {
  const st = c.st, today = c.today, id = s.StudentID, active = s.Status === 'Active';
  const course = c.courseMap[s.CourseID] || {}, lv = c.levelMap[s.CourseID + '|' + s.CurrentLevel] || {};
  const months = num_(lv.Months, num_(st.DefaultMonths, 4)), target = num_(st.MonthlyTarget, 2);
  const projTarget = num_(lv.Projects, num_(st.DefaultProjects, 8)), pptTarget = num_(lv.PPTs, num_(st.DefaultPPTs, 8));
  const start = s.LevelStartDate, due = addMonths_(start, months), lastDay = addDays_(due, -1);

  // Level timing in weekends
  const totalWks = countSats_(start, lastDay);
  const doneWks = countSats_(start, today < lastDay ? today : lastDay);
  const hist = c.histBy[id] || [];
  const lr = hist.filter(function (h) { return h.CourseID === s.CourseID && String(h.LevelNo) === String(s.CurrentLevel); }).pop() || {};
  const passed = lr.Result === 'Pass';
  const daysLeft = isDate_(start) ? daysBetween_(today, due) : null;
  const overdue = active && isDate_(start) && today >= due && !passed;

  // Curriculum coverage from the trainer's updates
  const days = (c.curBy[lv.LevelID] || []).length;
  const entries = (c.progBy[id] || []).filter(function (e) { return e.CourseID === s.CourseID && String(e.LevelNo) === String(s.CurrentLevel); });
  const covered = {}; entries.forEach(function (e) { if (e.Day) covered[e.Day] = 1; });
  const coveredN = Object.keys(covered).length;
  const maxDay = Object.keys(covered).reduce(function (m, d) { return Math.max(m, Number(d)); }, 0);

  // Attendance: offline students are counted by weekend, online students by the classes of their online batch
  const online = s.Mode === 'Online';
  const firstStart = hist.map(function (h) { return h.StartDate; }).concat([start, s.JoinDate]).filter(isDate_).sort()[0] || start;
  let streak = 0, missedWks = [], presentWks = 0, heldN = 0, lastSeen = '', coveredN2 = coveredN, nextDay2 = maxDay + 1;
  if (!online) {
    const attended = {}; (c.attBy[id] || []).forEach(function (a) { attended[wk_(a.Date)] = a.Date; });
    const held = c.classWks.filter(function (w) { return w >= wk_(firstStart) && w <= c.lastDoneWk; });
    const heldLvl = held.filter(function (w) { return isDate_(start) && w >= wk_(start); });
    if (!(c.ongoingWk && attended[c.ongoingWk])) {
      for (let i = held.length - 1; i >= 0; i--) { if (attended[held[i]]) break; streak++; }
    }
    missedWks = heldLvl.filter(function (w) { return !attended[w]; });
    presentWks = heldLvl.length - missedWks.length + (c.ongoingWk && attended[c.ongoingWk] ? 1 : 0);
    heldN = heldLvl.length + (c.ongoingWk && attended[c.ongoingWk] ? 1 : 0);
    lastSeen = (c.attBy[id] || []).map(function (a) { return a.Date; }).sort().pop() || '';
  } else {
    const joined = {}; (c.oattBy[id] || []).forEach(function (a) { if (a.Joined === 'Yes') joined[a.ClassID] = 1; });
    const cls = (c.oclsBy[s.OnlineBatch] || []).filter(function (x) {
      return x.Status !== 'Cancelled' && (x.Date < today || x.Status === 'Completed') && (!isDate_(firstStart) || x.Date >= firstStart);
    }).sort(function (a, b) { return a.Date < b.Date ? -1 : 1; });
    for (let i = cls.length - 1; i >= 0; i--) { if (joined[cls[i].ClassID]) break; streak++; }
    const lvlCls = cls.filter(function (x) { return isDate_(start) && x.Date >= start; });
    missedWks = lvlCls.filter(function (x) { return !joined[x.ClassID]; }).map(function (x) { return x.Date; });
    heldN = lvlCls.length; presentWks = heldN - missedWks.length;
    lastSeen = cls.filter(function (x) { return joined[x.ClassID]; }).map(function (x) { return x.Date; }).pop() || '';
    const cv = {}; lvlCls.forEach(function (x) { if (x.Day) cv[x.Day] = 1; });
    coveredN2 = Object.keys(cv).length;
    nextDay2 = Object.keys(cv).reduce(function (m, d) { return Math.max(m, Number(d)); }, 0) + 1;
  }
  let attFlag = '';
  if (active) {
    if (streak >= num_(st.AbsentInactive, 3)) attFlag = 'Inactive';
    else if (streak >= num_(st.AbsentAction, 2)) attFlag = 'Take action';
    else if (streak >= num_(st.AbsentIrregular, 1)) attFlag = 'Not regular';
  }

  // Projects & PPTs for the current level
  const tasks = (c.tasksBy[id] || []).filter(function (t) { return t.CourseID === s.CourseID && String(t.LevelNo) === String(s.CurrentLevel); });
  const proj = tasks.filter(function (t) { return t.Type === 'Project' && t.Status === 'Completed'; });
  const ppt = tasks.filter(function (t) { return t.Type === 'PPT' && t.Status === 'Completed'; });
  const reassigned = tasks.filter(function (t) { return t.Reassigned === 'Yes'; }).length;
  const missed = tasks.filter(function (t) { return t.Status === 'Missed'; }).length;
  const open = tasks.filter(function (t) { return t.Status === 'Assigned' || t.Status === 'Reassigned'; });
  const pendingLate = open.filter(function (t) { return t.DueDate && t.DueDate < today; }).length;

  const monthly = [];
  if (isDate_(start)) {
    for (let m = 1; m <= months; m++) {
      const from = addMonths_(start, m - 1), to = addMonths_(start, m);
      const inM = function (arr) { return arr.filter(function (t) { return t.CompletedDate >= from && t.CompletedDate < to; }).length; };
      const p = inM(proj), q = inM(ppt), ended = today >= to, started = today >= from;
      monthly.push({ month: m, from: from, to: addDays_(to, -1), weekends: countSats_(from, addDays_(to, -1)), projects: p, ppts: q, target: target,
        state: !started ? 'Upcoming' : (p >= target && q >= target) ? 'Met' : ended ? 'Short' : 'In progress' });
    }
  }
  const shortMonths = monthly.filter(function (x) { return x.state === 'Short'; }).map(function (x) { return x.month; });
  const workPct = Math.round(Math.min(1, (proj.length + ppt.length) / ((projTarget + pptTarget) || 1)) * 100);
  const coverPct = days ? Math.round(Math.min(1, coveredN2 / days) * 100) : 0;

  // Module marks (out of 10), trainer ratings, online daily tests and one overall performance score
  const mods = c.modsBy[lv.LevelID] || [];
  const mine = {}; (c.marksBy[id] || []).forEach(function (m) { mine[m.ModuleID] = m; });
  const modMarks = mods.map(function (m) {
    const x = mine[m.ModuleID];
    return { ModuleID: m.ModuleID, ModuleNo: m.ModuleNo, Name: m.Name, FromDay: m.FromDay, ToDay: m.ToDay, Marks: x ? Number(x.Marks) : null, Remarks: x ? x.Remarks : '' };
  });
  const gotMarks = modMarks.filter(function (m) { return m.Marks !== null; });
  const marksTotal = gotMarks.reduce(function (n, m) { return n + m.Marks; }, 0);
  const marksPct = gotMarks.length ? Math.round(marksTotal * 10 / gotMarks.length) : null;
  const RV = { Excellent: 100, Good: 75, Average: 50, 'Needs improvement': 25 };
  const rated = entries.filter(function (e) { return RV[e.Rating]; });
  const ratingPct = rated.length ? Math.round(rated.reduce(function (n, e) { return n + RV[e.Rating]; }, 0) / rated.length) : null;
  const tests = online ? testState_(id, lv, c) : null;
  const attPctV = heldN ? Math.round(presentWks * 100 / heldN) : null;
  const comps = [[marksPct, 40], [attPctV, 25]].concat(online
    ? [[tests.testPct, 20], [tests.daysWithTests ? Math.round(tests.passed * 100 / tests.daysWithTests) : null, 15]]
    : [[workPct, 20], [ratingPct, 15]]);
  const used = comps.filter(function (x) { return x[0] !== null && x[0] !== undefined; });
  const score = used.length ? Math.round(used.reduce(function (n, x) { return n + x[0] * x[1]; }, 0) / used.reduce(function (n, x) { return n + x[1]; }, 0)) : null;
  const batch = c.batchMap[s.OnlineBatch] || {};

  const alerts = [];
  if (active) {
    if (overdue) alerts.push('Level time crossed');
    if (attFlag) alerts.push(attFlag);
    if (reassigned) alerts.push('Reassigned work: ' + reassigned);
    if (missed) alerts.push('Missed work: ' + missed);
    if (pendingLate) alerts.push('Overdue work: ' + pendingLate);
    if (shortMonths.length) alerts.push('Below monthly target (month ' + shortMonths.join(', ') + ')');
  }
  const serious = overdue || attFlag === 'Inactive' || attFlag === 'Take action' || missed > 0;
  return {
    StudentID: id, Name: s.Name, Grade: s.Grade, School: s.School, Status: s.Status, CourseID: s.CourseID, Extra: s.Extra || '',
    ParentName: s.ParentName, Phone1: s.ParentPhone1, Phone2: s.ParentPhone2,
    Course: course.Name || '?', LevelNo: s.CurrentLevel, LevelName: lv.Name || ('Level ' + s.CurrentLevel),
    FromLevel: s.FromLevel, ToLevel: s.ToLevel, LevelStartDate: start, DueDate: due, Months: months, DaysLeft: daysLeft,
    Overdue: overdue, TestResult: lr.Result || '', totalWks: totalWks, doneWks: doneWks,
    days: days, covered: coveredN2, nextDay: nextDay2, coverPct: coverPct, LevelID: lv.LevelID || '',
    Mode: online ? 'Online' : 'Offline', OnlineBatch: s.OnlineBatch || '', BatchName: batch.Name || '',
    modMarks: modMarks, marksTotal: marksTotal, marksOutOf: gotMarks.length * 10, marksPct: marksPct, ratingPct: ratingPct,
    tests: tests, score: score,
    present: presentWks, held: heldN, attPct: attPctV,
    absentStreak: streak, attFlag: attFlag, missedWks: missedWks, lastSeen: lastSeen,
    projDone: proj.length, pptDone: ppt.length, projTarget: projTarget, pptTarget: pptTarget,
    reassigned: reassigned, missed: missed, openCount: open.length, pendingLate: pendingLate,
    monthly: monthly, workPct: workPct, alerts: alerts,
    health: !active ? s.Status : serious ? 'Critical' : alerts.length ? 'Watch' : 'Good',
  };
}

/* ======================= BOOTSTRAP / DASHBOARD ======================= */

function bootstrap_(a, u) {
  const st = settings_();
  let courses = coursesFull_();
  const out = { user: u, batches: batches_(), settings: publicSettings_(st), today: today_() };
  if (u.role === 'teacher') {
    const me = readTable_('Users').find(function (x) { return x.Username === u.username; }) || {};
    const allowed = list_(me.Courses);
    out.myCourses = allowed.length ? allowed : courses.map(function (c) { return c.CourseID; });
    courses = courses.map(function (c) {   // other courses: only names & topics (no PPTs / outcomes)
      if (out.myCourses.indexOf(c.CourseID) >= 0) return c;
      return Object.assign({}, c, { restricted: true, levels: c.levels.map(function (l) {
        return Object.assign({}, l, { days: l.days.map(function (d) { return { Day: d.Day, Topic: d.Topic }; }) });
      }) });
    });
  }
  if (u.role === 'onlinetrainer') {   // online tutors see the courses of their own batches
    out.myCourses = readTable_('OnlineBatches').filter(function (b) { return b.Trainer === u.username; }).map(function (b) { return b.CourseID; });
    courses = courses.map(function (c) { return out.myCourses.indexOf(c.CourseID) >= 0 ? c : Object.assign({}, c, { restricted: true }); });
  }
  if (u.role === 'parent' || u.role === 'student') {
    const me = readTable_('Students').find(function (x) { return x.StudentID === u.studentId; }) || {};
    out.myMode = me.Mode === 'Online' ? 'Online' : 'Offline';
  }
  out.courses = u.role === 'admin' ? courses : hideLinks_(courses);
  if (BILLERS.indexOf(u.role) >= 0) {
    out.products = readTable_('Products').map(clean_).filter(function (p) { return p.Active !== 'No' || u.role === 'admin'; });
    out.staffNames = readTable_('Users').filter(function (x) { return ['superadmin', 'admin', 'manager', 'frontdesk', 'teacher'].indexOf(x.Role) >= 0 && x.Active !== 'No'; })
      .map(function (x) { return x.Name || x.Username; }).sort();
  }
  if (STAFF.indexOf(u.role) >= 0) {
    out.students = readTable_('Students').map(function (s) {
      return { StudentID: s.StudentID, Name: s.Name, Grade: s.Grade, School: s.School, CourseID: s.CourseID,
        CurrentLevel: s.CurrentLevel, FromLevel: s.FromLevel, ToLevel: s.ToLevel, Status: s.Status };
    }).sort(byName_);
  }
  if (SALES.indexOf(u.role) >= 0) {
    out.closers = readTable_('Users').filter(function (x) { return SALES.indexOf(x.Role) >= 0 && x.Active !== 'No'; })
      .map(function (x) { return { Username: x.Username, Name: x.Name || x.Username, Role: x.Role }; });
  }
  return out;
}

function studentList_(a, u) {
  const c = ctx_(), mineB = u && u.role === 'onlinetrainer' ? myBatchIds_(u) : null;
  return c.students.filter(function (s) { return !mineB || mineB.indexOf(s.OnlineBatch) >= 0; })
    .slice().sort(byName_).map(function (s) { return summarize_(s, c); });
}

function sessionInfo_(sess, c) {
  const present = c.att.filter(function (a) { return a.SessionID === sess.SessionID; });
  const entries = c.prog.filter(function (e) { return e.SessionID === sess.SessionID; });
  const done = {}; entries.forEach(function (e) { if (entryDone_(e, c)) done[e.StudentID] = 1; });
  const pend = present.filter(function (a) { return !done[a.StudentID]; }).length;
  return Object.assign(clean_(sess), { TeacherName: c.names[sess.Teacher] || sess.Teacher, students: present.length,
    updated: present.length - pend, pending: pend });
}

function dashboard_(a) {
  a = a || {};
  const c = ctx_();
  const split = ['Offline', 'Online'].map(function (m) {
    const l = c.students.filter(function (s) { return modeOf_(s) === m; });
    const st = function (x) { return l.filter(function (s) { return s.Status === x; }).length; };
    return { Mode: m, Total: l.length, Active: st('Active'), Discontinued: st('Discontinued'), Completed: st('Completed'), OnHold: st('On hold') };
  });
  if (a.StudentMode) c.students = c.students.filter(function (s) { return modeOf_(s) === a.StudentMode; });
  const sums = c.students.map(function (s) { return summarize_(s, c); });
  const active = sums.filter(function (s) { return s.Status === 'Active'; });
  const cnt = function (f) { return active.filter(f).length; };
  const byStatus = function (x) { return sums.filter(function (s) { return s.Status === x; }).length; };
  const sess = c.sessions.map(function (x) { return sessionInfo_(x, c); });
  const pendingSessions = sess.filter(function (x) { return x.pending > 0; }).sort(function (a, b) { return a.Date < b.Date ? 1 : -1; });
  const stats = {
    total: sums.length, active: active.length, completed: byStatus('Completed'), discontinued: byStatus('Discontinued'), onhold: byStatus('On hold'),
    irregular: cnt(function (s) { return s.attFlag === 'Not regular'; }),
    takeAction: cnt(function (s) { return s.attFlag === 'Take action'; }),
    inactive: cnt(function (s) { return s.attFlag === 'Inactive'; }),
    regular: cnt(function (s) { return !s.attFlag; }),
    overdue: cnt(function (s) { return s.Overdue; }),
    weakWork: cnt(function (s) { return s.reassigned || s.missed || s.pendingLate; }),
    testSoon: cnt(function (s) { return !s.Overdue && s.DaysLeft !== null && s.DaysLeft <= 14 && s.TestResult !== 'Pass'; }),
    pendingUpdates: pendingSessions.reduce(function (n, x) { return n + x.pending; }, 0),
  };
  const lastWk = c.ongoingWk || c.lastDoneWk;
  const weekend = sess.filter(function (x) { return wk_(x.Date) === lastWk; }).sort(function (a, b) { return (a.Date + a.Batch).localeCompare(b.Date + b.Batch); });
  const courses = coursesFull_().map(function (co) {
    return { Name: co.Name, levels: co.levels.map(function (l) {
      return { Name: l.Name, LevelNo: l.LevelNo, students: active.filter(function (s) { return s.CourseID === co.CourseID && String(s.LevelNo) === String(l.LevelNo); }).length };
    }), total: active.filter(function (s) { return s.CourseID === co.CourseID; }).length };
  });
  const since = addDays_(c.today, -14), sname = {};
  c.students.forEach(function (s) { sname[s.StudentID] = s.Name; });
  const comments = readTable_('Comments').filter(function (x) { return x.ByRole === 'parent' && x.Timestamp.slice(0, 10) >= since; })
    .map(function (x) { return Object.assign(clean_(x), { StudentName: sname[x.StudentID] || x.StudentID }); })
    .sort(function (a, b) { return a.Timestamp < b.Timestamp ? 1 : -1; }).slice(0, 15);
  const attention = active.filter(function (s) { return s.alerts.length; })
    .sort(function (a, b) { return b.absentStreak - a.absentStreak || b.alerts.length - a.alerts.length; });
  const fc = feeCtx_(), fr = c.students.map(function (x) { return feeRow_(x, fc); }).filter(function (x) { return x.Status !== 'Discontinued'; });
  const month = c.today.slice(0, 7);
  const fees = {
    collectedMonth: readTable_('Payments').filter(function (p) { return p.Date.slice(0, 7) === month; }).reduce(function (n, p) { return n + money_(p.Amount); }, 0),
    overdueAmount: fr.reduce(function (n, x) { return n + x.Overdue; }, 0), overdueStudents: fr.filter(function (x) { return x.Overdue > 0; }).length,
    pendingTotal: fr.reduce(function (n, x) { return n + x.Pending; }, 0), dueSoon: fr.filter(function (x) { return x.State === 'Due soon'; }).length,
    noJoin: fr.filter(function (x) { return x.Status === 'Active' && !x.JoinDate; }).length,
    itemsPending: fr.reduce(function (n, x) { return n + x.ItemsPending; }, 0),
  };
  fees.collectedYear = readTable_('Payments').filter(function (p) { return p.Date.slice(0, 4) === c.today.slice(0, 4) && (!a.StudentMode || c.students.some(function (s) { return s.StudentID === p.StudentID; })); })
    .reduce(function (n, p) { return n + money_(p.Amount); }, 0);
  if (a.StudentMode) fees.collectedMonth = readTable_('Payments').filter(function (p) { return p.Date.slice(0, 7) === month && c.students.some(function (s) { return s.StudentID === p.StudentID; }); })
    .reduce(function (n, p) { return n + money_(p.Amount); }, 0);
  return { stats: stats, attention: attention, pendingSessions: pendingSessions, weekend: weekend, weekendOf: lastWk, split: split, mode: a.StudentMode || '',
    courses: courses, comments: comments, today: c.today, fees: fees };
}

/* ======================= STUDENT REPORT ======================= */

function studentReport_(a, u) {
  const id = (u.role === 'parent' || u.role === 'student') ? u.studentId : a.StudentID;
  const c = ctx_();
  const s = c.students.find(function (x) { return x.StudentID === id; });
  if (!s) throw new Error('Student not found');
  if (u.role === 'onlinetrainer' && myBatchIds_(u).indexOf(s.OnlineBatch) < 0) throw new Error('This student is not in your online batch');
  const sum = summarize_(s, c);
  const lname = function (co, no) { const l = c.levelMap[co + '|' + no]; return l ? l.Name : 'Level ' + no; };
  const history = (c.histBy[id] || []).map(function (h) {
    return Object.assign(clean_(h), { Course: (c.courseMap[h.CourseID] || {}).Name || '', LevelName: lname(h.CourseID, h.LevelNo) });
  }).sort(function (x, y) { return x.StartDate < y.StartDate ? -1 : 1; });
  const comments = groupBy_(readTable_('Comments').filter(function (x) { return x.StudentID === id; }).map(clean_)
    .sort(function (x, y) { return x.Timestamp < y.Timestamp ? -1 : 1; }), 'EntryID');
  const entries = {}; (c.progBy[id] || []).forEach(function (e) { entries[e.SessionID] = e; });
  const diary = (c.attBy[id] || []).map(function (at) {
    const e = entries[at.SessionID] || {};
    return { Date: at.Date, Batch: at.Batch, Attendance: 'Present', Teacher: c.names[at.Teacher] || at.Teacher, EntryID: e.EntryID || '',
      LevelName: e.LevelNo ? lname(e.CourseID, e.LevelNo) : '', Day: e.Day || '', Topic: e.Topic || '', Rating: e.Rating || '',
      Notes: e.Notes || '', PhotoURL: e.PhotoURL || '', comments: comments[e.EntryID] || [] };
  }).concat(sum.missedWks.map(function (w) {
    return { Date: w, Batch: 'Weekend of ' + w, Attendance: 'Absent', comments: [] };
  })).sort(function (x, y) { return x.Date < y.Date ? 1 : -1; });
  if (s.Mode === 'Online') {   // online students: their batch's classes, joined or missed, with recordings
    diary.length = 0;
    const joined = {}; (c.oattBy[id] || []).forEach(function (a) { if (a.Joined === 'Yes') joined[a.ClassID] = 1; });
    const b = c.batchMap[s.OnlineBatch] || {};
    (c.oclsBy[s.OnlineBatch] || []).filter(function (x) { return x.Status !== 'Cancelled' && (!isDate_(s.JoinDate) || x.Date >= s.JoinDate); })
      .sort(function (x, y) { return x.Date < y.Date ? 1 : -1; }).forEach(function (x) {
        diary.push({ Date: x.Date, Batch: 'Online · ' + (b.Name || ''), Attendance: joined[x.ClassID] ? 'Present' : 'Absent', Online: true,
          Teacher: c.names[x.Trainer] || x.Trainer, Day: x.Day, Topic: x.Topic, ExpiresOn: x.ExpiresOn, comments: [],
          RecordingURL: (u.role === 'parent' || u.role === 'student') && !joined[x.ClassID] ? '' : x.RecordingURL });
      });
  }
  const lv = c.levelMap[s.CourseID + '|' + s.CurrentLevel] || {};
  const covered = {};
  (c.progBy[id] || []).forEach(function (e) { if (e.CourseID === s.CourseID && String(e.LevelNo) === String(s.CurrentLevel) && e.Day) covered[e.Day] = e.Date; });
  const materials = (c.curBy[lv.LevelID] || []).map(clean_).sort(function (x, y) { return Number(x.Day) - Number(y.Day); })
    .map(function (m) { const h = !!m.MaterialURL; delete m.MaterialURL; return Object.assign(m, { CoveredOn: covered[m.Day] || '', HasMaterial: h,
      Locked: s.Mode === 'Online' && c.st.OnlineLockSlides !== 'No' && sum.tests ? Number(m.Day) > sum.tests.unlockedUpTo : false }); });
  const tasks = (c.tasksBy[id] || []).map(function (t) {
    return Object.assign(clean_(t), { LevelName: lname(t.CourseID, t.LevelNo), TeacherName: c.names[t.Teacher] || t.Teacher });
  }).sort(function (x, y) { return x.AssignedDate < y.AssignedDate ? 1 : -1; });
  const student = clean_(s);
  student.CourseName = sum.Course;
  student.FromName = lname(s.CourseID, s.FromLevel); student.ToName = lname(s.CourseID, s.ToLevel);
  return { student: student, summary: sum, history: history, diary: diary, tasks: tasks, materials: materials, today: c.today };
}

/* ======================= STUDENTS (admin) ======================= */

function newHistory_(id, courseId, no, start) {
  const l = levelRow_(courseId, no);
  return { RecordID: uid_(), StudentID: id, CourseID: courseId, LevelNo: no, StartDate: start,
    DueDate: addMonths_(start, num_(l && l.Months, num_(settings_().DefaultMonths, 4))), Result: 'Pending' };
}
function loginName_(base, users) {
  let n = key_(base) || 'user', k = n, i = 2;
  while (users.some(function (u) { return u.Username.toLowerCase() === k; })) k = n + '_' + (i++);
  return k;
}

const STUDENT_TEXT = ['Grade', 'Age', 'School', 'Email', 'FatherName', 'MotherName', 'FatherOccupation', 'MotherOccupation',
  'Address', 'ParentPhone2', 'Notes', 'SourceNote'];
function ageFrom_(dob) {
  if (!isDate_(dob)) return '';
  const t = today_(); let y = Number(t.slice(0, 4)) - Number(dob.slice(0, 4));
  if (t.slice(5) < dob.slice(5)) y--;
  return y >= 0 ? String(y) : '';
}
function findCloser_(v) {
  const k = key_(v);
  if (!k) return null;
  return readTable_('Users').find(function (x) { return SALES.indexOf(x.Role) >= 0 && (key_(x.Username) === k || key_(x.Name) === k); }) || null;
}
function findStudent_(v) {
  const k = key_(v);
  if (!k) return null;
  return readTable_('Students').find(function (x) { return key_(x.StudentID) === k; }) ||
    readTable_('Students').find(function (x) { return key_(x.Name) === k; }) || null;
}
function fixHistoryStart_(s) {
  const h = readTable_('LevelHistory').filter(function (x) { return x.StudentID === s.StudentID && x.CourseID === s.CourseID && String(x.LevelNo) === String(s.CurrentLevel); }).pop();
  if (!h) { appendObjs_('LevelHistory', [newHistory_(s.StudentID, s.CourseID, s.CurrentLevel, s.LevelStartDate)]); return; }
  h.StartDate = s.LevelStartDate; h.DueDate = newHistory_(s.StudentID, s.CourseID, s.CurrentLevel, s.LevelStartDate).DueDate;
  updateObj_('LevelHistory', h);
}

/** Enrol a new student (with fee plan, admission fee and kit) or edit an existing one. */
// Permanently delete a student and everything linked to them (admin only).
// Use for mistakes and test entries; for real students who left, mark them Discontinued instead.
function deleteStudent_(a) {
  const id = String(a.StudentID || '').trim();
  const s = readTable_('Students').find(function (x) { return x.StudentID === id; });
  if (!s) throw new Error('Student not found');
  if (String(a.confirm || '').trim().toUpperCase() !== id.toUpperCase()) throw new Error('Type the roll number ' + id + ' exactly to confirm');
  const removed = {};
  // 1. Delete the student's photos (class progress and project/PPT photos) from storage.
  let me = ''; try { me = Session.getEffectiveUser().getEmail(); } catch (e) { /* ignore */ }
  let photos = 0;
  ['Progress', 'Tasks'].forEach(function (t) {
    readTable_(t).filter(function (x) { return x.StudentID === id && x.PhotoURL; }).forEach(function (x) {
      const fid = fileId_(x.PhotoURL); if (!fid) return;
      try { const f = DriveApp.getFileById(fid); const o = f.getOwner && f.getOwner(); if (!o || !me || o.getEmail() === me) { f.setTrashed(true); photos++; } } catch (e) { /* already gone */ }
    });
  });
  if (photos) removed.Photos = photos;
  // 2. Remove this student as "referred by" on other students.
  readTable_('Students').filter(function (x) { return x.ReferredBy === id; }).forEach(function (x) { x.ReferredBy = ''; updateObj_('Students', x); });
  // 3. Delete every record linked to the student, including the student and parent logins.
  ['Students', 'LevelHistory', 'Attendance', 'Progress', 'Tasks', 'Comments', 'FeePlans', 'Payments', 'Purchases', 'Marks', 'Attempts',
    'OnlineAttendance', 'Reminders', 'PayLinks', 'Users'].forEach(function (t) {
    if (!SCHEMA[t] || SCHEMA[t].indexOf('StudentID') < 0) return;
    const rows = readTable_(t).filter(function (x) { return x.StudentID === id; });
    if (rows.length) { deleteRows_(t, rows); removed[t] = rows.length; }
  });
  return { ok: true, message: s.Name + ' (' + id + ') and all linked records were deleted', removed: removed };
}

function saveStudent_(a, u) {
  u = u || { username: 'admin', role: 'admin', name: 'Admin' };
  const name = String(a.Name || '').trim();
  if (!name) throw new Error('Student name is required');
  const course = findCourse_(a.CourseID || a.Course);
  if (!course) throw new Error('Choose a course (add it first under Courses)');
  const fromL = findLevel_(course.CourseID, a.FromLevel), toL = findLevel_(course.CourseID, a.ToLevel || a.FromLevel);
  if (!fromL || !toL) throw new Error('Choose "from" and "to" levels that exist in ' + course.Name);
  const from = Number(fromL.LevelNo), to = Number(toL.LevelNo);
  if (from > to) throw new Error('"From level" cannot be after "To level"');
  const phone1 = String(a.ParentPhone1 || '').trim();
  if (!phone1) throw new Error('Phone number 1 is required');
  const dob = toIsoDate_(a.DOB), join = toIsoDate_(a.JoinDate), admission = toIsoDate_(a.AdmissionDate);
  const levelsInPlan = readTable_('Levels').filter(function (l) { return l.CourseID === course.CourseID && Number(l.LevelNo) >= from && Number(l.LevelNo) <= to; });
  const autoMonths = levelsInPlan.reduce(function (n, l) { return n + num_(l.Months, 0); }, 0);
  const duration = num_(a.DurationMonths, autoMonths);
  if (duration && (duration < 1 || duration > 60)) throw new Error('Duration must be between 1 and 60 months');
  let source = String(a.Source || '').trim();
  const srcMatch = list_(settings_().Sources).find(function (x) { return key_(x) === key_(source); });
  if (srcMatch) source = srcMatch;
  let referredBy = '';
  if (key_(source) === 'referral' && a.ReferredBy) {
    const r = findStudent_(a.ReferredBy);
    if (!r) throw new Error('Referred-by student "' + a.ReferredBy + '" not found (use roll number or exact name)');
    referredBy = r.StudentID;
  }
  let closedBy = '';
  if (a.ClosedBy) { const c = findCloser_(a.ClosedBy); if (!c) throw new Error('Closed-by person "' + a.ClosedBy + '" not found among managers / front desk'); closedBy = c.Username; }
  else if (u.role === 'manager' || u.role === 'frontdesk') closedBy = u.username;
  const mode = key_(a.Mode) === 'online' ? 'Online' : 'Offline';
  const base = { Name: name, ParentPhone1: phone1, DOB: dob, CourseID: course.CourseID, DurationMonths: duration || '',
    Source: source, ReferredBy: referredBy, ClosedBy: closedBy, Mode: mode };
  STUDENT_TEXT.forEach(function (k) { base[k] = String(a[k] === undefined || a[k] === null ? '' : a[k]).trim(); });
  if (!base.Age && dob) base.Age = ageFrom_(dob);
  base.ParentName = base.FatherName || base.MotherName || String(a.ParentName || '').trim();
  const rows = readTable_('Students');
  const extraIn = a.Extra && typeof a.Extra === 'object' ? a.Extra : null;
  if (extraIn) {
    const old = a.editId ? (rows.find(function (x) { return x.StudentID === a.editId; }) || {}).Extra : '';
    base.Extra = extraJson_(extraIn, old);
  }

  if (a.editId) { // ---- edit existing
    const s = rows.find(function (x) { return x.StudentID === a.editId; });
    if (!s) throw new Error('Student not found');
    if (referredBy === s.StudentID) throw new Error('A student cannot refer himself');
    const changedCourse = s.CourseID !== course.CourseID;
    const start = toIsoDate_(a.LevelStartDate);
    Object.assign(s, base, { CourseID: s.CourseID });
    if (admission) s.AdmissionDate = admission;
    if (join) s.JoinDate = join;
    let msg = 'Saved';
    if (changedCourse) {
      const st = start || join || today_();
      Object.assign(s, { CourseID: course.CourseID, FromLevel: from, ToLevel: to, CurrentLevel: from, LevelStartDate: st, Status: 'Active', StatusDate: today_() });
      appendObjs_('LevelHistory', [newHistory_(s.StudentID, course.CourseID, from, st)]);
      msg = 'Moved to ' + course.Name + ', ' + fromL.Name + ' from ' + st;
    } else {
      s.FromLevel = from; s.ToLevel = to;
      const hs = readTable_('LevelHistory').filter(function (h) { return h.StudentID === s.StudentID && h.CourseID === s.CourseID; });
      const cur = hs.filter(function (h) { return String(h.LevelNo) === String(s.CurrentLevel); }).pop();
      const reqLevel = a.CurrentLevel ? findLevel_(course.CourseID, a.CurrentLevel) : null;
      if (cur && cur.Result === 'Pass' && Number(s.CurrentLevel) < to) {
        const nl = Number(s.CurrentLevel) + 1, st = (start && start !== s.LevelStartDate) ? start : today_();
        Object.assign(s, { CurrentLevel: nl, LevelStartDate: st, Status: 'Active', StatusDate: today_() });
        appendObjs_('LevelHistory', [newHistory_(s.StudentID, s.CourseID, nl, st)]);
        msg = 'Course upgraded. Student moved to ' + (levelRow_(s.CourseID, nl) || {}).Name + ' from ' + st;
      } else {
        const lvl = reqLevel ? Number(reqLevel.LevelNo) : Number(s.CurrentLevel);
        const st = start || s.LevelStartDate || (isDate_(s.JoinDate) ? s.JoinDate : '');
        if (String(lvl) !== String(s.CurrentLevel) || st !== s.LevelStartDate) {
          s.CurrentLevel = lvl; s.LevelStartDate = st;
          fixHistoryStart_(s);
        }
      }
    }
    if (mode === 'Online' && a.OnlineBatch !== undefined && a.OnlineBatch !== s.OnlineBatch) { checkBatchSeat_(a.OnlineBatch, s); s.OnlineBatch = a.OnlineBatch; }
    if (mode === 'Offline') s.OnlineBatch = '';
    updateObj_('Students', s);
    return { StudentID: s.StudentID, message: msg };
  }

  // ---- new student
  let id = String(a.StudentID || '').trim().toUpperCase();
  if (id) {
    if (!/^[A-Z0-9\-\/]{1,20}$/.test(id)) throw new Error('Roll number can only have letters, numbers, - and /');
    if (rows.some(function (r) { return r.StudentID.toUpperCase() === id; })) throw new Error('Roll number ' + id + ' already exists');
  } else id = nextId_('S', rows.map(function (r) { return r.StudentID; }));
  const st = toIsoDate_(a.LevelStartDate) || join || '';
  let ob = '';
  if (mode === 'Online' && a.OnlineBatch) { checkBatchSeat_(a.OnlineBatch, { CourseID: course.CourseID, CurrentLevel: from }); ob = a.OnlineBatch; }
  appendObjs_('Students', [Object.assign({ StudentID: id, FromLevel: from, ToLevel: to, CurrentLevel: from, OnlineBatch: ob,
    LevelStartDate: st, Status: 'Active', StatusDate: today_(), JoinDate: join, AdmissionDate: admission || today_() }, base)]);
  appendObjs_('LevelHistory', [newHistory_(id, course.CourseID, from, st)]);
  const users = readTable_('Users'), creds = [], add = [];
  [[id, 'student', name], ['p' + id, 'parent', base.ParentName || ('Parent of ' + name)]].forEach(function (x) {
    const un = loginName_(x[0], users.concat(add)), p = pin_(4);
    creds.push({ Username: un, PIN: p, Role: x[1] });
    add.push({ Username: un, PIN: p, Role: x[1], Name: x[2], StudentID: id, Phone: x[1] === 'parent' ? phone1 : '', Active: 'Yes' });
  });
  appendObjs_('Users', add);
  const receipts = [];
  const f = a.Fee || {};
  if (money_(f.Total) > 0) {
    saveFeePlan_({ StudentID: id, PlanType: f.PlanType, Total: f.Total, AdmissionFee: f.AdmissionFee, Installments: f.Installments, GapDays: f.GapDays, Notes: f.Notes }, u);
    if (f.CollectAdmission && money_(f.AdmissionFee) > 0) {
      receipts.push(addPayment_({ StudentID: id, Amount: f.AdmissionFee, Mode: f.Mode, Date: admission || today_(), Towards: 'Fee', Note: 'Admission fee', Reference: f.Reference }, u).payment);
    }
  }
  const k = a.Kit || {};
  if (String(k.Item || '').trim()) {
    const r = savePurchase_({ StudentID: id, Type: 'Kit', Item: k.Item, Amount: k.Amount, Provided: k.Provided, Collect: k.Collected, Mode: k.Mode || f.Mode }, u);
    if (r.payment) receipts.push(r.payment);
  }
  return { StudentID: id, credentials: creds, receipts: receipts, message: 'Student enrolled' };
}

/** Rows from an uploaded Excel / pasted table. Column names are matched loosely. */
function importStudents_(a, u) {
  const MAP = {
    StudentID: ['rollno', 'rollnumber', 'roll', 'studentid', 'id', 'admissionno'],
    Name: ['name', 'studentname', 'student'], Grade: ['grade', 'class', 'std', 'standard'], Age: ['age'],
    DOB: ['dob', 'dateofbirth', 'birthdate'], Email: ['email', 'emailid', 'mail'],
    School: ['school', 'schoolname'], Course: ['course', 'coursename', 'program'],
    DurationMonths: ['duration', 'durationmonths', 'months', 'coursemonths'],
    FromLevel: ['fromlevel', 'from', 'startlevel', 'level'], ToLevel: ['tolevel', 'to', 'endlevel'],
    LevelStartDate: ['levelstartdate', 'startdate', 'start'],
    AdmissionDate: ['admissiondate', 'dateofadmission'], JoinDate: ['joiningdate', 'joindate', 'doj', 'dateofjoining'],
    FatherName: ['fathername', 'father'], MotherName: ['mothername', 'mother'],
    FatherOccupation: ['fatheroccupation'], MotherOccupation: ['motheroccupation'],
    ParentName: ['parentname', 'parent', 'guardian'], Address: ['address'],
    ParentPhone1: ['phone1', 'phonenumber1', 'parentphone1', 'parentphone', 'phone', 'mobile', 'mobile1', 'contact'],
    ParentPhone2: ['phone2', 'phonenumber2', 'parentphone2', 'mobile2', 'alternatephone', 'alternate'],
    ClosedBy: ['closedby', 'salesperson', 'counsellor', 'closedperson'], Source: ['source', 'leadsource', 'howjoined', 'howdidtheyjoin'],
    ReferredBy: ['referredby', 'referral', 'referrer', 'referralstudent'], SourceNote: ['sourcenote', 'branch', 'remarks'],
    Mode: ['mode', 'classmode', 'onlineoffline', 'classtype'], OnlineBatch: ['onlinebatch', 'onlinebatchid'],
    FeeTotal: ['totalfee', 'fee', 'fees', 'totalamount', 'coursefee'], FeeAdmission: ['admissionfee'],
    FeeInstallments: ['installments', 'noofinstallments', 'emi'], FeeGap: ['payevery', 'installmentgap', 'gapdays', 'gap'], AdmissionPaid: ['admissionfeepaid', 'admissionpaid'],
  };
  const done = [], errors = [];
  (a.rows || []).forEach(function (r, i) {
    const keyed = {}; Object.keys(r).forEach(function (k) { keyed[key_(k)] = r[k]; });
    const o = {};
    Object.keys(MAP).forEach(function (f) { const k = MAP[f].find(function (x) { return keyed[x] !== undefined && String(keyed[x]).trim() !== ''; }); o[f] = k ? String(keyed[k]).trim() : ''; });
    if (!o.Name) return;
    if (money_(o.FeeTotal) > 0) {
      const n = num_(o.FeeInstallments, 1);
      o.Fee = { Total: o.FeeTotal, AdmissionFee: o.FeeAdmission || 0, PlanType: n > 1 ? 'Installment' : 'Full', Installments: n, GapDays: /15/.test(o.FeeGap) ? 15 : '',
        CollectAdmission: /^(y|yes|paid|1|true)$/i.test(o.AdmissionPaid), Mode: 'Cash' };
    }
    try {
      const res = saveStudent_(o, u);
      done.push({ StudentID: res.StudentID, Name: o.Name, credentials: res.credentials });
    } catch (e) { errors.push('Row ' + (i + 2) + ' (' + o.Name + '): ' + e.message); }
  });
  return { added: done, errors: errors };
}

function setStudentStatus_(a) {
  if (STATUSES.indexOf(a.Status) < 0) throw new Error('Unknown status');
  const s = readTable_('Students').find(function (x) { return x.StudentID === a.StudentID; });
  if (!s) throw new Error('Student not found');
  s.Status = a.Status; s.StatusDate = today_();
  if (a.Note) s.Notes = (s.Notes ? s.Notes + ' | ' : '') + today_() + ' ' + a.Status + ': ' + a.Note;
  updateObj_('Students', s);
  return { message: s.Name + ' is now ' + a.Status };
}

/* ======================= USERS ======================= */

function saveUser_(a) {
  const un = String(a.Username || '').trim();
  if (!/^[A-Za-z0-9._-]{3,}$/.test(un)) throw new Error('Username: at least 3 letters/numbers, no spaces');
  const pin = String(a.PIN || '').trim();
  if (!/^\d{4,8}$/.test(pin)) throw new Error('PIN must be 4 to 8 digits');
  if (ALL.indexOf(a.Role) < 0) throw new Error('Choose a role');
  if (a.Role === 'superadmin' && !(arguments[1] && arguments[1].superadmin)) throw new Error('Only the super admin can create a super admin');
  if ((a.Role === 'parent' || a.Role === 'student') &&
      !readTable_('Students').some(function (s) { return s.StudentID === a.StudentID; })) {
    throw new Error('Choose which student this login belongs to');
  }
  const rows = readTable_('Users');
  const ex = rows.find(function (x) { return x.Username.toLowerCase() === un.toLowerCase(); });
  const o = { Username: un, PIN: pin, Role: a.Role, Name: a.Name || un, StudentID: a.StudentID || '', Phone: a.Phone || '',
    Active: a.Active === 'No' ? 'No' : 'Yes' };
  if (a.Courses !== undefined) o.Courses = a.Courses;
  if (ex) {
    if (ex.Role === 'superadmin' && !(arguments[1] && arguments[1].superadmin)) throw new Error('Only the super admin can change this login');
    if (ex.Role === 'superadmin' && (o.Role !== 'superadmin' || o.Active === 'No') && rows.filter(function (x) { return x.Role === 'superadmin' && x.Active !== 'No'; }).length <= 1) throw new Error('Keep at least one active super admin');
    const admins = rows.filter(function (x) { return x.Role === 'admin' && x.Active !== 'No'; }).length;
    if (ex.Role === 'admin' && (o.Role !== 'admin' || o.Active === 'No') && admins <= 1 && !rows.some(function (x) { return x.Role === 'superadmin'; })) throw new Error('Keep at least one active admin');
    Object.assign(ex, o); updateObj_('Users', ex);
  } else appendObjs_('Users', [o]);
  return true;
}
function listUsers_(a, u) {
  const rows = readTable_('Users').map(clean_);
  if (u.superadmin) return rows;
  if (u.role === 'admin') return rows.map(function (x) { if (x.Role !== 'superadmin') return x; const c = Object.assign({}, x); delete c.PIN; return c; });
  return rows.filter(function (x) { return STAFF.indexOf(x.Role) >= 0; })   // managers see staff, without PINs
    .map(function (x) { const c = Object.assign({}, x); delete c.PIN; return c; });
}
/** Creates a staff login with an automatic ID: trainers T001…, managers M001…, front desk F001… */
function createStaff_(a) {
  const name = String(a.Name || '').trim();
  const role = a.Role || 'teacher';
  const prefix = { teacher: 'T', onlinetrainer: 'OT', manager: 'M', frontdesk: 'F', admin: 'A', billing: 'BILLING' }[role];
  if (!prefix) throw new Error('Choose a role');
  if (!name) throw new Error('Name is required');
  const users = readTable_('Users');
  const re = new RegExp('^' + prefix + '\\d+$', 'i');
  let un = nextId_(prefix, users.filter(function (u) { return re.test(u.Username); }).map(function (u) { return u.Username.toUpperCase(); }));
  if (role === 'billing' && !users.some(function (u) { return u.Username.toUpperCase() === 'BILLING'; })) un = 'BILLING';  // simple shared counter login
  const pin = pin_(6);
  appendObjs_('Users', [{ Username: un, PIN: pin, Role: role, Name: name, Phone: a.Phone || '', Active: 'Yes', Courses: (a.Courses || []).join(',') }]);
  return { Username: un, PIN: pin, Name: name, Role: role };
}
function setUserCourses_(a) {
  const u = readTable_('Users').find(function (x) { return x.Username === a.Username; });
  if (!u) throw new Error('User not found');
  const valid = readTable_('Courses').map(function (c) { return c.CourseID; });
  u.Courses = (a.Courses || []).filter(function (c) { return valid.indexOf(c) >= 0; }).join(',');
  updateObj_('Users', u);
  return { ok: true };
}
function resetPin_(a, me) {
  const u = readTable_('Users').find(function (x) { return x.Username === a.Username; });
  if (!u) throw new Error('User not found');
  if (u.Role === 'superadmin' && !(me && me.superadmin)) throw new Error('Only the super admin can reset this PIN');
  u.PIN = pin_(STAFF.indexOf(u.Role) >= 0 ? 6 : 4);
  updateObj_('Users', u);
  return { Username: u.Username, PIN: u.PIN };
}
function deleteUser_(a, u) {
  const rows = readTable_('Users');
  const ex = rows.find(function (x) { return x.Username === a.Username; });
  if (!ex) throw new Error('User not found');
  if (ex.Username === u.username) throw new Error('You cannot delete your own login');
  if (ex.Role === 'superadmin' && !u.superadmin) throw new Error('Only the super admin can delete this login');
  if (ex.Role === 'admin' && rows.filter(function (x) { return x.Role === 'admin'; }).length <= 1 && !rows.some(function (x) { return x.Role === 'superadmin'; })) throw new Error('Keep at least one admin');
  if (ex.Role === 'teacher' && readTable_('Sessions').some(function (s) { return s.Teacher === ex.Username; })) {
    throw new Error('This trainer has class records. Set Active = No instead, so the history stays.');
  }
  if (readTable_('Students').some(function (s) { return s.ClosedBy === ex.Username; }) ||
      readTable_('Payments').some(function (p) { return p.ReceivedBy === ex.Username; })) {
    throw new Error('This person has admissions or payments recorded. Set Active = No instead, so the history stays.');
  }
  deleteRows_('Users', [ex]);
  return true;
}

/* ======================= CLASSES (sessions) ======================= */

function getSession_(id, u, edit) {
  const s = readTable_('Sessions').find(function (x) { return x.SessionID === id; });
  if (!s) throw new Error('Class not found');
  if (u.role === 'teacher' && s.Teacher !== u.username) throw new Error('This class belongs to another trainer');
  return s;
}

function openSession_(a, u) {
  if (batches_().indexOf(a.Batch) < 0) throw new Error('Choose a batch');
  if (!isDate_(a.Date)) throw new Error('Choose the class date');
  if (a.Date > today_()) throw new Error('You cannot open a class for a future date');
  const rows = readTable_('Sessions');
  const ex = rows.find(function (s) { return s.Date === a.Date && s.Batch === a.Batch && s.Teacher === u.username; });
  if (ex) return { SessionID: ex.SessionID };
  const id = 'CL-' + a.Date.replace(/-/g, '') + '-' + uid_().slice(0, 5);
  appendObjs_('Sessions', [{ SessionID: id, Date: a.Date, Batch: a.Batch, Teacher: u.username, Status: 'Open', CreatedAt: now_() }]);
  return { SessionID: id };
}

function sessions_(a, u) {
  const c = ctx_();
  return c.sessions.filter(function (s) {
    return (u.role !== 'teacher' || s.Teacher === u.username) && (!a.Teacher || s.Teacher === a.Teacher) &&
      (!a.Batch || s.Batch === a.Batch) && (!a.From || s.Date >= a.From) && (!a.To || s.Date <= a.To);
  }).map(function (s) { return sessionInfo_(s, c); })
    .sort(function (x, y) { return (y.Date + y.Batch).localeCompare(x.Date + x.Batch); }).slice(0, a.limit || 300);
}

function sessionDetail_(a, u) {
  const sess = getSession_(a.SessionID, u);
  const c = ctx_();
  const info = sessionInfo_(sess, c);
  const present = c.att.filter(function (x) { return x.SessionID === sess.SessionID; });
  const students = present.map(function (at) {
    const s = c.students.find(function (x) { return x.StudentID === at.StudentID; }) || { StudentID: at.StudentID, Name: '?' };
    const sum = summarize_(s, c), lv = c.levelMap[s.CourseID + '|' + s.CurrentLevel] || {};
    const e = c.prog.find(function (x) { return x.SessionID === sess.SessionID && x.StudentID === s.StudentID; });
    const openTasks = (c.tasksBy[s.StudentID] || []).filter(function (t) { return t.Status === 'Assigned' || t.Status === 'Reassigned'; }).map(clean_);
    const given = (c.tasksBy[s.StudentID] || []).filter(function (t) { return t.SessionID === sess.SessionID; }).map(clean_);
    return { StudentID: s.StudentID, Name: s.Name, Grade: s.Grade, School: s.School, Course: sum.Course, LevelName: sum.LevelName,
      LevelID: lv.LevelID || '', nextDay: sum.nextDay, covered: sum.covered, days: sum.days, attFlag: sum.attFlag,
      projDone: sum.projDone, pptDone: sum.pptDone, projTarget: sum.projTarget, pptTarget: sum.pptTarget,
      entry: e ? clean_(e) : null, done: entryDone_(e, c), openTasks: openTasks, given: given, MarkedAt: at.Timestamp };
  }).sort(function (x, y) { return (x.done - y.done) || byName_(x, y); });
  return { session: info, students: students, canEdit: u.role === 'admin' || sess.Teacher === u.username };
}

function markPresent_(a, u) {
  const sess = getSession_(a.SessionID, u, true);
  const s = readTable_('Students').find(function (x) { return x.StudentID === a.StudentID; });
  if (!s) throw new Error('Student not found');
  if (s.Status === 'Discontinued') throw new Error(s.Name + ' is marked Discontinued. Ask the admin to make the student Active first.');
  if (s.Status === 'Completed') throw new Error(s.Name + ' has completed the course. Ask the admin to upgrade the course first.');
  if (s.Mode === 'Online') throw new Error(s.Name + ' is an ONLINE student. Online attendance is marked by the online tutor.');
  const att = readTable_('Attendance');
  const dup = att.find(function (x) { return x.StudentID === s.StudentID && x.Date === sess.Date && x.Batch === sess.Batch; });
  if (dup) {
    if (dup.SessionID === sess.SessionID) return sessionDetail_(a, u);
    const t = readTable_('Users').find(function (x) { return x.Username === dup.Teacher; });
    throw new Error(s.Name + ' is already marked present in this batch by ' + (t ? t.Name : dup.Teacher));
  }
  appendObjs_('Attendance', [{ SessionID: sess.SessionID, Date: sess.Date, Batch: sess.Batch, StudentID: s.StudentID, Teacher: sess.Teacher, Timestamp: now_() }]);
  let changed = false;
  if (s.Status === 'On hold') { s.Status = 'Active'; s.StatusDate = today_(); changed = true; }
  if (!isDate_(s.JoinDate) || s.JoinDate > sess.Date) { s.JoinDate = sess.Date; changed = true; }  // first class = joining date
  if (!isDate_(s.LevelStartDate)) { s.LevelStartDate = sess.Date; changed = true; fixHistoryStart_(s); }
  if (changed) updateObj_('Students', s);
  if (sess.Status === 'Completed') { sess.Status = 'Open'; sess.CompletedAt = ''; updateObj_('Sessions', sess); }
  return sessionDetail_(a, u);
}

function removePresent_(a, u) {
  const sess = getSession_(a.SessionID, u, true);
  deleteRows_('Attendance', readTable_('Attendance').filter(function (x) { return x.SessionID === sess.SessionID && x.StudentID === a.StudentID; }));
  deleteRows_('Progress', readTable_('Progress').filter(function (x) { return x.SessionID === sess.SessionID && x.StudentID === a.StudentID; }));
  return sessionDetail_(a, u);
}

function saveProgress_(a, u) {
  const sess = getSession_(a.SessionID, u, true);
  if (!readTable_('Attendance').some(function (x) { return x.SessionID === sess.SessionID && x.StudentID === a.StudentID; })) {
    throw new Error('Mark the student present first');
  }
  const s = readTable_('Students').find(function (x) { return x.StudentID === a.StudentID; });
  const lv = levelRow_(s.CourseID, s.CurrentLevel) || {};
  if (RATINGS.indexOf(a.Rating) < 0) throw new Error('Choose how the student did (Excellent / Good / Average / Needs improvement)');
  const cur = readTable_('Curriculum').find(function (m) { return m.LevelID === lv.LevelID && Number(m.Day) === Number(a.Day); });
  const topic = String(a.Topic || '').trim() || (cur ? cur.Topic : '');
  if (!topic) throw new Error('Choose the curriculum day (or type the topic) covered today');
  const rows = readTable_('Progress');
  const ex = rows.find(function (x) { return x.SessionID === sess.SessionID && x.StudentID === s.StudentID; });
  let url = '';
  if (a.photo && a.photo.data) {
    url = saveFile_({ data: a.photo.data, mime: a.photo.mime || 'image/jpeg',
      name: sess.Date + ' ' + sess.Batch + ' ' + s.StudentID + ' ' + s.Name + '.jpg' }, 'Student Photos');
  }
  if (!url && !(ex && ex.PhotoURL) && needPhoto_()) throw new Error('Please take a photo of ' + s.Name + ' before saving');
  const o = { EntryID: ex ? ex.EntryID : uid_(), SessionID: sess.SessionID, Date: sess.Date, Batch: sess.Batch, StudentID: s.StudentID,
    Teacher: sess.Teacher, CourseID: s.CourseID, LevelNo: s.CurrentLevel, Day: a.Day || '', Topic: topic, Rating: a.Rating,
    Notes: String(a.Notes || '').trim(), PhotoURL: url || (ex && ex.PhotoURL) || '', Timestamp: now_() };
  if (ex) { Object.assign(ex, o); updateObj_('Progress', ex); } else appendObjs_('Progress', [o]);
  if (a.Task && a.Task.Type && String(a.Task.Topic || '').trim()) {
    assignTask_({ StudentIDs: [s.StudentID], Type: a.Task.Type, Topic: a.Task.Topic, AssignedDate: sess.Date,
      DueDate: a.Task.DueDate || addDays_(sess.Date, 7), SessionID: sess.SessionID }, { username: sess.Teacher, role: 'admin' });
  }
  return sessionDetail_(a, u);
}

function completeSession_(a, u) {
  const sess = getSession_(a.SessionID, u, true);
  const d = sessionDetail_(a, u);
  if (!d.students.length) throw new Error('No students marked present in this class yet');
  const left = d.students.filter(function (s) { return !s.done; });
  if (left.length) throw new Error('Progress is not completed for ' + left.length + ' student(s): ' + left.map(function (s) { return s.Name; }).join(', '));
  sess.Status = 'Completed'; sess.CompletedAt = now_(); updateObj_('Sessions', sess);
  return sessionDetail_(a, u);
}

/* ======================= PROJECTS & PPTs ======================= */

function assignTask_(a, u) {
  if (['Project', 'PPT'].indexOf(a.Type) < 0) throw new Error('Choose Project or PPT');
  if (!String(a.Topic || '').trim()) throw new Error('Write the topic');
  if (!isDate_(a.AssignedDate) || !isDate_(a.DueDate)) throw new Error('Choose given date and due date');
  if (a.DueDate < a.AssignedDate) throw new Error('Due date cannot be before the given date');
  const ids = a.StudentIDs || [];
  if (!ids.length) throw new Error('Choose at least one student');
  let teacher = u.username;
  if (a.SessionID) teacher = getSession_(a.SessionID, u, true).Teacher;
  const studs = readTable_('Students');
  const mineB = u.role === 'onlinetrainer' ? myBatchIds_(u) : null;
  const add = ids.map(function (id) {
    const s = studs.find(function (x) { return x.StudentID === id; });
    if (!s) throw new Error('Student ' + id + ' not found');
    if (mineB && mineB.indexOf(s.OnlineBatch) < 0) throw new Error(s.Name + ' is not in your online batch');
    return { TaskID: uid_(), StudentID: id, CourseID: s.CourseID, LevelNo: s.CurrentLevel, Type: a.Type, Topic: String(a.Topic).trim(),
      AssignedDate: a.AssignedDate, DueDate: a.DueDate, Status: 'Assigned', Reassigned: 'No', Teacher: teacher, SessionID: a.SessionID || '' };
  });
  appendObjs_('Tasks', add);
  return { count: add.length };
}

function updateTask_(a, u) {
  const t = readTable_('Tasks').find(function (x) { return x.TaskID === a.TaskID; });
  if (!t) throw new Error('Task not found');
  const today = today_();
  if (a.Remarks) t.Remarks = a.Remarks;
  if (a.op === 'complete') {
    if (t.Status === 'Completed') throw new Error('Already completed');
    const s = readTable_('Students').find(function (x) { return x.StudentID === t.StudentID; }) || {};
    if (a.photo && a.photo.data) {
      t.PhotoURL = saveFile_({ data: a.photo.data, mime: a.photo.mime || 'image/jpeg',
        name: today + ' ' + t.StudentID + ' ' + (s.Name || '') + ' ' + t.Type + ' - ' + t.Topic + '.jpg' }, 'Submissions');
    }
    if (!t.PhotoURL && needPhoto_()) throw new Error('Take a photo of the submitted ' + t.Type + ' first');
    t.Status = 'Completed'; t.CompletedDate = isDate_(a.CompletedDate) ? a.CompletedDate : today;
    updateObj_('Tasks', t);
    if (t.Type === 'Project' && a.autoPPT) {
      appendObjs_('Tasks', [{ TaskID: uid_(), StudentID: t.StudentID, CourseID: t.CourseID, LevelNo: t.LevelNo, Type: 'PPT', Topic: t.Topic,
        AssignedDate: t.CompletedDate, DueDate: addDays_(t.CompletedDate, 7), Status: 'Assigned', Reassigned: 'No',
        Teacher: u.username, SessionID: a.SessionID || '', FromTaskID: t.TaskID }]);
      return { message: 'Project completed. Same topic given as PPT, due ' + addDays_(t.CompletedDate, 7) };
    }
    return { message: t.Type + ' marked completed' };
  }
  if (a.op === 'reassign') {
    if (t.Status === 'Completed') throw new Error('Already completed');
    if (t.Reassigned === 'Yes') throw new Error('This work was already reassigned once. Mark it as Missed instead.');
    t.Status = 'Reassigned'; t.Reassigned = 'Yes'; t.DueDate = isDate_(a.NewDue) ? a.NewDue : addDays_(today, 7);
    updateObj_('Tasks', t);
    return { message: 'Reassigned, new due date ' + t.DueDate + ' (shows as a warning in progress)' };
  }
  if (a.op === 'missed') { t.Status = 'Missed'; updateObj_('Tasks', t); return { message: 'Marked as missed' }; }
  if (a.op === 'delete') {
    if (u.role !== 'admin') throw new Error('Only admin can delete');
    deleteRows_('Tasks', [t]);
    return { message: 'Deleted' };
  }
  throw new Error('Unknown operation');
}

/* ======================= MAJOR TEST ======================= */

function testDue_() {
  const c = ctx_();
  return c.students.filter(function (s) { return s.Status === 'Active'; })
    .map(function (s) { return summarize_(s, c); })
    .filter(function (s) { return s.TestResult !== 'Pass' && (s.Overdue || (s.DaysLeft !== null && s.DaysLeft <= 21)); })
    .sort(function (x, y) { return x.DaysLeft - y.DaysLeft; });
}

function recordTest_(a) {
  const s = readTable_('Students').find(function (x) { return x.StudentID === a.StudentID; });
  if (!s) throw new Error('Student not found');
  if (!isDate_(a.TestDate)) throw new Error('Choose the test date');
  if (['Pass', 'Fail'].indexOf(a.Result) < 0) throw new Error('Choose Pass or Fail');
  const find = function () {
    return readTable_('LevelHistory').filter(function (h) { return h.StudentID === s.StudentID && h.CourseID === s.CourseID && String(h.LevelNo) === String(s.CurrentLevel); }).pop();
  };
  let h = find();
  if (!h) { appendObjs_('LevelHistory', [newHistory_(s.StudentID, s.CourseID, s.CurrentLevel, s.LevelStartDate || a.TestDate)]); h = find(); }
  Object.assign(h, { TestDate: a.TestDate, TestScore: a.TestScore || '', Result: a.Result, Remarks: a.Remarks || '',
    CompletedDate: a.Result === 'Pass' ? a.TestDate : '' });
  updateObj_('LevelHistory', h);
  const curName = (levelRow_(s.CourseID, s.CurrentLevel) || {}).Name || ('Level ' + s.CurrentLevel);
  if (a.Result !== 'Pass') return { message: 'Marked as Fail. ' + s.Name + ' stays in ' + curName + '. Record a re-test when ready.' };
  if (Number(s.CurrentLevel) < Number(s.ToLevel)) {
    const nl = Number(s.CurrentLevel) + 1, start = isDate_(a.NextStartDate) ? a.NextStartDate : addDays_(a.TestDate, 7);
    if (!levelRow_(s.CourseID, nl)) throw new Error('Level ' + nl + ' does not exist in this course. Add it under Courses first.');
    s.CurrentLevel = nl; s.LevelStartDate = start; updateObj_('Students', s);
    appendObjs_('LevelHistory', [newHistory_(s.StudentID, s.CourseID, nl, start)]);
    return { message: 'Passed! Promoted to ' + levelRow_(s.CourseID, nl).Name + ' starting ' + start };
  }
  s.Status = 'Completed'; s.StatusDate = today_(); updateObj_('Students', s);
  return { message: 'Passed! Course completed (' + curName + ' was the last level in the plan). To upgrade, raise "To level" in the student profile.' };
}

/* ======================= REPORTS ======================= */

function attendanceReport_(a) {
  if (!isDate_(a.From) || !isDate_(a.To)) throw new Error('Choose From and To dates');
  const c = ctx_(), f = String(a.Batch || '');
  const match = function (b) { return !f || (f.slice(-1) === '*' ? b.indexOf(f.slice(0, -1)) === 0 : b === f); };
  const studs = {}; c.students.forEach(function (s) { studs[s.StudentID] = s; });
  const lname = function (s) { const l = c.levelMap[s.CourseID + '|' + s.CurrentLevel]; return l ? l.Name : ''; };
  const rows = c.att.filter(function (x) { return x.Date >= a.From && x.Date <= a.To && match(x.Batch); }).map(function (x) {
    const s = studs[x.StudentID] || {};
    return { Date: x.Date, Batch: x.Batch, StudentID: x.StudentID, Name: s.Name || '?', Course: (c.courseMap[s.CourseID] || {}).Name || '',
      Level: lname(s), Trainer: c.names[x.Teacher] || x.Teacher };
  }).sort(function (x, y) { return (x.Date + x.Batch + x.Name).localeCompare(y.Date + y.Batch + y.Name); });
  const cls = {};
  rows.forEach(function (r) {
    const k = r.Date + '|' + r.Batch;
    const o = cls[k] = cls[k] || { Date: r.Date, Batch: r.Batch, Count: 0, Trainers: {}, Names: [] };
    o.Count++; o.Trainers[r.Trainer] = (o.Trainers[r.Trainer] || 0) + 1; o.Names.push(r.Name + ' (' + r.StudentID + ')');
  });
  const byBatch = {};
  rows.forEach(function (r) {
    const o = byBatch[r.Batch] = byBatch[r.Batch] || { Batch: r.Batch, Days: {}, Total: 0, Students: {} };
    o.Days[r.Date] = 1; o.Total++; o.Students[r.StudentID] = 1;
  });
  // Weekend view: who came and who did not come at all that weekend
  const active = c.students.filter(function (s) { return s.Status === 'Active'; });
  const wks = {}; c.att.forEach(function (x) { if (x.Date >= a.From && x.Date <= a.To) { (wks[wk_(x.Date)] = wks[wk_(x.Date)] || {})[x.StudentID] = 1; } });
  const weekends = Object.keys(wks).sort().map(function (w) {
    const notCame = active.filter(function (s) { return !wks[w][s.StudentID] && (s.JoinDate || '') <= addDays_(w, 1); });
    return { Weekend: w, Came: Object.keys(wks[w]).length, NotCame: notCame.length,
      NotCameNames: notCame.map(function (s) { return s.Name + ' (' + s.StudentID + ')'; }) };
  });
  const uniq = {}; rows.forEach(function (r) { uniq[r.StudentID] = 1; });
  return {
    rows: rows,
    classes: Object.keys(cls).sort().map(function (k) {
      const o = cls[k];
      return { Date: o.Date, Batch: o.Batch, Count: o.Count, Names: o.Names,
        Trainers: Object.keys(o.Trainers).map(function (t) { return t + ' (' + o.Trainers[t] + ')'; }).join(', ') };
    }),
    byBatch: Object.keys(byBatch).map(function (k) {
      const o = byBatch[k], n = Object.keys(o.Days).length;
      return { Batch: k, Classes: n, Attendance: o.Total, UniqueStudents: Object.keys(o.Students).length, AvgPerClass: n ? Math.round(o.Total / n * 10) / 10 : 0 };
    }),
    weekends: weekends,
    totals: { Attendance: rows.length, UniqueStudents: Object.keys(uniq).length, Active: active.length },
  };
}

/** Trainer performance for a period: classes, students taught, updates, projects and PPTs. */
function trainerReport_(a) {
  if (!isDate_(a.From) || !isDate_(a.To)) throw new Error('Choose From and To dates');
  const c = ctx_(), inR = function (d) { return d >= a.From && d <= a.To; };
  const sess = c.sessions.filter(function (s) { return inR(s.Date); }).map(function (s) { return sessionInfo_(s, c); });
  const people = {};
  c.users.filter(function (x) { return x.Role === 'teacher'; }).forEach(function (t) { people[t.Username] = 1; });
  sess.forEach(function (s) { people[s.Teacher] = 1; });
  const ranking = Object.keys(people).map(function (t) {
    const my = sess.filter(function (s) { return s.Teacher === t; });
    const att = c.att.filter(function (x) { return x.Teacher === t && inR(x.Date); });
    const uniq = {}; att.forEach(function (x) { uniq[x.StudentID] = 1; });
    const ent = c.prog.filter(function (e) { return e.Teacher === t && inR(e.Date); });
    const tk = c.tasks.filter(function (x) { return x.Teacher === t && inR(x.AssignedDate); });
    const of = function (type, st) { return tk.filter(function (x) { return x.Type === type && (!st || st.indexOf(x.Status) >= 0); }).length; };
    const pptA = of('PPT'), pptC = of('PPT', ['Completed']), projA = of('Project'), projC = of('Project', ['Completed']);
    return { Username: t, Trainer: c.names[t] || t, Classes: my.length, ClassesCompleted: my.filter(function (s) { return s.Status === 'Completed'; }).length,
      StudentsTaught: att.length, DifferentStudents: Object.keys(uniq).length, Updates: ent.length,
      WithPhoto: ent.filter(function (e) { return e.PhotoURL; }).length, PendingUpdates: my.reduce(function (n, s) { return n + s.pending; }, 0),
      ProjectsGiven: projA, ProjectsCompleted: projC, ProjectsNotCompleted: projA - projC,
      PPTsGiven: pptA, PPTsCompleted: pptC, PPTsNotCompleted: pptA - pptC,
      Reassigned: tk.filter(function (x) { return x.Reassigned === 'Yes'; }).length, Missed: of('Project', ['Missed']) + of('PPT', ['Missed']),
      PPTCompletionPct: pptA ? Math.round(pptC * 100 / pptA) : 0 };
  }).sort(function (x, y) { return y.PPTsGiven - x.PPTsGiven || y.PPTsCompleted - x.PPTsCompleted || y.StudentsTaught - x.StudentsTaught; });
  const daily = sess.map(function (s) {
    return { Date: s.Date, Batch: s.Batch, Trainer: s.TeacherName, Students: s.students, Updated: s.updated, Pending: s.pending, Status: s.Status };
  }).sort(function (x, y) { return (y.Date + y.Batch).localeCompare(x.Date + x.Batch); });
  return { ranking: ranking, daily: daily };
}

/* ======================= COMMENTS ======================= */

function addComment_(a, u) {
  const text = String(a.Text || '').trim();
  if (!text) throw new Error('Write a comment');
  if (text.length > 1000) throw new Error('Comment is too long (max 1000 letters)');
  const e = readTable_('Progress').find(function (x) { return x.EntryID === a.EntryID; });
  if (!e) throw new Error('Update not found');
  if ((u.role === 'parent' || u.role === 'student') && e.StudentID !== u.studentId) throw new Error('Not allowed');
  appendObjs_('Comments', [{ CommentID: uid_(), EntryID: e.EntryID, StudentID: e.StudentID, ByUser: u.username, ByRole: u.role,
    ByName: u.name, Text: text, Timestamp: now_() }]);
  return { ok: true };
}

/* ======================= FEES, PAYMENTS, KITS & COMPONENTS ======================= */

function saveFeePlan_(a, u) {
  const s = readTable_('Students').find(function (x) { return x.StudentID === a.StudentID; });
  if (!s) throw new Error('Student not found');
  const total = money_(a.Total), adm = money_(a.AdmissionFee);
  if (!(total > 0)) throw new Error('Enter the total fee amount');
  if (adm < 0 || adm > total) throw new Error('Admission fee must be between 0 and the total fee');
  const type = a.PlanType === 'Installment' ? 'Installment' : 'Full';
  const n = type === 'Installment' ? Math.round(num_(a.Installments, 1)) : 1;
  const gap = type === 'Installment' && Number(a.GapDays) === 15 ? 15 : '';
  const maxN = gap ? 24 : 12;
  if (n < 1 || n > maxN) throw new Error('Installments must be between 1 and ' + maxN + (gap ? ' (every 15 days, up to 12 months)' : ''));
  const o = { StudentID: s.StudentID, PlanType: type, Total: total, AdmissionFee: adm, Installments: n, Notes: a.Notes || '',
    UpdatedBy: u.username, UpdatedAt: now_(), GapDays: gap };
  const ex = readTable_('FeePlans').find(function (x) { return x.StudentID === s.StudentID; });
  if (ex) { Object.assign(ex, o); updateObj_('FeePlans', ex); } else appendObjs_('FeePlans', [o]);
  return { ok: true };
}

/** Builds the fee schedule (admission fee + installments) and applies the payments made so far, oldest first. */
function feeSchedule_(plan, s, pays, today) {
  const paidFee = pays.filter(function (p) { return p.Towards === 'Fee'; }).reduce(function (n, p) { return n + money_(p.Amount); }, 0);
  if (!plan) return { hasPlan: false, items: [], total: 0, paid: paidFee, pending: 0, overdue: 0, next: null, state: 'No fee plan' };
  const total = money_(plan.Total), adm = money_(plan.AdmissionFee), n = plan.PlanType === 'Installment' ? Math.max(1, num_(plan.Installments, 1)) : 1;
  const join = isDate_(s.JoinDate) ? s.JoinDate : '';
  const gap15 = Number(plan.GapDays) === 15;
  const items = [];
  if (adm > 0) items.push({ Label: 'Admission fee', Due: s.AdmissionDate || join, Amount: adm });
  if (plan.PlanType === 'Installment') {
    const per = Math.floor(total / n), amts = [];
    for (let i = 0; i < n; i++) amts.push(i === n - 1 ? total - per * (n - 1) : per);
    let take = adm;                                    // admission fee is deducted from the first installment(s)
    for (let i = 0; i < n && take > 0; i++) { const d = Math.min(take, amts[i]); amts[i] -= d; take -= d; }
    amts.forEach(function (amt, i) {
      if (amt > 0) items.push({ Label: 'Installment ' + (i + 1) + ' of ' + n, Due: join ? (gap15 ? addDays_(join, 15 * i) : addMonths_(join, i)) : '', Amount: amt });
    });
  } else if (total - adm > 0) items.push({ Label: 'Balance (full payment)', Due: join, Amount: total - adm });
  let rem = paidFee, overdue = 0, next = null;
  items.forEach(function (it) {
    it.Paid = Math.min(rem, it.Amount); rem -= it.Paid; it.Pending = it.Amount - it.Paid;
    if (!it.Pending) it.Status = 'Paid';
    else if (!it.Due) it.Status = 'On joining';
    else if (it.Due < today) { it.Status = 'Overdue'; overdue += it.Pending; }
    else if (it.Due <= addDays_(today, 7)) it.Status = 'Due soon';
    else it.Status = it.Paid ? 'Part paid' : 'Upcoming';
    if (it.Pending && !next) next = { Label: it.Label, Due: it.Due, Amount: it.Pending };
  });
  const pending = Math.max(0, total - paidFee);
  return { hasPlan: true, PlanType: plan.PlanType, Installments: n, GapDays: gap15 ? 15 : 30, AdmissionFee: adm, items: items, total: total, paid: paidFee,
    pending: pending, extra: Math.max(0, paidFee - total), overdue: overdue, next: next,
    state: !pending ? 'Fully paid' : overdue ? 'Overdue' : next && next.Due && next.Due <= addDays_(today, 7) ? 'Due soon' : 'On track' };
}
function purchaseList_(purchases, pays) {
  return purchases.map(function (p) {
    const paid = pays.filter(function (x) { return x.PurchaseID === p.PurchaseID; }).reduce(function (n, x) { return n + money_(x.Amount); }, 0);
    const amt = money_(p.Amount);
    const due = p.DueDate || p.Date, pend = Math.max(0, amt - paid);
    return Object.assign(clean_(p), { Amount: amt, Paid: paid, Pending: pend, Due: due, Overdue: pend > 0 && !!due && due < today_(),
      PayStatus: paid >= amt ? 'Paid' : paid > 0 ? 'Part paid' : 'Not paid' });
  });
}
function feeCtx_() {
  const c = { today: today_(), plans: {}, pays: groupBy_(readTable_('Payments'), 'StudentID'), purch: groupBy_(readTable_('Purchases'), 'StudentID'),
    names: {}, rem: {} };
  readTable_('FeePlans').forEach(function (p) { c.plans[p.StudentID] = p; });
  readTable_('Users').forEach(function (u) { c.names[u.Username] = u.Name || u.Username; });
  c.feeRem = {};
  readTable_('Reminders').forEach(function (r) {
    if (!c.rem[r.StudentID] || c.rem[r.StudentID] < r.Timestamp) c.rem[r.StudentID] = r.Timestamp;
    if (/fee|kit|pay/i.test(r.Type) && (!c.feeRem[r.StudentID] || c.feeRem[r.StudentID] < r.Timestamp)) c.feeRem[r.StudentID] = r.Timestamp;
  });
  c.courses = {}; readTable_('Courses').forEach(function (x) { c.courses[x.CourseID] = x.Name; });
  c.levels = {}; readTable_('Levels').forEach(function (l) { c.levels[l.CourseID + '|' + l.LevelNo] = l.Name; });
  return c;
}
function modeOf_(s) { return s && s.Mode === 'Online' ? 'Online' : 'Offline'; }
function feeRow_(s, c) {
  const pays = c.pays[s.StudentID] || [];
  const f = feeSchedule_(c.plans[s.StudentID], s, pays, c.today);
  const pl = purchaseList_(c.purch[s.StudentID] || [], pays);
  return { StudentID: s.StudentID, Name: s.Name, Status: s.Status, StudentMode: modeOf_(s), Course: c.courses[s.CourseID] || '', Level: c.levels[s.CourseID + '|' + s.CurrentLevel] || '',
    ParentName: s.ParentName, Phone1: s.ParentPhone1, Phone2: s.ParentPhone2, ClosedBy: s.ClosedBy, ClosedByName: c.names[s.ClosedBy] || s.ClosedBy || '',
    Source: s.Source, AdmissionDate: s.AdmissionDate, JoinDate: s.JoinDate, PlanType: f.PlanType || '', Total: f.total, Paid: f.paid,
    Pending: f.pending, Overdue: f.overdue, Next: f.next, State: f.state,
    ItemsPending: pl.filter(function (p) { return p.Type !== 'Late fee'; }).reduce(function (n, p) { return n + p.Pending; }, 0),
    ItemsNotGiven: pl.filter(function (p) { return p.Provided !== 'Yes'; }).length,
    LateFee: pl.filter(function (p) { return p.Type === 'Late fee'; }).reduce(function (n, p) { return n + p.Pending; }, 0),
    OverdueDays: f.next && f.next.Due && f.next.Due < c.today ? daysBetween_(f.next.Due, c.today) : 0,
    LastReminder: c.rem[s.StudentID] || '', LastFeeReminder: c.feeRem[s.StudentID] || '' };
}
function feeOverview_() {
  const c = feeCtx_();
  return readTable_('Students').slice().sort(byName_).map(function (s) { return feeRow_(s, c); });
}
function feeDetail_(a, u) {
  const id = u.role === 'parent' ? u.studentId : a.StudentID;
  const s = readTable_('Students').find(function (x) { return x.StudentID === id; });
  if (!s) throw new Error('Student not found');
  const c = feeCtx_(), pays = c.pays[id] || [];
  const out = {
    student: Object.assign(clean_(s), { CourseName: c.courses[s.CourseID] || '', LevelName: c.levels[s.CourseID + '|' + s.CurrentLevel] || '',
      FromName: c.levels[s.CourseID + '|' + s.FromLevel] || '', ToName: c.levels[s.CourseID + '|' + s.ToLevel] || '',
      ClosedByName: c.names[s.ClosedBy] || s.ClosedBy || '' }),
    fees: feeSchedule_(c.plans[id], s, pays, c.today),
    plan: c.plans[id] ? clean_(c.plans[id]) : null,
    payments: pays.map(function (p) { return Object.assign(clean_(p), { ReceivedByName: p.EnteredBy || c.names[p.ReceivedBy] || p.ReceivedBy }); })
      .sort(function (x, y) { return (y.Date + y.Timestamp).localeCompare(x.Date + x.Timestamp); }),
    purchases: purchaseList_(c.purch[id] || [], pays),
    today: c.today,
  };
  const ref = findStudent_(s.ReferredBy);
  out.student.ReferredByName = ref ? ref.Name + ' (' + ref.StudentID + ')' : '';
  const billNos = {}; (c.purch[id] || []).forEach(function (p) { if (p.BillNo) billNos[p.BillNo] = 1; });
  out.bills = Object.keys(billNos).sort().reverse().map(bill_);
  out.referrals = readTable_('Students').filter(function (x) { return x.ReferredBy === id; }).map(function (x) { return { StudentID: x.StudentID, Name: x.Name, AdmissionDate: x.AdmissionDate }; });
  if (u.role !== 'parent') {
    out.reminders = readTable_('Reminders').filter(function (r) { return r.StudentID === id; }).map(function (r) {
      return Object.assign(clean_(r), { SentByName: c.names[r.SentBy] || r.SentBy });
    }).sort(function (x, y) { return x.Timestamp < y.Timestamp ? 1 : -1; });
  } else {
    delete out.student.Notes;
  }
  return out;
}
function nextReceipt_() {
  let max = 0;
  readTable_('Payments').forEach(function (p) { const n = parseInt(String(p.ReceiptNo).replace(/\D/g, ''), 10); if (n > max) max = n; });
  return 'RC' + String(max + 1).padStart(5, '0');
}
function addPayment_(a, u) {
  const s = readTable_('Students').find(function (x) { return x.StudentID === a.StudentID; });
  if (!s) throw new Error('Student not found');
  const amt = money_(a.Amount);
  if (!(amt > 0)) throw new Error('Enter the amount received');
  const date = toIsoDate_(a.Date) || today_();
  if (date > today_()) throw new Error('Payment date cannot be in the future');
  const modes = list_(settings_().PaymentModes);
  const mode = a.Mode === 'Razorpay' ? 'Razorpay' : (modes.find(function (m) { return key_(m) === key_(a.Mode); }) || modes[0] || 'Cash');
  let towards = a.Towards === 'Purchase' ? 'Purchase' : 'Fee', pid = '';
  if (towards === 'Purchase') {
    const p = readTable_('Purchases').find(function (x) { return x.PurchaseID === a.PurchaseID && x.StudentID === s.StudentID; });
    if (!p) throw new Error('Kit / component not found');
    pid = p.PurchaseID;
  }
  const o = { PayID: uid_(), ReceiptNo: nextReceipt_(), StudentID: s.StudentID, Date: date, Amount: amt, Mode: mode, Towards: towards,
    PurchaseID: pid, Reference: a.Reference || '', ReceivedBy: u.username, Note: a.Note || '', Timestamp: now_(),
    BillNo: a.BillNo || '', EnteredBy: a.EnteredBy || u.name || u.username };
  appendObjs_('Payments', [o]);
  const c = feeCtx_(), pays = c.pays[s.StudentID] || [];
  const f = feeSchedule_(c.plans[s.StudentID], s, pays, c.today);
  const pl = purchaseList_(c.purch[s.StudentID] || [], pays);
  const item = pid ? pl.find(function (p) { return p.PurchaseID === pid; }) : null;
  return { payment: Object.assign(o, { StudentName: s.Name, ParentName: s.ParentName, Phone1: s.ParentPhone1, Phone2: s.ParentPhone2,
    ReceivedByName: u.name, For: item ? item.Item : (a.Note || 'Course fee'), PendingAfter: item ? item.Pending : f.pending }) };
}
function deletePayment_(a) {
  const p = readTable_('Payments').find(function (x) { return x.PayID === a.PayID; });
  if (!p) throw new Error('Payment not found');
  deleteRows_('Payments', [p]);
  return { ok: true };
}
function savePurchase_(a, u) {
  const s = readTable_('Students').find(function (x) { return x.StudentID === a.StudentID; });
  if (!s) throw new Error('Student not found');
  const item = String(a.Item || '').trim();
  if (!item) throw new Error('Write the kit / component name');
  const amt = money_(a.Amount);
  if (amt < 0) throw new Error('Amount cannot be negative');
  const rows = readTable_('Purchases');
  let p = a.PurchaseID ? rows.find(function (x) { return x.PurchaseID === a.PurchaseID; }) : null;
  const provided = a.Provided === 'Yes' || a.Provided === true ? 'Yes' : 'No';
  const o = { StudentID: s.StudentID, Type: ['Kit', 'Component', 'Product'].indexOf(a.Type) >= 0 ? a.Type : 'Kit', Item: item, Amount: amt, Provided: provided, DueDate: toIsoDate_(a.DueDate) || (p && p.DueDate) || '',
    ProvidedDate: provided === 'Yes' ? (toIsoDate_(a.ProvidedDate) || (p && p.ProvidedDate) || today_()) : '', Note: a.Note || '' };
  if (p) { Object.assign(p, o); updateObj_('Purchases', p); }
  else { p = Object.assign({ PurchaseID: uid_(), Date: today_(), AddedBy: u.username, EnteredBy: u.name || u.username }, o); appendObjs_('Purchases', [p]); }
  let payment = null;
  if (money_(a.Collect) > 0) payment = addPayment_({ StudentID: s.StudentID, Amount: a.Collect, Mode: a.Mode, Towards: 'Purchase', PurchaseID: p.PurchaseID, Note: item }, u).payment;
  return { PurchaseID: p.PurchaseID, payment: payment };
}
function setJoinDate_(a) {
  const s = readTable_('Students').find(function (x) { return x.StudentID === a.StudentID; });
  if (!s) throw new Error('Student not found');
  const d = toIsoDate_(a.Date);
  if (!d) throw new Error('Choose the joining date');
  s.JoinDate = d;
  if (!isDate_(s.LevelStartDate)) { s.LevelStartDate = d; fixHistoryStart_(s); }
  updateObj_('Students', s);
  return { ok: true };
}
/* ============ ONLINE PAYMENT LINKS (Razorpay) ============
   The server platform creates the link at Razorpay; these helpers prepare, store and settle it. */
function payLinkPrep_(a) {
  const s = readTable_('Students').find(function (x) { return x.StudentID === a.StudentID; });
  if (!s) throw new Error('Student not found');
  const c = feeCtx_(), pays = c.pays[s.StudentID] || [];
  const f = feeSchedule_(c.plans[s.StudentID], s, pays, c.today);
  let towards = a.Towards === 'Purchase' ? 'Purchase' : 'Fee', label = String(a.Label || '').trim(), pid = '';
  let amount = money_(a.Amount);
  if (towards === 'Purchase') {
    const pl = purchaseList_(c.purch[s.StudentID] || [], pays).find(function (p) { return p.PurchaseID === a.PurchaseID; });
    if (!pl) throw new Error('Kit / component not found');
    pid = pl.PurchaseID; label = label || pl.Item; if (!(amount > 0)) amount = pl.Pending;
  } else {
    if (!(amount > 0)) amount = f.next ? money_(f.next.Amount) : f.pending;
    label = label || (f.next ? f.next.Label : 'Course fee');
  }
  let late = 0;
  if (towards === 'Fee' && a.IncludeLate) late = purchaseList_(c.purch[s.StudentID] || [], pays).filter(function (p) { return p.Type === 'Late fee'; }).reduce(function (n, p) { return n + p.Pending; }, 0);
  if (late) { amount += late; label = label + ' + late fee'; }
  if (!(amount > 0)) throw new Error('Nothing pending for ' + s.Name);
  const recent = addDays_(today_(), -20);
  const existing = readTable_('PayLinks').find(function (x) { return x.StudentID === s.StudentID && x.Status === 'Created' && money_(x.Amount) === amount &&
    x.Label === label && String(x.CreatedAt).slice(0, 10) >= recent; }) || null;
  return { amount: amount, late: late, label: label, towards: towards, purchaseId: pid, existing: existing ? { LinkID: existing.LinkID, ShortURL: existing.ShortURL } : null,
    student: { StudentID: s.StudentID, Name: s.Name, ParentName: s.ParentName, Phone1: s.ParentPhone1, Phone2: s.ParentPhone2, Email: s.Email || '' },
    pending: f.pending, next: f.next, institute: settings_().InstituteName };
}
function savePayLink_(o) {
  appendObjs_('PayLinks', [Object.assign({ Status: 'Created', CreatedAt: now_(), PaidAt: '', PaymentRef: '', PayID: '' }, o)]);
  return { ok: true };
}
function recordOnlinePayment_(a) {
  const rows = readTable_('PayLinks');
  const row = rows.find(function (x) { return (a.LinkID && x.LinkID === a.LinkID) || (a.RzpID && x.RzpID === a.RzpID); });
  if (!row) return { ignored: 'unknown link' };
  if (row.Status === 'Paid') return { already: true };
  if (!readTable_('Students').some(function (x) { return x.StudentID === row.StudentID; })) { row.Status = 'Paid (student deleted)'; updateObj_('PayLinks', row); return { ignored: 'student deleted' }; }
  let amt = money_(a.Amount) > 0 ? money_(a.Amount) : money_(row.Amount);
  const who = { username: 'razorpay', name: 'Razorpay (online)' };
  let late = Math.min(money_(row.LateFee), amt);
  if (late > 0) {                                   // pay the late fees first, oldest first
    const pl = purchaseList_(readTable_('Purchases').filter(function (x) { return x.StudentID === row.StudentID; }), readTable_('Payments').filter(function (x) { return x.StudentID === row.StudentID; }))
      .filter(function (p) { return p.Type === 'Late fee' && p.Pending > 0; }).sort(function (x, y) { return String(x.Date).localeCompare(String(y.Date)); });
    pl.forEach(function (p) { const d = Math.min(p.Pending, late); if (d <= 0) return; late -= d; amt -= d;
      addPayment_({ StudentID: row.StudentID, Amount: d, Mode: 'Razorpay', Towards: 'Purchase', PurchaseID: p.PurchaseID, Reference: a.PaymentID || row.RzpID, Note: 'Late fee paid online', EnteredBy: 'Razorpay (online)' }, who); });
  }
  const pay = amt > 0 ? addPayment_({ StudentID: row.StudentID, Amount: amt, Mode: 'Razorpay', Towards: row.Towards, PurchaseID: row.PurchaseID, Reference: a.PaymentID || row.RzpID,
    Note: 'Paid online – ' + row.Label, EnteredBy: 'Razorpay (online)' }, who).payment : { PayID: '' };
  row.Status = 'Paid'; row.PaidAt = now_(); row.PaymentRef = a.PaymentID || ''; row.PayID = pay.PayID;
  updateObj_('PayLinks', row);
  return { ok: true, payment: pay };
}
function payLinks_() {
  const names = {}; readTable_('Students').forEach(function (s) { names[s.StudentID] = s.Name; });
  return readTable_('PayLinks').map(function (x) { return Object.assign({}, x, { Name: names[x.StudentID] || x.StudentID }); })
    .sort(function (a, b) { return String(b.CreatedAt).localeCompare(String(a.CreatedAt)); }).slice(0, 300);
}
function logReminder_(a, u) {
  if (!readTable_('Students').some(function (x) { return x.StudentID === a.StudentID; })) throw new Error('Student not found');
  appendObjs_('Reminders', [{ ReminderID: uid_(), StudentID: a.StudentID, Type: a.Type || 'Message', Channel: a.Channel || 'WhatsApp',
    Phone: a.Phone || '', Message: String(a.Message || '').slice(0, 1000), SentBy: u.username, Timestamp: now_() }]);
  return { ok: true };
}

/** Money received in a period: by mode, by person, by type, by day. */
function collectionReport_(a) {
  if (!isDate_(a.From) || !isDate_(a.To)) throw new Error('Choose From and To dates');
  const c = feeCtx_(), studs = {}, purch = {};
  readTable_('Students').forEach(function (s) { studs[s.StudentID] = s; });
  readTable_('Purchases').forEach(function (p) { purch[p.PurchaseID] = p; });
  const rows = readTable_('Payments').filter(function (p) { return p.Date >= a.From && p.Date <= a.To && (!a.StudentMode || modeOf_(studs[p.StudentID]) === a.StudentMode); }).map(function (p) {
    const s = studs[p.StudentID] || {}, it = purch[p.PurchaseID];
    return { Date: p.Date, ReceiptNo: p.ReceiptNo, StudentID: p.StudentID, Name: s.Name || '?', Amount: money_(p.Amount), Mode: p.Mode, StudentMode: modeOf_(s), Month: p.Date.slice(0, 7), Year: p.Date.slice(0, 4),
      Type: p.Towards === 'Purchase' ? (it ? it.Type : 'Kit') : 'Course fee', For: p.Towards === 'Purchase' ? (it ? it.Item : '') : (p.Note || 'Course fee'),
      ReceivedBy: p.EnteredBy || c.names[p.ReceivedBy] || p.ReceivedBy, Reference: p.Reference, PayID: p.PayID, BillNo: p.BillNo };
  }).sort(function (x, y) { return (y.Date + y.ReceiptNo).localeCompare(x.Date + x.ReceiptNo); });
  const sumBy = function (k) {
    const m = {}; rows.forEach(function (r) { m[r[k]] = (m[r[k]] || 0) + r.Amount; });
    return Object.keys(m).map(function (x) { return { Name: x, Amount: m[x], Count: rows.filter(function (r) { return r[k] === x; }).length }; })
      .sort(function (p, q) { return q.Amount - p.Amount; });
  };
  return { rows: rows, total: rows.reduce(function (n, r) { return n + r.Amount; }, 0), byMode: sumBy('Mode'), byPerson: sumBy('ReceivedBy'),
    byType: sumBy('Type'), byDay: sumBy('Date').sort(function (p, q) { return p.Name < q.Name ? 1 : -1; }), byStudentMode: sumBy('StudentMode'),
    byMonth: sumBy('Month').sort(function (p, q) { return p.Name < q.Name ? 1 : -1; }), byYear: sumBy('Year').sort(function (p, q) { return p.Name < q.Name ? 1 : -1; }),
    modeType: ['Offline', 'Online'].map(function (m) { const t = {}; rows.forEach(function (r) { if (r.StudentMode === m) t[r.Type] = (t[r.Type] || 0) + r.Amount; });
      return { Mode: m, Total: rows.filter(function (r) { return r.StudentMode === m; }).reduce(function (n, r) { return n + r.Amount; }, 0), Types: t }; }) };
}

/** How students joined: by source, by referring student, by the person who closed the admission, by course. */
function marketingReport_(a) {
  const c = feeCtx_();
  const all = readTable_('Students');
  const inR = function (s) { const d = s.AdmissionDate || s.JoinDate || ''; return (!a.From || d >= a.From) && (!a.To || d <= a.To); };
  const list = all.filter(inR).filter(function (s) { return !a.StudentMode || modeOf_(s) === a.StudentMode; });
  const count = function (keyFn) {
    const m = {}; list.forEach(function (s) { const k = keyFn(s) || 'Not recorded'; (m[k] = m[k] || []).push(s); }); return m;
  };
  const feeOf = function (s) { const p = c.plans[s.StudentID]; return p ? money_(p.Total) : 0; };
  const paidOf = function (s) { return (c.pays[s.StudentID] || []).reduce(function (n, p) { return n + money_(p.Amount); }, 0); };
  const src = count(function (s) { return s.Source; });
  const bySource = Object.keys(src).map(function (k) { return { Source: k, Students: src[k].length, Active: src[k].filter(function (s) { return s.Status === 'Active'; }).length,
    FeeValue: src[k].reduce(function (n, s) { return n + feeOf(s); }, 0) }; }).sort(function (x, y) { return y.Students - x.Students; });
  const byName = {}; all.forEach(function (s) { byName[s.StudentID] = s; });
  const refs = {}; list.forEach(function (s) { if (s.ReferredBy) (refs[s.ReferredBy] = refs[s.ReferredBy] || []).push(s); });
  const referrals = Object.keys(refs).map(function (k) { const r = byName[k] || {}; return { StudentID: k, Name: r.Name || k, Count: refs[k].length,
    Referred: refs[k].map(function (s) { return s.Name + ' (' + s.StudentID + ')'; }) }; }).sort(function (x, y) { return y.Count - x.Count; });
  const cl = count(function (s) { return s.ClosedBy; });
  const byCloser = Object.keys(cl).map(function (k) { return { Person: c.names[k] || k, Admissions: cl[k].length,
    FeeValue: cl[k].reduce(function (n, s) { return n + feeOf(s); }, 0), Collected: cl[k].reduce(function (n, s) { return n + paidOf(s); }, 0),
    Discontinued: cl[k].filter(function (s) { return s.Status === 'Discontinued'; }).length }; }).sort(function (x, y) { return y.Admissions - x.Admissions; });
  const co = count(function (s) { return c.courses[s.CourseID]; });
  const byCourse = Object.keys(co).map(function (k) { return { Course: k, Students: co[k].length }; });
  const months = count(function (s) { return String(s.AdmissionDate || s.JoinDate || '').slice(0, 7); });
  const byMonth = Object.keys(months).sort().map(function (k) { return { Month: k, Admissions: months[k].length }; });
  const yrs = count(function (s) { return String(s.AdmissionDate || s.JoinDate || '').slice(0, 4); });
  const byYear = Object.keys(yrs).sort().map(function (k) { return { Year: k, Admissions: yrs[k].length }; });
  const byMode = ['Offline', 'Online'].map(function (m) {
    const l = list.filter(function (s) { return modeOf_(s) === m; });
    return { Mode: m, Students: l.length, Active: l.filter(function (s) { return s.Status === 'Active'; }).length,
      Discontinued: l.filter(function (s) { return s.Status === 'Discontinued'; }).length, Completed: l.filter(function (s) { return s.Status === 'Completed'; }).length,
      FeeValue: l.reduce(function (n, s) { return n + feeOf(s); }, 0), Collected: l.reduce(function (n, s) { return n + paidOf(s); }, 0) };
  });
  return { total: list.length, allStudents: all.length, bySource: bySource, referrals: referrals, byCloser: byCloser, byCourse: byCourse, byMonth: byMonth, byYear: byYear, byMode: byMode,
    discontinued: list.filter(function (s) { return s.Status === 'Discontinued'; }).length };
}


/* ======================= PROTECTED STUDY MATERIALS ======================= */

/** Removes the direct links of study materials, so only the admin can open / download the original files. */
function hideLinks_(courses) {
  return courses.map(function (c) {
    return Object.assign({}, c, { levels: c.levels.map(function (l) {
      return Object.assign({}, l, { days: l.days.map(function (d) {
        const x = Object.assign({}, d); x.HasMaterial = !!d.MaterialURL; delete x.MaterialURL; return x;
      }) });
    }) });
  });
}
/** Makes all uploaded study materials private (only the owner can open the Drive link). Runs inside setup. */
function lockMaterials_() {
  readTable_('Curriculum').forEach(function (m) {
    const id = fileId_(m.MaterialURL);
    if (!id) return;
    try { DriveApp.getFileById(id).setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE); } catch (e) { /* not our file */ }
  });
}
/** Sends one study material to the secure in-app viewer (never a download link). PDF, images and Google Slides/Docs only. */
function getMaterial_(a, u) {
  const m = readTable_('Curriculum').find(function (x) { return x.LevelID === a.LevelID && Number(x.Day) === Number(a.Day); });
  if (!m || !m.MaterialURL) throw new Error('No material uploaded for this day');
  const lv = readTable_('Levels').find(function (l) { return l.LevelID === m.LevelID; }) || {};
  if (u.role === 'teacher') {
    const me = readTable_('Users').find(function (x) { return x.Username === u.username; }) || {};
    const allowed = list_(me.Courses);
    if (allowed.length && allowed.indexOf(lv.CourseID) < 0) throw new Error('You do not have access to this course');
  }
  if (u.role === 'onlinetrainer') {
    const mineC = readTable_('OnlineBatches').filter(function (b) { return b.Trainer === u.username; }).map(function (b) { return b.CourseID; });
    if (mineC.indexOf(lv.CourseID) < 0) throw new Error('You do not have access to this course');
  }
  if (u.role === 'parent' || u.role === 'student') {
    const s = readTable_('Students').find(function (x) { return x.StudentID === u.studentId; }) || {};
    if (s.CourseID !== lv.CourseID || Number(lv.LevelNo) > Number(s.CurrentLevel)) throw new Error('This material is not part of your current course');
    if (s.Mode === 'Online' && String(lv.LevelNo) === String(s.CurrentLevel) && settings_().OnlineLockSlides !== 'No') {
      const c = ctx_();
      if (Number(m.Day) > testState_(s.StudentID, lv, c).unlockedUpTo) throw new Error('🔒 This day is locked. Pass the test of the previous day first.');
    }
  }
  const id = fileId_(m.MaterialURL);
  const no = function (why) { return { unsupported: true, reason: why, title: m.Topic }; };
  if (!id) return no('This material is a web link, which cannot be shown safely. Admin: upload it as a PDF.');
  let f;
  try { f = DriveApp.getFileById(id); } catch (e) { return no('The file could not be opened. Admin: upload it again.'); }
  const mime = f.getMimeType();
  let blob;
  if (mime === 'application/pdf' || /^image\//.test(mime)) blob = f.getBlob();
  else if (/google-apps\.(presentation|document)/.test(mime)) blob = f.getAs('application/pdf');
  else return no('PowerPoint files cannot be shown safely inside the app. Admin: upload the PDF version (PowerPoint: File > Save as > PDF) or a Google Slides link.');
  const bytes = blob.getBytes();
  if (bytes.length > 30 * 1024 * 1024) return no('This file is too big to show (over 30 MB). Admin: upload a smaller PDF.');
  return { mime: blob.getContentType(), data: Utilities.base64Encode(bytes), title: m.Topic };
}

/* ======================= BILLING (kits, components, products) ======================= */

function saveProduct_(a) {
  const name = String(a.Name || '').trim();
  if (!name) throw new Error('Product name is required');
  const price = money_(a.Price);
  if (price < 0) throw new Error('Price cannot be negative');
  const rows = readTable_('Products');
  const o = { Name: name, Type: ['Kit', 'Component', 'Product'].indexOf(a.Type) >= 0 ? a.Type : 'Product', Price: price,
    CourseID: a.CourseID || '', Active: a.Active === 'No' ? 'No' : 'Yes', Notes: a.Notes || '' };
  if (a.ProductID) {
    const p = rows.find(function (x) { return x.ProductID === a.ProductID; });
    if (!p) throw new Error('Product not found');
    Object.assign(p, o); updateObj_('Products', p);
  } else appendObjs_('Products', [Object.assign({ ProductID: nextId_('P', rows.map(function (r) { return r.ProductID; })) }, o)]);
  return readTable_('Products').map(clean_);
}
function nextBill_() {
  let max = 0;
  readTable_('Purchases').forEach(function (p) { const n = parseInt(String(p.BillNo).replace(/\D/g, ''), 10); if (n > max) max = n; });
  return 'BL' + String(max + 1).padStart(5, '0');
}
function enteredBy_(a, u) {
  const who = String(a.EnteredBy || '').trim();
  if (u.role === 'billing' && !who) throw new Error('Choose who is making this entry (or choose Other and type the name)');
  return who || u.name || u.username;
}
/** One bill for one student, with one or more kits / components / products. */
function createBill_(a, u) {
  const s = readTable_('Students').find(function (x) { return x.StudentID === a.StudentID; });
  if (!s) throw new Error('Choose the student');
  const items = (a.Items || []).filter(function (it) { return it && (it.ProductID || String(it.Item || '').trim()); });
  if (!items.length) throw new Error('Add at least one item');
  if (items.length > 25) throw new Error('Too many items in one bill');
  const who = enteredBy_(a, u), billNo = nextBill_(), today = today_();
  const products = readTable_('Products');
  const modes = list_(settings_().PaymentModes);
  const mode = modes.find(function (m) { return key_(m) === key_(a.Mode); }) || modes[0] || 'Cash';
  const rows = [], pays = [];
  let rc = parseInt(nextReceipt_().replace(/\D/g, ''), 10);
  items.forEach(function (it) {
    const p = it.ProductID ? products.find(function (x) { return x.ProductID === it.ProductID; }) : null;
    const name = p ? p.Name : String(it.Item).trim();
    const type = p ? p.Type : (['Kit', 'Component', 'Product'].indexOf(it.Type) >= 0 ? it.Type : 'Product');
    const qty = Math.max(1, Math.round(num_(it.Qty, 1)));
    const price = it.Price !== undefined && it.Price !== '' ? money_(it.Price) : money_(p && p.Price);
    const amount = it.Amount !== undefined && it.Amount !== '' ? money_(it.Amount) : price * qty;
    if (amount < 0) throw new Error('Amount cannot be negative');
    const got = Math.min(amount, Math.max(0, money_(it.Collected)));
    const given = it.Provided === 'Yes' || it.Provided === true ? 'Yes' : 'No';
    const due = toIsoDate_(it.DueDate) || (got < amount ? addDays_(today, 7) : '');
    const pid = uid_();
    rows.push({ PurchaseID: pid, StudentID: s.StudentID, Type: type, Item: name + (qty > 1 ? ' × ' + qty : ''), Amount: amount, Provided: given,
      ProvidedDate: given === 'Yes' ? today : '', Date: today, AddedBy: u.username, Note: it.Note || '', ProductID: p ? p.ProductID : '',
      Qty: qty, DueDate: due, BillNo: billNo, EnteredBy: who });
    if (got > 0) pays.push({ PayID: uid_(), ReceiptNo: 'RC' + String(rc++).padStart(5, '0'), StudentID: s.StudentID, Date: today, Amount: got, Mode: mode,
      Towards: 'Purchase', PurchaseID: pid, Reference: a.Reference || '', ReceivedBy: u.username, Note: name, Timestamp: now_(), BillNo: billNo, EnteredBy: who });
  });
  appendObjs_('Purchases', rows);
  appendObjs_('Payments', pays);
  return bill_(billNo);
}
function bill_(billNo) {
  const items = readTable_('Purchases').filter(function (p) { return p.BillNo === billNo; });
  if (!items.length) throw new Error('Bill not found');
  const s = readTable_('Students').find(function (x) { return x.StudentID === items[0].StudentID; }) || {};
  const pays = readTable_('Payments').filter(function (p) { return p.StudentID === s.StudentID; });
  const list = purchaseList_(items, pays);
  const billPays = pays.filter(function (p) { return p.BillNo === billNo; });
  return { BillNo: billNo, Date: items[0].Date, EnteredBy: items[0].EnteredBy, StudentID: s.StudentID, StudentName: s.Name, ParentName: s.ParentName,
    Phone1: s.ParentPhone1, Phone2: s.ParentPhone2, Items: list,
    Total: list.reduce(function (n, x) { return n + x.Amount; }, 0), Paid: list.reduce(function (n, x) { return n + x.Paid; }, 0),
    Pending: list.reduce(function (n, x) { return n + x.Pending; }, 0), Mode: billPays.length ? billPays[0].Mode : '',
    Reference: billPays.length ? billPays[0].Reference : '' };
}
/** For the billing screen: the student's kits / components / products and their status (no tuition fee details). */
function studentItems_(a) {
  const s = readTable_('Students').find(function (x) { return x.StudentID === a.StudentID; });
  if (!s) throw new Error('Student not found');
  const pays = readTable_('Payments').filter(function (p) { return p.StudentID === s.StudentID; });
  const c = feeCtx_();
  return { StudentID: s.StudentID, Name: s.Name, ParentName: s.ParentName, Phone1: s.ParentPhone1, Phone2: s.ParentPhone2, Status: s.Status,
    Course: c.courses[s.CourseID] || '', Level: c.levels[s.CourseID + '|' + s.CurrentLevel] || '',
    items: purchaseList_(readTable_('Purchases').filter(function (p) { return p.StudentID === s.StudentID; }), pays)
      .sort(function (x, y) { return x.Date < y.Date ? 1 : -1; }) };
}
function collectItem_(a, u) {
  const p = readTable_('Purchases').find(function (x) { return x.PurchaseID === a.PurchaseID; });
  if (!p) throw new Error('Item not found');
  const r = addPayment_({ StudentID: p.StudentID, Amount: a.Amount, Mode: a.Mode, Towards: 'Purchase', PurchaseID: p.PurchaseID, Note: p.Item,
    Reference: a.Reference, BillNo: p.BillNo, EnteredBy: enteredBy_(a, u) }, u);
  return r;
}
function giveItem_(a, u) {
  const p = readTable_('Purchases').find(function (x) { return x.PurchaseID === a.PurchaseID; });
  if (!p) throw new Error('Item not found');
  p.Provided = 'Yes'; p.ProvidedDate = today_();
  if (a.EnteredBy) p.Note = (p.Note ? p.Note + ' | ' : '') + 'Given by ' + enteredBy_(a, u);
  updateObj_('Purchases', p);
  return { ok: true };
}
function bills_(a) {
  const from = isDate_(a.From) ? a.From : addDays_(today_(), -7), to = isDate_(a.To) ? a.To : today_();
  const nos = {};
  readTable_('Purchases').forEach(function (p) { if (p.BillNo && p.Date >= from && p.Date <= to && (!a.StudentID || p.StudentID === a.StudentID)) nos[p.BillNo] = 1; });
  return Object.keys(nos).sort().reverse().slice(0, 500).map(bill_);
}
/** Admin overview: collected / pending / overdue for tuition fee, kits, components and products. */
function billingSummary_(a) {
  const from = isDate_(a.From) ? a.From : today_().slice(0, 8) + '01', to = isDate_(a.To) ? a.To : today_();
  const c = feeCtx_(), today = c.today, studs = {};
  readTable_('Students').forEach(function (s) { studs[s.StudentID] = s; });
  const allPays = readTable_('Payments'), purch = readTable_('Purchases'), pt = {};
  purch.forEach(function (p) { pt[p.PurchaseID] = p; });
  const items = [];
  Object.keys(c.purch).forEach(function (sid) {
    const s = studs[sid] || {};
    purchaseList_(c.purch[sid], c.pays[sid] || []).forEach(function (p) {
      items.push(Object.assign(p, { StudentName: s.Name || sid, StudentStatus: s.Status || '', StudentMode: modeOf_(s), ParentName: s.ParentName || '', Phone1: s.ParentPhone1 || '', Phone2: s.ParentPhone2 || '' }));
    });
  });
  const tuition = readTable_('Students').map(function (s) { return feeRow_(s, c); }).filter(function (r) { return r.Pending > 0; });
  const payments = allPays.filter(function (p) { return p.Date >= from && p.Date <= to; }).map(function (p) {
    const it = pt[p.PurchaseID], s = studs[p.StudentID] || {};
    return { Date: p.Date, ReceiptNo: p.ReceiptNo, BillNo: p.BillNo, StudentID: p.StudentID, StudentName: s.Name || p.StudentID, Amount: money_(p.Amount), Mode: p.Mode,
      StudentMode: modeOf_(s), Category: p.Towards === 'Purchase' ? (it ? it.Type : 'Kit') : 'Tuition fee', For: p.Towards === 'Purchase' ? (it ? it.Item : '') : (p.Note || 'Course fee'),
      EnteredBy: p.EnteredBy || c.names[p.ReceivedBy] || p.ReceivedBy };
  });
  const makeCards = function (mode) {
    const ok = function (x) { return !mode || x.StudentMode === mode; };
    const cards = {}, tu = tuition.filter(ok), pay = payments.filter(ok);
    ['Tuition fee', 'Kit', 'Component', 'Product'].forEach(function (k) {
      const its = items.filter(function (i) { return i.Type === k && ok(i); });
      cards[k] = {
        collected: pay.filter(function (p) { return p.Category === k; }).reduce(function (n, p) { return n + p.Amount; }, 0),
        pending: k === 'Tuition fee' ? tu.reduce(function (n, r) { return n + r.Pending; }, 0) : its.reduce(function (n, i) { return n + i.Pending; }, 0),
        overdue: k === 'Tuition fee' ? tu.reduce(function (n, r) { return n + r.Overdue; }, 0) : its.filter(function (i) { return i.Overdue; }).reduce(function (n, i) { return n + i.Pending; }, 0),
        notIssued: k === 'Tuition fee' ? 0 : its.filter(function (i) { return i.Provided !== 'Yes'; }).length,
      };
    });
    cards.Total = { collected: pay.reduce(function (n, p) { return n + p.Amount; }, 0) };
    return cards;
  };
  return { from: from, to: to, cards: makeCards(''), cardsByMode: { Offline: makeCards('Offline'), Online: makeCards('Online') }, items: items, tuition: tuition, payments: payments };
}


/* ======================= MODULES & MODULE MARKS ======================= */

/** Adds day ranges to modules: module 1 = days 1..n, module 2 = the next days, and so on. */
function moduleRanges_(mods) {
  let d = 1;
  return mods.slice().sort(function (a, b) { return Number(a.ModuleNo) - Number(b.ModuleNo); }).map(function (m) {
    const n = Math.max(1, num_(m.Days, 1)), o = Object.assign(clean_(m), { FromDay: d, ToDay: d + n - 1 });
    d += n; return o;
  });
}
function saveModules_(a) {
  const lv = readTable_('Levels').find(function (l) { return l.LevelID === a.LevelID; });
  if (!lv) throw new Error('Level not found');
  const list = (a.Modules || []).filter(function (m) { return String(m.Name || '').trim(); });
  list.forEach(function (m) { if (!(Number(m.Days) >= 1 && Number(m.Days) <= 60)) throw new Error('Each module needs 1 to 60 days'); });
  const old = readTable_('Modules').filter(function (m) { return m.LevelID === lv.LevelID; });
  const keep = {}; list.forEach(function (m) { if (m.ModuleID) keep[m.ModuleID] = 1; });
  const marks = readTable_('Marks');
  old.forEach(function (m) {
    if (!keep[m.ModuleID] && marks.some(function (x) { return x.ModuleID === m.ModuleID; })) throw new Error('Module "' + m.Name + '" already has marks, so it cannot be removed. You can rename it.');
  });
  deleteRows_('Modules', old);
  appendObjs_('Modules', list.map(function (m, i) {
    return { ModuleID: m.ModuleID || (lv.LevelID + '-M' + uid_().slice(0, 4)), LevelID: lv.LevelID, ModuleNo: i + 1, Name: String(m.Name).trim(), Days: Number(m.Days) };
  }));
  return { courses: coursesFull_() };
}
/** Students to give marks to for one module (offline: everyone in that level; online tutor: own batches). */
function marksSheet_(a, u) {
  const mod = readTable_('Modules').find(function (m) { return m.ModuleID === a.ModuleID; });
  if (!mod) throw new Error('Module not found');
  const lv = readTable_('Levels').find(function (l) { return l.LevelID === mod.LevelID; }) || {};
  const mineB = u.role === 'onlinetrainer' ? myBatchIds_(u) : null;
  const marks = {}; readTable_('Marks').forEach(function (m) { if (m.ModuleID === mod.ModuleID) marks[m.StudentID] = m; });
  const batches = {}; readTable_('OnlineBatches').forEach(function (b) { batches[b.BatchID] = b.Name; });
  return readTable_('Students').filter(function (s) {
    if (s.Status !== 'Active' && !marks[s.StudentID]) return false;
    if (s.CourseID !== lv.CourseID || String(s.CurrentLevel) !== String(lv.LevelNo)) return !!marks[s.StudentID];
    if (mineB) return s.Mode === 'Online' && mineB.indexOf(s.OnlineBatch) >= 0;
    if (a.Mode) return (s.Mode || 'Offline') === a.Mode && (!a.BatchID || s.OnlineBatch === a.BatchID);
    return true;
  }).sort(byName_).map(function (s) {
    const m = marks[s.StudentID] || {};
    return { StudentID: s.StudentID, Name: s.Name, Mode: s.Mode || 'Offline', Batch: batches[s.OnlineBatch] || '', Marks: m.Marks === undefined ? '' : m.Marks, Remarks: m.Remarks || '' };
  });
}
function saveMarks_(a, u) {
  const mod = readTable_('Modules').find(function (m) { return m.ModuleID === a.ModuleID; });
  if (!mod) throw new Error('Module not found');
  const rows = readTable_('Marks'), add = [];
  let n = 0;
  (a.Marks || []).forEach(function (x) {
    if (x.Marks === '' || x.Marks === null || x.Marks === undefined) return;
    const v = Number(x.Marks);
    if (isNaN(v) || v < 0 || v > 10) throw new Error('Marks must be between 0 and 10 (' + x.StudentID + ')');
    const ex = rows.find(function (r) { return r.ModuleID === mod.ModuleID && r.StudentID === x.StudentID; });
    if (ex) { ex.Marks = v; ex.Remarks = x.Remarks || ''; ex.By = u.username; ex.Date = today_(); updateObj_('Marks', ex); }
    else add.push({ MarkID: uid_(), StudentID: x.StudentID, ModuleID: mod.ModuleID, Marks: v, Remarks: x.Remarks || '', By: u.username, Date: today_() });
    n++;
  });
  appendObjs_('Marks', add);
  return { saved: n };
}

/* ======================= ONLINE DAILY TESTS (MCQ) ======================= */

function normAns_(v) { const k = String(v || '').trim().toUpperCase().replace(/^OPTION\s*/, ''); return ['A', 'B', 'C', 'D'].indexOf(k.charAt(0)) >= 0 ? k.charAt(0) : ''; }
function questions_(a) {
  return readTable_('Questions').filter(function (q) { return q.LevelID === a.LevelID; }).map(clean_)
    .sort(function (x, y) { return Number(x.Day) - Number(y.Day) || Number(x.No) - Number(y.No); });
}
/** Replaces the questions of one day. Each question: Question, A, B, C, D, Answer (A/B/C/D). */
function saveQuestions_(a) {
  if (!readTable_('Levels').some(function (l) { return l.LevelID === a.LevelID; })) throw new Error('Level not found');
  const day = Number(a.Day);
  if (!day) throw new Error('Choose the day');
  const list = (a.Questions || []).filter(function (q) { return String(q.Question || '').trim(); }).map(function (q, i) {
    const ans = normAns_(q.Answer);
    if (!ans) throw new Error('Question ' + (i + 1) + ': the answer must be A, B, C or D');
    ['A', 'B'].forEach(function (k) { if (!String(q[k] || '').trim()) throw new Error('Question ' + (i + 1) + ': options A and B are required'); });
    if (!String(q[ans] || '').trim()) throw new Error('Question ' + (i + 1) + ': the correct option ' + ans + ' is empty');
    return { QID: uid_(), LevelID: a.LevelID, Day: day, No: i + 1, Question: String(q.Question).trim(), A: q.A || '', B: q.B || '', C: q.C || '', D: q.D || '', Answer: ans };
  });
  deleteRows_('Questions', readTable_('Questions').filter(function (q) { return q.LevelID === a.LevelID && Number(q.Day) === day; }));
  appendObjs_('Questions', list);
  return { count: list.length, courses: coursesFull_() };
}
/** Paste many: each line "Day | Question | A | B | C | D | Answer" (tab or |). Replaces the questions of the days pasted. */
function importQuestions_(a) {
  const byDay = {};
  String(a.text || '').split(/\r?\n/).forEach(function (line) {
    const p = line.split(/\t|\|/).map(function (x) { return x.trim(); });
    const d = Number(String(p[0]).replace(/^day\s*/i, ''));
    if (!d || p.length < 4) return;
    (byDay[d] = byDay[d] || []).push({ Question: p[1], A: p[2], B: p[3], C: p[4] || '', D: p[5] || '', Answer: p[6] || p[p.length - 1] });
  });
  const days = Object.keys(byDay);
  if (!days.length) throw new Error('No questions found. Each line: Day | Question | A | B | C | D | Answer');
  let n = 0;
  days.forEach(function (d) { n += saveQuestions_({ LevelID: a.LevelID, Day: d, Questions: byDay[d] }).count; });
  return { count: n, days: days.length, courses: coursesFull_() };
}
/** Which days an online student has unlocked: day 1 is open; each next day opens after passing the test of the day before. */
function testState_(id, lv, c) {
  const days = (c.curBy[lv.LevelID] || []).map(function (d) { return Number(d.Day); }).sort(function (a, b) { return a - b; });
  const best = {}, passed = {}, tries = {};
  (c.attemptsBy[id] || []).filter(function (x) { return x.LevelID === lv.LevelID; }).forEach(function (x) {
    const d = Number(x.Day), pct = Number(x.Score) / Math.max(1, Number(x.Total));
    tries[d] = (tries[d] || 0) + 1;
    if (best[d] === undefined || pct > best[d]) best[d] = pct;
    if (x.Passed === 'Yes') passed[d] = 1;
  });
  let unlocked = days.length ? days[0] : 1;
  for (let i = 0; i < days.length; i++) {
    unlocked = days[i];
    if (!(c.qCount[lv.LevelID + '|' + days[i]] > 0) || passed[days[i]]) continue;
    break;
  }
  const bv = Object.keys(best).map(function (k) { return best[k]; });
  return { unlockedUpTo: unlocked, passed: Object.keys(passed).length, passedDays: passed, best: best, tries: tries,
    daysWithTests: days.filter(function (d) { return c.qCount[lv.LevelID + '|' + d] > 0; }).length,
    testPct: bv.length ? Math.round(bv.reduce(function (n, x) { return n + x; }, 0) * 100 / bv.length) : null };
}
function onlineStudent_(u) {
  const s = readTable_('Students').find(function (x) { return x.StudentID === u.studentId; });
  if (!s) throw new Error('Student not found');
  return s;
}
function getTest_(a, u) {
  const s = onlineStudent_(u), c = ctx_();
  const lv = c.levelMap[s.CourseID + '|' + s.CurrentLevel] || {};
  if (a.LevelID !== lv.LevelID) throw new Error('Tests are only for your current level');
  const ts = testState_(s.StudentID, lv, c);
  if (Number(a.Day) > ts.unlockedUpTo) throw new Error('🔒 This day is locked. Pass the previous test first.');
  const qs = readTable_('Questions').filter(function (q) { return q.LevelID === lv.LevelID && Number(q.Day) === Number(a.Day); });
  if (!qs.length) throw new Error('No test for this day yet');
  const n = Math.min(qs.length, num_(settings_().TestQuestions, 5));
  const pick = qs.slice().sort(function () { return Math.random() - 0.5; }).slice(0, n);
  return { LevelID: lv.LevelID, Day: Number(a.Day), need: needToPass_(n), questions: pick.map(function (q) {
    return { QID: q.QID, Question: q.Question, options: ['A', 'B', 'C', 'D'].filter(function (k) { return String(q[k]).trim(); }).map(function (k) { return { key: k, text: q[k] }; }) };
  }) };
}
function needToPass_(n) { const st = settings_(); return Math.min(n, Math.ceil(n * num_(st.TestPassMark, 4) / Math.max(1, num_(st.TestQuestions, 5)))); }
function submitTest_(a, u) {
  const s = onlineStudent_(u), c = ctx_();
  const lv = c.levelMap[s.CourseID + '|' + s.CurrentLevel] || {};
  if (a.LevelID !== lv.LevelID) throw new Error('Tests are only for your current level');
  if (Number(a.Day) > testState_(s.StudentID, lv, c).unlockedUpTo) throw new Error('This day is locked');
  const qs = {}; readTable_('Questions').forEach(function (q) { if (q.LevelID === lv.LevelID && Number(q.Day) === Number(a.Day)) qs[q.QID] = q; });
  const ids = Object.keys(a.Answers || {}).filter(function (k) { return qs[k]; });
  if (!ids.length) throw new Error('Answer the questions first');
  const result = ids.map(function (k) { return { QID: k, ok: normAns_(a.Answers[k]) === qs[k].Answer }; });
  const score = result.filter(function (r) { return r.ok; }).length, need = needToPass_(ids.length), passed = score >= need;
  appendObjs_('Attempts', [{ AttemptID: uid_(), StudentID: s.StudentID, LevelID: lv.LevelID, Day: Number(a.Day), Score: score, Total: ids.length,
    Passed: passed ? 'Yes' : 'No', Timestamp: now_() }]);
  CACHE_ = {};
  const ts = testState_(s.StudentID, lv, ctx_());
  return { score: score, total: ids.length, need: need, passed: passed, unlockedUpTo: ts.unlockedUpTo,
    review: result.map(function (r) { return { QID: r.QID, ok: r.ok, answer: passed ? qs[r.QID].Answer : '' }; }) };
}

/* ======================= ONLINE BATCHES, CLASSES & RECORDINGS ======================= */

function myBatchIds_(u) { return readTable_('OnlineBatches').filter(function (b) { return b.Trainer === u.username; }).map(function (b) { return b.BatchID; }); }
function checkBatchSeat_(batchId, s) {
  const b = readTable_('OnlineBatches').find(function (x) { return x.BatchID === batchId; });
  if (!b) throw new Error('Online batch not found');
  if (b.Active === 'No') throw new Error('Online batch "' + b.Name + '" is closed');
  if (s.CourseID && b.CourseID !== s.CourseID) throw new Error('Online batch "' + b.Name + '" is for a different course');
  const cap = num_(b.Capacity, num_(settings_().BatchCapacity, 10));
  const n = readTable_('Students').filter(function (x) { return x.OnlineBatch === batchId && x.Status === 'Active' && x.StudentID !== s.StudentID; }).length;
  if (n >= cap) throw new Error('Online batch "' + b.Name + '" is full (' + cap + ' students). Choose another batch or raise its capacity.');
}
function onlineBatches_(a, u) {
  const c = ctx_();
  return readTable_('OnlineBatches').filter(function (b) { return u.role !== 'onlinetrainer' || b.Trainer === u.username; }).map(function (b) {
    const studs = c.students.filter(function (s) { return s.OnlineBatch === b.BatchID && s.Status === 'Active'; }).sort(byName_);
    const cls = (c.oclsBy[b.BatchID] || []).slice().sort(function (x, y) { return x.Date < y.Date ? 1 : -1; });
    const lv = c.levelMap[b.CourseID + '|' + b.LevelNo] || {};
    return Object.assign(clean_(b), { TrainerName: c.names[b.Trainer] || b.Trainer, Course: (c.courseMap[b.CourseID] || {}).Name || '', LevelName: lv.Name || '',
      LevelID: lv.LevelID || '', Capacity: num_(b.Capacity, num_(c.st.BatchCapacity, 10)),
      students: studs.map(function (s) { return { StudentID: s.StudentID, Name: s.Name, Phone1: s.ParentPhone1, ParentName: s.ParentName, LevelNo: s.CurrentLevel }; }),
      lastClass: cls[0] ? clean_(cls[0]) : null, classes: cls.length,
      nextDay: cls.reduce(function (m, x) { return Math.max(m, num_(x.Day, 0)); }, 0) + 1 });
  });
}
function saveOnlineBatch_(a) {
  const name = String(a.Name || '').trim();
  if (!name) throw new Error('Batch name is required');
  if (!findCourse_(a.CourseID)) throw new Error('Choose the course');
  const t = readTable_('Users').find(function (x) { return x.Username === a.Trainer && x.Role === 'onlinetrainer'; });
  if (!t) throw new Error('Choose the online tutor (create one under Logins first)');
  const link = String(a.MeetLink || '').trim();
  if (link && !/^https:\/\//.test(link)) throw new Error('The class link must start with https:// (Zoom or Google Meet link)');
  const rows = readTable_('OnlineBatches');
  const o = { Name: name, CourseID: a.CourseID, LevelNo: a.LevelNo || 1, Trainer: a.Trainer, Schedule: a.Schedule || '', MeetLink: link,
    Capacity: num_(a.Capacity, num_(settings_().BatchCapacity, 10)), Active: a.Active === 'No' ? 'No' : 'Yes' };
  if (a.BatchID) { const b = rows.find(function (x) { return x.BatchID === a.BatchID; }); if (!b) throw new Error('Batch not found'); Object.assign(b, o); updateObj_('OnlineBatches', b); return { BatchID: b.BatchID }; }
  const id = nextId_('OB', rows.map(function (r) { return r.BatchID; }));
  appendObjs_('OnlineBatches', [Object.assign({ BatchID: id }, o)]);
  return { BatchID: id };
}
/** Put a student in an online batch (or move them to another one). Empty BatchID = remove from batch. */
function assignOnline_(a) {
  const s = readTable_('Students').find(function (x) { return x.StudentID === a.StudentID; });
  if (!s) throw new Error('Student not found');
  if (a.BatchID) { checkBatchSeat_(a.BatchID, s); s.Mode = 'Online'; }
  s.OnlineBatch = a.BatchID || '';
  updateObj_('Students', s);
  return { ok: true };
}
function startOnlineClass_(a, u) {
  const b = readTable_('OnlineBatches').find(function (x) { return x.BatchID === a.BatchID; });
  if (!b) throw new Error('Batch not found');
  if (u.role === 'onlinetrainer' && b.Trainer !== u.username) throw new Error('This is not your batch');
  const date = toIsoDate_(a.Date) || today_();
  if (date > today_()) throw new Error('Cannot start a class for a future date');
  const rows = readTable_('OnlineClasses');
  let cl = rows.find(function (x) { return x.BatchID === b.BatchID && x.Date === date; });
  if (!cl) {
    const lv = levelRow_(b.CourseID, b.LevelNo) || {};
    const cur = readTable_('Curriculum').find(function (m) { return m.LevelID === lv.LevelID && Number(m.Day) === Number(a.Day); });
    cl = { ClassID: 'OC-' + date.replace(/-/g, '') + '-' + uid_().slice(0, 5), BatchID: b.BatchID, Date: date, Day: a.Day || '', Topic: a.Topic || (cur ? cur.Topic : ''),
      Trainer: b.Trainer, Status: 'Live', CreatedAt: now_() };
    appendObjs_('OnlineClasses', [cl]);
  }
  return { ClassID: cl.ClassID, MeetLink: b.MeetLink };
}
/** After (or during) the class: who joined, and the recording link / file. */
function saveOnlineClass_(a, u) {
  const cl = readTable_('OnlineClasses').find(function (x) { return x.ClassID === a.ClassID; });
  if (!cl) throw new Error('Class not found');
  if (u.role === 'onlinetrainer' && cl.Trainer !== u.username) throw new Error('This is not your class');
  const b = readTable_('OnlineBatches').find(function (x) { return x.BatchID === cl.BatchID; }) || {};
  if (a.Joined) {
    const att = readTable_('OnlineAttendance'), add = [];
    Object.keys(a.Joined).forEach(function (sid) {
      const v = a.Joined[sid] ? 'Yes' : 'No';
      const ex = att.find(function (x) { return x.ClassID === cl.ClassID && x.StudentID === sid; });
      if (ex) { if (ex.Joined !== v) { ex.Joined = v; ex.Timestamp = now_(); updateObj_('OnlineAttendance', ex); } }
      else add.push({ ClassID: cl.ClassID, StudentID: sid, Date: cl.Date, Joined: v, Timestamp: now_() });
    });
    appendObjs_('OnlineAttendance', add);
    // first class joined = joining date
    const studs = readTable_('Students');
    Object.keys(a.Joined).forEach(function (sid) {
      const s = studs.find(function (x) { return x.StudentID === sid; });
      if (s && a.Joined[sid] && (!isDate_(s.JoinDate) || s.JoinDate > cl.Date)) { s.JoinDate = cl.Date; if (!isDate_(s.LevelStartDate)) { s.LevelStartDate = cl.Date; fixHistoryStart_(s); } updateObj_('Students', s); }
    });
  }
  if (a.Day !== undefined) cl.Day = a.Day;
  if (a.Topic !== undefined) cl.Topic = a.Topic;
  const days = num_(settings_().RecordingDays, 30);
  if (a.DriveFileId && a.RecordingURL) {
    cl.RecordingURL = String(a.RecordingURL); cl.RecordingFileId = 'gdrive:' + a.DriveFileId; cl.ExpiresOn = addDays_(cl.Date, days);
  } else if (a.file && a.file.data) {
    const url = saveFile_({ data: a.file.data, mime: a.file.mime || 'video/mp4', name: cl.Date + ' ' + (b.Name || '') + ' recording' }, 'Online Recordings');
    cl.RecordingURL = url; cl.RecordingFileId = fileId_(url); cl.ExpiresOn = addDays_(cl.Date, days);
  } else if (a.RecordingURL !== undefined && String(a.RecordingURL).trim() !== cl.RecordingURL) {
    const link = String(a.RecordingURL).trim();
    if (link && !/^https:\/\//.test(link)) throw new Error('The recording link must start with https://');
    cl.RecordingURL = link; cl.RecordingFileId = ''; cl.ExpiresOn = link ? addDays_(cl.Date, days) : '';
  }
  if (a.Complete) cl.Status = 'Completed';
  updateObj_('OnlineClasses', cl);
  return { ok: true, ExpiresOn: cl.ExpiresOn };
}
function onlineClasses_(a, u) {
  const c = ctx_(), mineB = u.role === 'onlinetrainer' ? myBatchIds_(u) : null;
  const att = groupBy_(readTable_('OnlineAttendance'), 'ClassID');
  return readTable_('OnlineClasses').filter(function (x) {
    return (!mineB || mineB.indexOf(x.BatchID) >= 0) && (!a.BatchID || x.BatchID === a.BatchID) && (!a.From || x.Date >= a.From) && (!a.To || x.Date <= a.To);
  }).map(function (x) {
    const b = c.batchMap[x.BatchID] || {}, at = att[x.ClassID] || [];
    return Object.assign(clean_(x), { BatchName: b.Name || '', TrainerName: c.names[x.Trainer] || x.Trainer, Joined: at.filter(function (y) { return y.Joined === 'Yes'; }).length,
      Students: c.students.filter(function (s) { return s.OnlineBatch === x.BatchID && s.Status === 'Active'; }).length,
      JoinedIds: at.filter(function (y) { return y.Joined === 'Yes'; }).map(function (y) { return y.StudentID; }),
      DaysLeft: x.ExpiresOn ? daysBetween_(c.today, x.ExpiresOn) : null });
  }).sort(function (x, y) { return x.Date < y.Date ? 1 : -1; });
}
/** Runs every night (trigger made by setup): removes class recordings older than RecordingDays. */
function cleanupRecordings() {
  CACHE_ = {};
  const today = today_();
  let me = '';
  try { me = Session.getEffectiveUser().getEmail(); } catch (e) { }
  const drive = [];
  readTable_('OnlineClasses').filter(function (x) { return x.RecordingURL && x.ExpiresOn && x.ExpiresOn < today; }).forEach(function (x) {
    const id = x.RecordingFileId || fileId_(x.RecordingURL);
    if (/^gdrive:/.test(id)) drive.push(id.slice(7));
    else if (id) {
      try { const f = DriveApp.getFileById(id); if (x.RecordingFileId || (me && f.getOwner() && f.getOwner().getEmail() === me)) f.setTrashed(true); } catch (e) { /* not ours or already gone */ }
    }
    x.RecordingURL = ''; x.RecordingFileId = ''; x.Status = 'Completed';
    updateObj_('OnlineClasses', x);
  });
  return { done: true, drive: drive };
}
/** Everything the online student (or parent) sees: batch, join link, day-by-day lock, recordings, tests. */
function onlineHome_(a, u) {
  const s = onlineStudent_(u), c = ctx_();
  if (s.Mode !== 'Online') throw new Error('This is for online students');
  const lv = c.levelMap[s.CourseID + '|' + s.CurrentLevel] || {};
  const b = c.batchMap[s.OnlineBatch] || null;
  const ts = testState_(s.StudentID, lv, c);
  const joined = {}; (c.oattBy[s.StudentID] || []).forEach(function (x) { if (x.Joined === 'Yes') joined[x.ClassID] = 1; });
  const cls = b ? (c.oclsBy[b.BatchID] || []).slice().sort(function (x, y) { return x.Date < y.Date ? 1 : -1; }) : [];
  const days = (c.curBy[lv.LevelID] || []).slice().sort(function (x, y) { return Number(x.Day) - Number(y.Day); }).map(function (d) {
    const locked = Number(d.Day) > ts.unlockedUpTo;
    const recs = cls.filter(function (x) { return Number(x.Day) === Number(d.Day) && x.RecordingURL && joined[x.ClassID] && (!x.ExpiresOn || x.ExpiresOn >= c.today); })
      .map(function (x) { return { Date: x.Date, URL: locked ? '' : x.RecordingURL, ExpiresOn: x.ExpiresOn, DaysLeft: x.ExpiresOn ? daysBetween_(c.today, x.ExpiresOn) : null, Joined: !!joined[x.ClassID] }; });
    return { Day: Number(d.Day), Topic: d.Topic, Outcome: d.Outcome, HasMaterial: !!d.MaterialURL, LevelID: lv.LevelID, locked: locked,
      slidesOpen: !locked || c.st.OnlineLockSlides === 'No',
      QCount: c.qCount[lv.LevelID + '|' + Number(d.Day)] || 0, passed: !!ts.passedDays[Number(d.Day)], tries: ts.tries[Number(d.Day)] || 0,
      best: ts.best[Number(d.Day)] !== undefined ? Math.round(ts.best[Number(d.Day)] * 100) : null, recordings: recs,
      classes: cls.filter(function (x) { return Number(x.Day) === Number(d.Day); }).map(function (x) { return { Date: x.Date, Joined: !!joined[x.ClassID] }; }) };
  });
  const live = cls.find(function (x) { return x.Date === c.today && x.Status === 'Live'; });
  return { student: { StudentID: s.StudentID, Name: s.Name }, batch: b ? { BatchID: b.BatchID, Name: b.Name, Schedule: b.Schedule, MeetLink: b.MeetLink,
      TrainerName: c.names[b.Trainer] || b.Trainer } : null, liveToday: !!live, unlockedUpTo: ts.unlockedUpTo, days: days,
    need: needToPass_(num_(c.st.TestQuestions, 5)), perTest: num_(c.st.TestQuestions, 5), canTakeTests: u.role === 'student', today: c.today };
}

/* ======================= ANNOUNCEMENTS ======================= */

function saveAnnouncement_(a, u) {
  const title = String(a.Title || '').trim();
  if (!title) throw new Error('Write a title');
  let img = '';
  if (a.image && a.image.data) img = saveFile_({ data: a.image.data, mime: a.image.mime || 'image/jpeg', name: 'Announcement ' + now_() + '.jpg' }, 'Announcements');
  appendObjs_('Announcements', [{ AnnID: uid_(), Title: title, Body: String(a.Body || '').trim(), ImageURL: img,
    Audience: ['Students', 'Parents'].indexOf(a.Audience) >= 0 ? a.Audience : 'Both', Mode: ['Offline', 'Online'].indexOf(a.Mode) >= 0 ? a.Mode : 'All',
    CourseID: a.CourseID || '', LevelNo: a.LevelNo || '', BatchID: a.BatchID || '', StartDate: toIsoDate_(a.StartDate) || today_(),
    EndDate: toIsoDate_(a.EndDate) || '', CreatedBy: u.name || u.username, CreatedAt: now_() }]);
  return { ok: true };
}
function deleteAnnouncement_(a) {
  deleteRows_('Announcements', readTable_('Announcements').filter(function (x) { return x.AnnID === a.AnnID; }));
  return { ok: true };
}
function announcements_(a, u) {
  const t = today_(), list = readTable_('Announcements').map(clean_).sort(function (x, y) { return x.CreatedAt < y.CreatedAt ? 1 : -1; });
  if (u.role === 'admin' || u.role === 'manager') return list;
  if (u.role !== 'parent' && u.role !== 'student') return [];
  const s = readTable_('Students').find(function (x) { return x.StudentID === u.studentId; }) || {};
  const mode = s.Mode === 'Online' ? 'Online' : 'Offline';
  return list.filter(function (x) {
    return (x.Audience === 'Both' || (x.Audience === 'Students' && u.role === 'student') || (x.Audience === 'Parents' && u.role === 'parent')) &&
      (x.Mode === 'All' || x.Mode === mode) && (!x.CourseID || x.CourseID === s.CourseID) && (!x.LevelNo || String(x.LevelNo) === String(s.CurrentLevel)) &&
      (!x.BatchID || x.BatchID === s.OnlineBatch) && (!x.StartDate || x.StartDate <= t) && (!x.EndDate || x.EndDate >= t);
  });
}

/* ======================= LEADERBOARD (competition) ======================= */

function rankList_(list, meId) {
  const r = list.filter(function (x) { return x.score !== null; }).sort(function (a, b) { return b.score - a.score || (b.marksPct || 0) - (a.marksPct || 0); });
  r.forEach(function (x, i) { x.Rank = i ? (x.score === r[i - 1].score ? r[i - 1].Rank : i + 1) : 1; });
  const row = function (x) { return { Rank: x.Rank, StudentID: x.StudentID, Name: x.Name, Score: x.score, Marks: x.marksTotal + '/' + x.marksOutOf,
    Attendance: x.attPct, Batch: x.BatchName, Mode: x.Mode, Me: x.StudentID === meId }; };
  const me = r.find(function (x) { return x.StudentID === meId; });
  return { count: r.length, top: r.slice(0, 10).map(row), me: me ? row(me) : null };
}
/** Staff: any course / level / mode / batch. Students & parents: their own level (and their online batch). */
function leaderboard_(a, u) {
  const c = ctx_(), active = c.students.filter(function (s) { return s.Status === 'Active'; });
  if (u.role === 'parent' || u.role === 'student') {
    const s = c.students.find(function (x) { return x.StudentID === u.studentId; }) || {};
    const sums = active.filter(function (x) { return x.CourseID === s.CourseID && String(x.CurrentLevel) === String(s.CurrentLevel); }).map(function (x) { return summarize_(x, c); });
    const lv = c.levelMap[s.CourseID + '|' + s.CurrentLevel] || {};
    const out = { groups: [Object.assign({ title: ((c.courseMap[s.CourseID] || {}).Name || '') + ' · ' + (lv.Name || '') + ' (all students)' }, rankList_(sums, s.StudentID))] };
    if (s.Mode === 'Online' && s.OnlineBatch) out.groups.push(Object.assign({ title: 'My online batch: ' + ((c.batchMap[s.OnlineBatch] || {}).Name || '') },
      rankList_(sums.filter(function (x) { return x.OnlineBatch === s.OnlineBatch; }), s.StudentID)));
    // the list shows first names only, to keep it friendly
    out.groups.forEach(function (g) { g.top.forEach(function (x) { if (!x.Me) x.Name = String(x.Name).split(' ')[0] + ' ' + (String(x.Name).split(' ')[1] || '').charAt(0); }); });
    return out;
  }
  const mineB = u.role === 'onlinetrainer' ? myBatchIds_(u) : null;
  const sums = active.filter(function (x) {
    return (!a.CourseID || x.CourseID === a.CourseID) && (!a.LevelNo || String(x.CurrentLevel) === String(a.LevelNo)) &&
      (!a.Mode || (x.Mode || 'Offline') === a.Mode) && (!a.BatchID || x.OnlineBatch === a.BatchID) && (!mineB || mineB.indexOf(x.OnlineBatch) >= 0);
  }).map(function (x) { return summarize_(x, c); });
  const groups = {};
  sums.forEach(function (x) { const k = x.Course + ' · ' + x.LevelName; (groups[k] = groups[k] || []).push(x); });
  return { groups: Object.keys(groups).sort().map(function (k) {
    const r = rankList_(groups[k], ''); r.title = k; r.all = groups[k].filter(function (x) { return x.score !== null; }).sort(function (p, q) { return q.score - p.score; })
      .map(function (x, i) { return { Rank: i + 1, StudentID: x.StudentID, Name: x.Name, Score: x.score, Marks: x.marksTotal + '/' + x.marksOutOf, Attendance: x.attPct, Mode: x.Mode, Batch: x.BatchName }; });
    return r;
  }) };
}

/* ======================= WHO DID NOT COME ======================= */

function absentees_(a, u) {
  const from = isDate_(a.From) ? a.From : addDays_(today_(), -7), to = isDate_(a.To) ? a.To : today_();
  const c = ctx_(), mineB = u.role === 'onlinetrainer' ? myBatchIds_(u) : null;
  const came = {}; c.att.forEach(function (x) { if (x.Date >= from && x.Date <= to) came[x.StudentID] = (came[x.StudentID] || 0) + 1; });
  const ojoin = {}; readTable_('OnlineAttendance').forEach(function (x) { if (x.Date >= from && x.Date <= to && x.Joined === 'Yes') ojoin[x.StudentID] = (ojoin[x.StudentID] || 0) + 1; });
  const heldB = {}; readTable_('OnlineClasses').forEach(function (x) { if (x.Date >= from && x.Date <= to && x.Status !== 'Cancelled') heldB[x.BatchID] = (heldB[x.BatchID] || 0) + 1; });
  const list = c.students.filter(function (s) {
    if (s.Status !== 'Active') return false;
    if (isDate_(s.JoinDate) && s.JoinDate > to) return false;
    if (a.CourseID && s.CourseID !== a.CourseID) return false;
    if (a.LevelNo && String(s.CurrentLevel) !== String(a.LevelNo)) return false;
    const mode = s.Mode === 'Online' ? 'Online' : 'Offline';
    if (a.Mode && a.Mode !== mode) return false;
    if (mineB) return mode === 'Online' && mineB.indexOf(s.OnlineBatch) >= 0;
    if (u.role === 'teacher') return mode === 'Offline';
    return true;
  });
  const rows = [];
  let attended = 0;
  list.forEach(function (s) {
    const online = s.Mode === 'Online', held = online ? (heldB[s.OnlineBatch] || 0) : null, got = online ? (ojoin[s.StudentID] || 0) : (came[s.StudentID] || 0);
    const missed = online ? held - got : (got ? 0 : 1);
    if (online && !held) { attended++; return; }   // no class held for this batch in the period
    if (missed <= 0) { attended++; return; }
    const sm = summarize_(s, c);
    rows.push({ StudentID: s.StudentID, Name: s.Name, Mode: online ? 'Online' : 'Offline', Course: sm.Course, Level: sm.LevelName, Batch: sm.BatchName,
      ParentName: s.ParentName, Phone1: s.ParentPhone1, Phone2: s.ParentPhone2, LastCame: sm.lastSeen, Missed: online ? missed + ' of ' + held + ' classes' : 'No class this period',
      Streak: sm.absentStreak, Flag: sm.attFlag });
  });
  return { from: from, to: to, total: list.length, attended: attended, rows: rows.sort(byName_) };
}


/* ======================= CUSTOM ADMISSION FIELDS ======================= */

/** Extra fields the super admin added to the admission form: [{ Key, Label, Type, Options, Required }]. */
function customFields_(st) {
  try { const l = JSON.parse((st || settings_()).CustomFields || '[]'); return Array.isArray(l) ? l : []; } catch (e) { return []; }
}
function saveCustomFields_(a) {
  const seen = {};
  const list = (a.fields || []).map(function (f, i) {
    const label = String(f.Label || '').trim();
    if (!label) throw new Error('Field ' + (i + 1) + ' needs a name');
    let key = String(f.Key || '').trim() || ('cf_' + key_(label).slice(0, 20));
    if (!/^[\w]{1,40}$/.test(key)) key = 'cf_' + uid_().slice(0, 6).toLowerCase();
    while (seen[key]) key = key + '_2';
    seen[key] = 1;
    const type = ['text', 'email', 'phone', 'number', 'date', 'select', 'textarea'].indexOf(f.Type) >= 0 ? f.Type : 'text';
    const options = type === 'select' ? list_(f.Options).join(',') : '';
    if (type === 'select' && !options) throw new Error('"' + label + '" is a drop-down: add the choices, separated by commas');
    return { Key: key, Label: label, Type: type, Options: options, Required: !!f.Required };
  });
  setSetting_('CustomFields', JSON.stringify(list));
  return { fields: list };
}
/** Checks the values of the extra fields and returns the JSON to store on the student. */
function extraJson_(vals, old) {
  let cur = {};
  try { cur = old ? JSON.parse(old) : {}; } catch (e) { cur = {}; }
  customFields_().forEach(function (f) {
    if (vals[f.Key] === undefined) return;
    const v = String(vals[f.Key] === null ? '' : vals[f.Key]).trim();
    if (!v && f.Required) throw new Error('"' + f.Label + '" is required');
    if (v && f.Type === 'email' && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(v)) throw new Error('"' + f.Label + '" is not a valid email');
    if (v && f.Type === 'phone' && String(v).replace(/\D/g, '').length < 8) throw new Error('"' + f.Label + '" is not a valid phone number');
    if (v && f.Type === 'number' && isNaN(Number(v))) throw new Error('"' + f.Label + '" must be a number');
    if (v && f.Type === 'date') { const d = toIsoDate_(v); if (!d) throw new Error('"' + f.Label + '" is not a valid date'); cur[f.Key] = d; return; }
    cur[f.Key] = v.slice(0, 1000);
  });
  return JSON.stringify(cur);
}

/* ======================= PROJECTS & PPTs REPORT ======================= */

/** Every project / PPT given: who gave it, to whom, and where it stands. */
function tasksReport_(a) {
  a = a || {};
  const today = today_(), names = {}, studs = {};
  readTable_('Users').forEach(function (u) { names[u.Username] = { Name: u.Name || u.Username, Role: u.Role }; });
  readTable_('Students').forEach(function (s) { studs[s.StudentID] = s; });
  const rows = readTable_('Tasks').filter(function (t) {
    return (!a.From || t.AssignedDate >= a.From) && (!a.To || t.AssignedDate <= a.To) && (!a.Teacher || t.Teacher === a.Teacher) && (!a.Type || t.Type === a.Type);
  }).map(function (t) {
    const s = studs[t.StudentID] || {}, n = names[t.Teacher] || { Name: t.Teacher || '-', Role: '' };
    const state = t.Status === 'Completed' ? 'Completed' : t.DueDate && t.DueDate < today ? 'Late' : 'Pending';
    return { TaskID: t.TaskID, AssignedDate: t.AssignedDate, DueDate: t.DueDate, Type: t.Type, Topic: t.Topic, StudentID: t.StudentID, Student: s.Name || t.StudentID,
      StudentMode: modeOf_(s), Teacher: t.Teacher, TeacherName: n.Name, TeacherRole: ROLE_NAMES[n.Role] || n.Role, Status: t.Status, State: state,
      CompletedDate: t.CompletedDate || '', Reassigned: t.Reassigned, InClass: t.SessionID ? 'Yes' : 'No' };
  }).sort(function (x, y) { return x.AssignedDate < y.AssignedDate ? 1 : -1; });
  const byT = {};
  rows.forEach(function (r) {
    const b = byT[r.Teacher] = byT[r.Teacher] || { Teacher: r.Teacher, Name: r.TeacherName, Role: r.TeacherRole, Project: 0, PPT: 0, Completed: 0, Pending: 0, Late: 0 };
    b[r.Type] = (b[r.Type] || 0) + 1; b[r.State]++;
  });
  return { rows: rows, byTrainer: Object.keys(byT).map(function (k) { return byT[k]; }).sort(function (x, y) { return (y.Project + y.PPT) - (x.Project + x.PPT); }) };
}

/* ======================= ANALYTICS (pie charts) ======================= */

function analytics_(a) {
  a = a || {};
  const c = ctx_(), fc = feeCtx_(), today = c.today;
  const inPeriod = function (s) { const d = s.AdmissionDate || s.JoinDate || ''; return (!a.From || d >= a.From) && (!a.To || d <= a.To); };
  let studs = c.students.filter(function (s) { return (!a.StudentMode || modeOf_(s) === a.StudentMode) && (!a.CourseID || s.CourseID === a.CourseID) && inPeriod(s); });
  const all = studs;
  const statusF = a.Status === 'All' ? null : (a.Status || 'Active');
  const pick = statusF ? all.filter(function (s) { return s.Status === statusF; }) : all;
  const inc = function (m, k, n) { k = k || 'Not set'; m[k] = (m[k] || 0) + (n === undefined ? 1 : n); };
  const mem = {}, people = {};
  const incS = function (cid, m, k, id) { inc(m, k); k = k || 'Not set'; mem[cid] = mem[cid] || {}; (mem[cid][k] = mem[cid][k] || []).push(id); };
  const out = { counts: {}, students: all.length, scope: pick.length, filters: { Status: statusF || 'All' } };
  const status = {}, mode = {}, course = {}, source = {}, feeState = {}, feeDue = {}, feeAmt = {}, items = {}, late = {}, att = {}, level = {}, tasks = {}, payModes = {}, closer = {}, test = {};
  all.forEach(function (s) { incS('status', status, s.Status || 'Active', s.StudentID); people[s.StudentID] = [s.Name, s.ParentPhone1, (c.courseMap[s.CourseID] || {}).Name || '', s.Status]; });
  ['Active', 'Discontinued', 'Completed', 'On hold'].forEach(function (k) { status[k] = status[k] || 0; });
  const ids = {};
  pick.forEach(function (s) {
    ids[s.StudentID] = 1;
    incS('mode', mode, modeOf_(s), s.StudentID);
    incS('course', course, (c.courseMap[s.CourseID] || {}).Name, s.StudentID);
    incS('source', source, s.Source, s.StudentID);
    const fr = feeRow_(s, fc);
    incS('closer', closer, fr.ClosedByName || 'Not set', s.StudentID);
    if (fr.State === 'No fee plan') incS('feeState', feeState, 'No fee plan', s.StudentID);
    else if (!fr.Pending) incS('feeState', feeState, 'Fully paid', s.StudentID);
    else if (fr.Paid > 0) incS('feeState', feeState, 'Partly paid', s.StudentID);
    else incS('feeState', feeState, 'Not paid', s.StudentID);
    if (fr.State !== 'No fee plan') {
      if (!fr.Pending) incS('feeDue', feeDue, 'Fully paid', s.StudentID);
      else if (fr.Overdue) incS('feeDue', feeDue, 'Overdue', s.StudentID);
      else if (fr.Next && fr.Next.Due && fr.Next.Due <= addDays_(today, 7)) incS('feeDue', feeDue, 'Due in 7 days', s.StudentID);
      else incS('feeDue', feeDue, 'On track', s.StudentID);
    }
    inc(feeAmt, 'Collected', fr.Paid > fr.Total ? fr.Total : fr.Paid);
    inc(feeAmt, 'Overdue', fr.Overdue);
    inc(feeAmt, 'Not yet due', Math.max(0, fr.Pending - fr.Overdue));
    purchaseList_(fc.purch[s.StudentID] || [], fc.pays[s.StudentID] || []).forEach(function (p) {
      if (p.Type === 'Late fee') {
        if (!p.Amount && /removed|waived/i.test(p.Note || '')) out.lateRemoved = (out.lateRemoved || 0) + 1;
        else { inc(late, 'Collected', p.Paid); inc(late, 'Pending', p.Pending); }
      } else { inc(items, 'Paid', p.Paid); inc(items, 'Pending', p.Pending); }
    });
    const sm = summarize_(s, c);
    if (s.Status === 'Active') {
      incS('att', att, sm.attFlag || 'Regular', s.StudentID);
      incS('test', test, sm.TestResult === 'Pass' ? 'Passed' : sm.Overdue ? 'Test overdue' : sm.DaysLeft !== null && sm.DaysLeft <= 14 ? 'Test in 14 days' : 'In progress', s.StudentID);
    }
    incS('level', level, (sm.Course || '') + ' · ' + sm.LevelName, s.StudentID);
  });
  readTable_('Tasks').forEach(function (t) {
    if (!ids[t.StudentID]) return;
    inc(tasks, t.Status === 'Completed' ? 'Completed' : t.DueDate && t.DueDate < today ? 'Late' : 'Pending');
  });
  const from = a.From || addDays_(today, -30), to = a.To || today;
  readTable_('Payments').forEach(function (p) {
    if (!ids[p.StudentID] || p.Date < from || p.Date > to) return;
    inc(payModes, p.Mode || 'Other', money_(p.Amount));
  });
  const toList = function (m, money) {
    return Object.keys(m).map(function (k) { return { Name: k, Value: money ? Math.round(m[k]) : m[k] }; }).filter(function (x) { return x.Value > 0 || !money; })
      .sort(function (x, y) { return y.Value - x.Value; });
  };
  out.charts = [
    { id: 'status', title: 'Students by status', note: 'All students in the filter', data: ['Active', 'Discontinued', 'Completed', 'On hold'].map(function (k) { return { Name: k, Value: status[k] }; }).concat(toList(status).filter(function (x) { return ['Active', 'Discontinued', 'Completed', 'On hold'].indexOf(x.Name) < 0; })) },
    { id: 'feeState', title: 'Course fee: paid or not', data: toList(feeState) },
    { id: 'feeDue', title: 'Fee due status', data: toList(feeDue) },
    { id: 'feeAmt', title: 'Course fee amount', money: true, data: toList(feeAmt, true) },
    { id: 'items', title: 'Kits & components amount', money: true, data: toList(items, true) },
    { id: 'late', title: 'Late fees', money: true, note: out.lateRemoved ? out.lateRemoved + ' late fee' + (out.lateRemoved > 1 ? 's' : '') + ' removed' : '', data: toList(late, true) },
    { id: 'mode', title: 'Offline vs online', data: toList(mode) },
    { id: 'att', title: 'Attendance (active students)', data: toList(att) },
    { id: 'test', title: 'Level test status (active)', data: toList(test) },
    { id: 'tasks', title: 'Projects & PPTs', unit: 'projects / PPTs', data: toList(tasks) },
    { id: 'course', title: 'Students by course', data: toList(course) },
    { id: 'level', title: 'Students by level', data: toList(level) },
    { id: 'source', title: 'How they found us', data: toList(source) },
    { id: 'closer', title: 'Admissions closed by', data: toList(closer) },
    { id: 'payModes', title: a.From || a.To ? 'Payments by mode (' + from + ' to ' + to + ')' : 'Payments by mode (last 30 days)', money: true, data: toList(payModes, true) },
  ];
  out.charts.forEach(function (ch) { if (mem[ch.id]) ch.members = mem[ch.id]; });
  out.people = people;
  out.courses = Object.keys(c.courseMap).map(function (k) { return { CourseID: k, Name: c.courseMap[k].Name }; });
  return out;
}

/* ======================= DATA MANAGER (super admin: add / edit / delete any record) ======================= */

const DM_READONLY_ = ['AuditLog'];
function dmTable_(t) {
  if (!SCHEMA[t]) throw new Error('Unknown table');
  return t;
}
function dmTables_() {
  return Object.keys(SCHEMA).map(function (t) { return { Name: t, Columns: SCHEMA[t], Count: readTable_(t).length, ReadOnly: DM_READONLY_.indexOf(t) >= 0 }; });
}
function dmRows_(a) {
  const t = dmTable_(a.Table), q = String(a.q || '').toLowerCase().trim();
  let rows = readTable_(t).map(clean_);
  if (q) rows = rows.filter(function (r) { return SCHEMA[t].some(function (h) { return String(r[h] || '').toLowerCase().indexOf(q) >= 0; }); });
  const total = rows.length, off = Math.max(0, num_(a.Offset, 0)), lim = Math.min(500, Math.max(1, num_(a.Limit, 100)));
  rows.reverse();                                   // newest first
  return { Table: t, Columns: SCHEMA[t], total: total, rows: rows.slice(off, off + lim), offset: off };
}
/** Finds the stored row that has exactly the values the screen showed (so the right row is changed). */
function dmFind_(t, orig) {
  const r = readTable_(t).find(function (x) { return SCHEMA[t].every(function (h) { return String(x[h] || '') === String(orig[h] === undefined || orig[h] === null ? '' : orig[h]); }); });
  if (!r) throw new Error('This record was changed by someone else. Reload and try again.');
  return r;
}
function dmSave_(a) {
  const t = dmTable_(a.Table);
  if (DM_READONLY_.indexOf(t) >= 0) throw new Error('The change log cannot be edited');
  const cols = SCHEMA[t], v = a.row || {}, o = {};
  cols.forEach(function (h) { o[h] = String(v[h] === undefined || v[h] === null ? '' : v[h]).trim(); });
  const k = cols[0], keyUnique = ['StudentID', 'Username', 'Key', 'CourseID', 'LevelID', 'ProductID', 'BatchID', 'ClassID', 'PayID', 'PurchaseID', 'TaskID', 'EntryID',
    'CommentID', 'RecordID', 'SessionID', 'MarkID', 'AttemptID', 'AnnID', 'LinkID', 'ReminderID', 'QID', 'ModuleID', 'LogID'].indexOf(k) >= 0
    && ['Attendance', 'OnlineAttendance', 'Curriculum'].indexOf(t) < 0;
  if (a.orig) {
    const r = dmFind_(t, a.orig);
    if (keyUnique && o[k] !== r[k] && readTable_(t).some(function (x) { return x !== r && x[k] === o[k]; })) throw new Error(k + ' "' + o[k] + '" already exists');
    cols.forEach(function (h) { r[h] = o[h]; });
    updateObj_(t, r);
    return { ok: true, row: clean_(r) };
  }
  if (keyUnique) {
    if (!o[k]) o[k] = t === 'Students' ? nextId_('S', readTable_(t).map(function (x) { return x.StudentID; })) : uid_();
    if (readTable_(t).some(function (x) { return x[k] === o[k]; })) throw new Error(k + ' "' + o[k] + '" already exists');
  }
  appendObjs_(t, [o]);
  return { ok: true, row: o };
}
function dmDelete_(a) {
  const t = dmTable_(a.Table);
  if (DM_READONLY_.indexOf(t) >= 0) throw new Error('The change log cannot be deleted');
  if (t === 'Students') { const r = dmFind_(t, a.orig); return deleteStudent_({ StudentID: r.StudentID }); }
  const r = dmFind_(t, a.orig);
  if (t === 'Users' && r.Role === 'superadmin') throw new Error('The super admin login cannot be deleted');
  deleteRows_(t, [r]);
  return { ok: true };
}

/* ======================= GOOGLE DRIVE RECORDINGS (used by the Supabase platform) ======================= */

/** Checks the trainer may upload for this class and gives the Drive folder / file names. */
function drivePrep_(a, u) {
  const cl = readTable_('OnlineClasses').find(function (x) { return x.ClassID === a.ClassID; });
  if (!cl) throw new Error('Class not found');
  if (u.role === 'onlinetrainer' && cl.Trainer !== u.username) throw new Error('This is not your class');
  if (['admin', 'onlinetrainer'].indexOf(u.role) < 0) throw new Error('Not allowed');
  const b = readTable_('OnlineBatches').find(function (x) { return x.BatchID === cl.BatchID; }) || {};
  const st = settings_();
  return { folder: cl.Date + ' · ' + (b.Name || cl.BatchID), file: cl.Date + ' · ' + (b.Name || cl.BatchID) + ' · Day ' + (cl.Day || '-') + ' ' + (cl.Topic || '') ,
    old: cl.RecordingFileId || '', root: st.DriveRecFolder || '', rootName: (st.InstituteName || 'Institute') + ' – Class recordings', days: num_(st.RecordingDays, 30) };
}

/* ======================= LATE FEES, DELETES ======================= */
/** Adds the late fee (Settings: LateFeePerWeek) for every full week a course-fee payment is overdue. Safe to run many times a day. */
function applyLateFees_() {
  const st = settings_(), rate = money_(st.LateFeePerWeek);
  if (!(rate > 0)) return { added: 0 };
  let from = toIsoDate_(st.LateFeeFrom);
  if (!from) { from = today_(); setSetting_('LateFeeFrom', from); }
  const c = feeCtx_(), have = {}, add = [];
  readTable_('Purchases').forEach(function (p) { if (p.Type === 'Late fee') have[p.ProductID] = 1; });
  readTable_('Students').forEach(function (s) {
    if (s.Status !== 'Active' && s.Status !== 'On hold') return;
    const f = feeSchedule_(c.plans[s.StudentID], s, c.pays[s.StudentID] || [], c.today);
    f.items.forEach(function (it) {
      if (!it.Pending || !it.Due || it.Due >= c.today) return;
      const start = it.Due > from ? it.Due : from, weeks = Math.floor(daysBetween_(start, c.today) / 7);
      for (let w = 1; w <= weeks; w++) {
        const key = s.StudentID + '|LF|' + it.Label + '|' + w;   // one charge per student, installment and week
        if (have[key]) continue;
        have[key] = 1;
        add.push({ PurchaseID: uid_(), StudentID: s.StudentID, Date: addDays_(start, 7 * w), Type: 'Late fee', Item: 'Late fee · ' + it.Label + ' · week ' + w,
          Amount: rate, Provided: 'Yes', ProvidedDate: '', Note: '', AddedBy: 'auto', ProductID: key, Qty: 1, DueDate: addDays_(start, 7 * w),
          BillNo: '', EnteredBy: 'Late fee (automatic)' });
      }
    });
  });
  if (add.length) appendObjs_('Purchases', add);
  return { added: add.length };
}
function removeLateFee_(a, u) {
  const p = readTable_('Purchases').find(function (x) { return x.PurchaseID === a.PurchaseID && x.Type === 'Late fee'; });
  if (!p) throw new Error('Late fee not found');
  if (readTable_('Payments').some(function (x) { return x.PurchaseID === p.PurchaseID; })) throw new Error('This late fee is already paid. Delete that payment first if it was a mistake.');
  const s = findStudent_(p.StudentID);
  p.Amount = 0; p.Note = 'Removed by ' + (u.name || u.username) + ' on ' + today_(); updateObj_('Purchases', p);
  return { ok: true, message: 'Late fee removed for ' + (s ? s.Name : p.StudentID) + ' (' + p.Item + ')' };
}
function deletePurchase_(a) {
  const p = readTable_('Purchases').find(function (x) { return x.PurchaseID === a.PurchaseID; });
  if (!p) throw new Error('Item not found');
  if (readTable_('Payments').some(function (x) { return x.PurchaseID === p.PurchaseID; })) throw new Error('Money was already collected for this item. Delete those payments first.');
  deleteRows_('Purchases', [p]);
  return { ok: true, message: 'Deleted ' + p.Type + ' “' + p.Item + '” for ' + p.StudentID };
}
function deleteProduct_(a) {
  const p = readTable_('Products').find(function (x) { return x.ProductID === a.ProductID; });
  if (!p) throw new Error('Product not found');
  deleteRows_('Products', [p]);
  return { ok: true, message: 'Deleted product ' + p.Name + ' (bills already made keep their items)', products: readTable_('Products').map(clean_) };
}
function deleteOnlineBatch_(a) {
  const b = readTable_('OnlineBatches').find(function (x) { return x.BatchID === a.BatchID; });
  if (!b) throw new Error('Batch not found');
  const studs = readTable_('Students').filter(function (s) { return s.OnlineBatch === b.BatchID; });
  studs.forEach(function (s) { s.OnlineBatch = ''; updateObj_('Students', s); });
  deleteRows_('OnlineBatches', [b]);
  return { ok: true, message: 'Deleted batch ' + b.Name + (studs.length ? ' · ' + studs.length + ' students now need a new batch' : '') };
}

/* ======================= SUPER ADMIN: permissions, change log, backup ======================= */

const PERM_KEYS_ = ['deleteStudent', 'deletePayment', 'deleteSetup', 'removeLateFee', 'deleteItems'];
function perms_() {
  const raw = settings_().Permissions || '{}';   // read outside try: the web version loads tables on demand
  let p = {}; try { p = JSON.parse(raw); } catch (e) { p = {}; }
  const out = {}; PERM_KEYS_.forEach(function (k) { out[k] = Array.isArray(p[k]) ? p[k] : (k === 'removeLateFee' ? ['admin', 'manager'] : []); });
  return out;
}
function permAllowed_(key, role) { return (perms_()[key] || []).indexOf(role) >= 0; }
function savePermissions_(a) {
  const roles = ['admin', 'manager', 'frontdesk', 'teacher', 'onlinetrainer', 'billing'], out = {};
  PERM_KEYS_.forEach(function (k) { out[k] = (Array.isArray(a[k]) ? a[k] : []).filter(function (r) { return roles.indexOf(r) >= 0; }); });
  setSetting_('Permissions', JSON.stringify(out));
  return out;
}
const NO_LOG_ = ['logout', 'logReminder', 'logReminders', 'applyLateFees'];
function auditWrite_(u, action, a, res) {
  const target = a.StudentID || a.Username || a.PayID || a.PurchaseID || a.CourseID || a.LevelID || a.BatchID || a.SessionID || a.ProductID || a.AnnID || '';
  const skip = { data: 1, file: 1, photo: 1, rows: 1, values: 1, PIN: 1, confirm: 1, tables: 1 };
  const parts = [];
  Object.keys(a).forEach(function (k) {
    if (skip[k] || a[k] === '' || a[k] === null || a[k] === undefined) return;
    const v = typeof a[k] === 'object' ? JSON.stringify(a[k]) : String(a[k]);
    parts.push(k + ': ' + v.slice(0, 80));
  });
  if (res && res.message) parts.unshift(String(res.message).slice(0, 160));
  appendObjs_('AuditLog', [{ LogID: 'L' + Utilities.getUuid().slice(0, 8), At: now_(), Username: u.username, Name: u.name || u.username,
    Role: u.superadmin ? 'superadmin' : u.role, Action: action, Target: String(target).slice(0, 60), Details: parts.join(' · ').slice(0, 600) }]);
}
function auditLog_(a) {
  let rows = readTable_('AuditLog').map(clean_);
  if (a.From) rows = rows.filter(function (x) { return String(x.At).slice(0, 10) >= a.From; });
  if (a.To) rows = rows.filter(function (x) { return String(x.At).slice(0, 10) <= a.To; });
  if (a.User) rows = rows.filter(function (x) { return x.Username === a.User; });
  if (a.DeletesOnly) rows = rows.filter(function (x) { return /^(delete|remove|restore|clear)/i.test(x.Action); });
  return rows.sort(function (p, q) { return String(q.At).localeCompare(String(p.At)); }).slice(0, 2000);
}
/** One file with every table: download it, keep it, and restore from it on a fresh setup. */
function exportAll_() {
  const tables = {};
  Object.keys(SCHEMA).forEach(function (t) { tables[t] = readTable_(t).map(clean_); });
  return { app: 'student-progress-tracker', format: 1, exportedAt: now_(), institute: settings_().InstituteName, tables: tables };
}
function restoreAll_(a) {
  const d = a.backup || {};
  if (d.app !== 'student-progress-tracker' || !d.tables) throw new Error('This is not a Student Tracker backup file');
  if (String(a.confirm || '') !== 'RESTORE') throw new Error('Type RESTORE to confirm');
  const counts = {};
  Object.keys(SCHEMA).forEach(function (t) {
    if (!Array.isArray(d.tables[t])) return;
    const old = readTable_(t); if (old.length) deleteRows_(t, old);
    const rows = d.tables[t].map(function (r) { const o = {}; SCHEMA[t].forEach(function (c) { o[c] = r[c] === undefined ? '' : r[c]; }); return o; });
    if (rows.length) appendObjs_(t, rows);
    counts[t] = rows.length;
  });
  return { message: 'Backup from ' + (d.exportedAt || '?') + ' restored', counts: counts };
}

/* ======================= LOGOS ======================= */

/** Logos are small images stored right in Settings (keep them under ~35 KB: the app shrinks them before upload). */
function saveLogo_(a) {
  const key = { receipt: 'ReceiptLogo', partner: 'PartnerLogo', seal: 'SealImage' }[a.kind] || 'AppLogo';
  const v = String(a.data || '');
  if (v && !/^data:image\/(png|jpeg|webp|gif);base64,/.test(v)) throw new Error('Upload a PNG or JPG image');
  if (v.length > 48000) throw new Error('Logo is too big. Use a smaller or simpler image.');
  setSetting_(key, v);
  return { ok: true };
}

/* ======================= PHOTO TEMPLATE ======================= */

function setPhotoTemplate_(a) {
  if (a.clear) { setSetting_('PhotoTemplateId', ''); return { ok: true }; }
  if (!a.file || !a.file.data) throw new Error('Choose the template image (PNG with a transparent middle works best)');
  const url = saveFile_({ data: a.file.data, mime: a.file.mime || 'image/png', name: 'Photo template ' + now_() + '.png' }, 'Templates');
  setSetting_('PhotoTemplateId', fileId_(url));
  return { ok: true };
}
function getPhotoTemplate_() {
  const id = settings_().PhotoTemplateId;
  if (!id) return null;
  const b = DriveApp.getFileById(id).getBlob();
  return { mime: b.getContentType(), data: Utilities.base64Encode(b.getBytes()) };
}

/* ======================= EXCEL EXPORT ======================= */

function exportXlsx_(a) {
  const ss = SpreadsheetApp.create(String(a.title || 'Export').slice(0, 90));
  (a.sheets || []).forEach(function (sh, i) {
    const s = i === 0 ? ss.getSheets()[0] : ss.insertSheet();
    s.setName(String(sh.name || ('Sheet' + (i + 1))).slice(0, 90));
    const rows = sh.rows || [];
    if (!rows.length) return;
    const w = Math.max.apply(null, rows.map(function (r) { return r.length; }));
    const vals = rows.map(function (r) { const x = r.map(function (v) { return v === null || v === undefined ? '' : String(v); }); while (x.length < w) x.push(''); return x; });
    const rg = s.getRange(1, 1, vals.length, w);
    rg.setNumberFormat('@'); rg.setValues(vals);
    s.getRange(1, 1, 1, w).setFontWeight('bold');
    s.setFrozenRows(1);
  });
  SpreadsheetApp.flush();
  const f = DriveApp.getFileById(ss.getId());
  try { f.moveTo(folder_('Exports')); } catch (e) { }
  try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { }
  return { url: 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx', sheetUrl: ss.getUrl() };
}

/* ======================= DEMO DATA (optional) ======================= */

/** Adds 2 sample courses, 2 trainers, 24 students and 10 weekends of classes. */
function loadDemoData() {
  CACHE_ = {};
  const admin = { username: 'admin', role: 'admin', name: 'Administrator' };
  const rob = saveCourse_({ Name: 'Robotics (demo)', Description: 'DEMO', LevelCount: 6, Months: 4 }).CourseID;
  const dr = saveCourse_({ Name: 'Drone (demo)', Description: 'DEMO' }).CourseID;
  ['Beginner', 'Intermediate', 'Advanced'].forEach(function (n, i) { saveLevel_({ CourseID: dr, LevelNo: i + 1, Name: n, Months: 3, Projects: 6, PPTs: 6 }); });
  const rt = ['Intro to robots', 'Motors & wheels', 'Sensors', 'Line follower', 'Loops', 'Conditions', 'Obstacle avoider', 'Light sensor',
    'Sound & buzzer', 'Mini project 1', 'Bluetooth control', 'Servo arm', 'Smart dustbin', 'Mini project 2', 'Revision', 'Test prep', 'Major test'];
  const dt = ['Drone parts', 'Safety rules', 'Flight basics', 'Propellers & motors', 'Battery care', 'Hover practice', 'Simulator', 'Turns',
    'Altitude hold', 'Mini mission', 'Revision', 'Test'];
  readTable_('Levels').filter(function (l) { return l.CourseID === rob || l.CourseID === dr; }).forEach(function (l) {
    const list = l.CourseID === rob ? rt : dt;
    importCurriculum_({ LevelID: l.LevelID, text: list.map(function (t, i) { return (i + 1) + '\t' + t + '\tStudents can explain and build: ' + t.toLowerCase() + '\t[DEMO] ' + l.Name; }).join('\n') });
  });
  const t1 = createStaff_({ Name: 'Priya (demo)', Role: 'teacher', Courses: [rob] }).Username, t2 = createStaff_({ Name: 'Arun (demo)', Role: 'teacher' }).Username;
  const m1 = createStaff_({ Name: 'Meena (demo)', Role: 'manager' }).Username, f1 = createStaff_({ Name: 'Fathima (demo)', Role: 'frontdesk' }).Username;
  const b1 = createStaff_({ Name: 'Billing counter (demo)', Role: 'billing' }).Username;
  [['STEM kit', 'Kit', 3500], ['Drone starter kit', 'Kit', 6000], ['Robotics level kit', 'Kit', 3500], ['Servo motor', 'Component', 450], ['Ultrasonic sensor', 'Component', 250],
    ['Arduino Uno board', 'Component', 900], ['Li-po battery', 'Component', 1200], ['Institute T-shirt', 'Product', 400]].forEach(function (x) {
    saveProduct_({ Name: x[0], Type: x[1], Price: x[2], Notes: 'DEMO' });
  });
  CACHE_ = {};
  [[t1, '111111'], [t2, '222222'], [m1, '333333'], [f1, '444444'], [b1, '555555']].forEach(function (x) { const u = readTable_('Users').find(function (y) { return y.Username === x[0]; }); u.PIN = x[1]; updateObj_('Users', u); });
  const names = ['Aarav Kumar', 'Diya Sharma', 'Vihaan Reddy', 'Ananya Iyer', 'Ishaan Nair', 'Saanvi Rao', 'Kabir Singh', 'Myra Patel',
    'Reyansh Das', 'Aadhya Menon', 'Arjun Pillai', 'Kiara Joshi', 'Advik Gupta', 'Navya Krishnan', 'Rudra Bose', 'Ira Kapoor',
    'Dhruv Mehta', 'Anika Shetty', 'Vivaan Jain', 'Pari Verma', 'Atharv Kulkarni', 'Siya Banerjee', 'Krish Malhotra', 'Tara Desai'];
  const schools = ['DAV Public School', 'PSBB', 'Chettinad Vidyashram', 'Kendriya Vidyalaya', 'Velammal School'];
  const today = today_();
  const first = addDays_(wk_(today), -7 * 9), first0 = first;
  const srcs = ['Walk-in', 'Meta Ads', 'Google Ads', 'Referral', 'Board', 'Referral', 'Call', 'DM', 'Meta Ads', 'Other branch'];
  const occ = ['Engineer', 'Teacher', 'Doctor', 'Business', 'Accountant', 'Homemaker'];
  names.forEach(function (n, i) {
    const drone = i >= 18, first = n.split(' ')[0], last = n.split(' ')[1];
    const start = i < 3 ? addMonths_(first0, -2) : first0, inst = i % 3 !== 0, src = i < 2 ? 'Walk-in' : srcs[i % srcs.length];
    saveStudent_({ StudentID: 'R' + String(101 + i), Name: n, Grade: String(4 + (i % 6)), School: schools[i % 5],
      DOB: (2016 - (i % 6)) + '-0' + (1 + i % 9) + '-1' + (i % 9), Email: first.toLowerCase() + '.parent@example.com',
      FatherName: 'Mr. ' + ['Ravi', 'Suresh', 'Karthik', 'Vijay', 'Anand', 'Prakash'][i % 6] + ' ' + last, MotherName: 'Mrs. ' + ['Lakshmi', 'Priya', 'Divya', 'Meera', 'Kavitha', 'Uma'][i % 6] + ' ' + last,
      FatherOccupation: occ[i % 6], MotherOccupation: occ[(i + 3) % 6], Address: (10 + i) + ', ' + ['Anna Nagar', 'Adyar', 'Velachery', 'T. Nagar', 'Tambaram'][i % 5] + ', Chennai',
      Course: drone ? dr : rob, FromLevel: drone ? 1 : (i % 4 === 3 ? 4 : 1), ToLevel: drone ? 3 : 6,
      AdmissionDate: addDays_(start, -5), JoinDate: start, LevelStartDate: start,
      ClosedBy: i % 2 ? m1 : f1, Source: src, ReferredBy: src === 'Referral' ? 'R' + String(101 + (i % 3)) : '', SourceNote: src === 'Other branch' ? 'Velachery branch' : '',
      ParentPhone1: '98400' + String(10000 + i * 137), ParentPhone2: i % 3 ? '' : '98410' + String(20000 + i * 211), Notes: 'DEMO',
      Fee: { PlanType: inst ? 'Installment' : 'Full', Total: drone ? 30000 : 45000, AdmissionFee: 5000, Installments: inst ? (i % 2 ? 3 : 6) : 1,
        CollectAdmission: true, Mode: ['Cash', 'UPI', 'Card'][i % 3] },
      Kit: { Item: drone ? 'Drone starter kit' : 'Robotics level kit', Amount: drone ? 6000 : 3500, Provided: i % 5 ? 'Yes' : 'No', Collected: i % 4 ? (drone ? 6000 : 3500) : 0, Mode: 'UPI' },
    }, admin);
  });
  // installment payments so far (some students are behind on purpose)
  CACHE_ = {};
  const fc = feeCtx_();
  readTable_('Students').filter(function (s) { return s.Notes === 'DEMO'; }).forEach(function (s, i) {
    const f = feeSchedule_(fc.plans[s.StudentID], s, fc.pays[s.StudentID] || [], today);
    f.items.filter(function (it) { return it.Pending && it.Due && it.Due <= today; }).forEach(function (it, k) {
      if (i % 4 === 1 && k > 0) return;              // behind on fees
      addPayment_({ StudentID: s.StudentID, Amount: it.Pending, Mode: ['UPI', 'Cash', 'Bank transfer'][(i + k) % 3], Date: it.Due, Note: it.Label }, i % 2 ? { username: m1, name: 'Meena (demo)' } : { username: f1, name: 'Fathima (demo)' });
    });
  });
  CACHE_ = {};
  const studs = readTable_('Students').filter(function (s) { return s.Notes === 'DEMO'; });
  studs.filter(function (s) { return s.StudentID === 'R123' || s.StudentID === 'R124'; }).forEach(function (s) { s.Status = 'Discontinued'; updateObj_('Students', s); });
  const lv = {}; readTable_('Levels').forEach(function (l) { lv[l.CourseID + '|' + l.LevelNo] = l; });
  const cur = groupBy_(readTable_('Curriculum'), 'LevelID');
  const B = batches_(), sessions = [], att = [], prog = [], tasks = [], comments = [];
  const ratings = ['Excellent', 'Good', 'Good', 'Average', 'Needs improvement'];
  const day = {};
  for (let w = 0; w < 10; w++) {
    const ws = addDays_(first, 7 * w);
    const sessFor = {};
    studs.forEach(function (s, i) {
      if (s.StudentID === 'R123' || s.StudentID === 'R124') { if (w > 4) return; }
      if (s.StudentID === 'R105' && w >= 9) return;        // missed last weekend -> Not regular
      if (s.StudentID === 'R108' && w >= 8) return;        // 2 weekends -> Take action
      if (s.StudentID === 'R112' && w >= 7) return;        // 3 weekends -> Inactive
      if ((i * 7 + w * 3) % 11 === 0) return;              // occasional absence
      const bi = (i + w) % B.length, d = bi < 2 ? ws : addDays_(ws, 1);
      if (d > today) return;
      const teacher = (bi + w) % 2 ? t2 : t1, key = d + '|' + B[bi] + '|' + teacher;
      if (!sessFor[key]) {
        sessFor[key] = { SessionID: 'D-' + d.replace(/-/g, '') + '-' + bi + teacher, Date: d, Batch: B[bi], Teacher: teacher, Status: 'Completed', CreatedAt: d + ' 09:00', CompletedAt: d + ' 12:30' };
        sessions.push(sessFor[key]);
      }
      const sid = sessFor[key].SessionID;
      att.push({ SessionID: sid, Date: d, Batch: B[bi], StudentID: s.StudentID, Teacher: teacher, Timestamp: d + ' 09:10' });
      const l = lv[s.CourseID + '|' + s.CurrentLevel];
      day[s.StudentID] = (day[s.StudentID] || 0) + 1;
      const c = (cur[l.LevelID] || [])[day[s.StudentID] - 1] || {};
      const pending = w === 9 && i % 5 === 1;
      if (!pending) {
        const eid = 'DE' + uid_();
        prog.push({ EntryID: eid, SessionID: sid, Date: d, Batch: B[bi], StudentID: s.StudentID, Teacher: teacher, CourseID: s.CourseID,
          LevelNo: s.CurrentLevel, Day: c.Day || day[s.StudentID], Topic: c.Topic || 'Practice', Rating: ratings[(i + w) % 5],
          Notes: '[DEMO] ' + ['Built the model quickly and helped a friend.', 'Understood the concept, needs more practice wiring.', 'Good focus today.', 'Was distracted; please revise at home.'][(i + w) % 4],
          PhotoURL: 'https://drive.google.com/file/d/DEMO' + (i % 6) + '/view', Timestamp: d + ' 12:00' });
        if (w === 8 && i % 4 === 0) comments.push({ CommentID: uid_(), EntryID: eid, StudentID: s.StudentID, ByUser: 'p' + s.StudentID.toLowerCase(), ByRole: 'parent',
          ByName: 'Parent of ' + s.Name.split(' ')[0], Text: 'Thank you! He explained the project to us at home.', Timestamp: addDays_(d, 1) + ' 19:30' });
      } else sessFor[key].Status = 'Open';
      if (w % 2 === 0 && w < 9) {
        const pj = { TaskID: uid_(), StudentID: s.StudentID, CourseID: s.CourseID, LevelNo: s.CurrentLevel, Type: 'Project', Topic: (c.Topic || 'Practice') + ' project',
          AssignedDate: d, DueDate: addDays_(d, 7), Status: 'Completed', Reassigned: 'No', CompletedDate: addDays_(d, 7), Teacher: teacher, SessionID: sid };
        if (i === 2 && w === 4) { pj.Reassigned = 'Yes'; pj.CompletedDate = addDays_(d, 14); }
        if (i === 5 && w === 6) { pj.Status = 'Missed'; pj.Reassigned = 'Yes'; pj.CompletedDate = ''; }
        tasks.push(pj);
        if (pj.Status === 'Completed') {
          const cd = addDays_(pj.CompletedDate, 7), done = cd <= today && i % 4 !== 1;
          tasks.push({ TaskID: uid_(), StudentID: s.StudentID, CourseID: s.CourseID, LevelNo: s.CurrentLevel, Type: 'PPT', Topic: pj.Topic,
            AssignedDate: pj.CompletedDate, DueDate: cd, Status: done ? 'Completed' : 'Assigned', Reassigned: 'No', CompletedDate: done ? cd : '',
            Teacher: (i % 2) ? t1 : t2, FromTaskID: pj.TaskID });
        }
      }
    });
  }
  // a few counter bills (components bought during the term)
  const prods = readTable_('Products');
  ['R104', 'R106', 'R109', 'R113', 'R117'].forEach(function (sid, i) {
    const p1 = prods[3 + (i % 4)];
    createBill_({ StudentID: sid, EnteredBy: i % 2 ? 'Priya (demo)' : 'Fathima (demo)', Mode: 'UPI',
      Items: [{ ProductID: p1.ProductID, Qty: 1 + (i % 2), Collected: i === 2 ? 0 : p1.Price * (1 + (i % 2)), Provided: i === 4 ? 'No' : 'Yes', DueDate: i === 2 ? addDays_(today, -3) : '' }] },
      { username: b1, role: 'billing', name: 'Billing counter (demo)' });
  });
  appendObjs_('Sessions', sessions); appendObjs_('Attendance', att); appendObjs_('Progress', prog);
  appendObjs_('Tasks', tasks); appendObjs_('Comments', comments);
  loadOnlineDemo_(rob, dr, admin);
  Logger.log('Demo data added. Trainers ' + t1 + ' / 111111, ' + t2 + ' / 222222; manager ' + m1 + ' / 333333; front desk ' + f1 + ' / 444444; billing ' + b1 + ' / 555555. Student logins are in the Users sheet.');
  return 'Demo data added';
}

/** Demo: modules + marks, MCQ tests, one online batch with an online tutor and 6 online students, announcements. */
function loadOnlineDemo_(rob, dr, admin) {
  CACHE_ = {};
  const today = today_();
  readTable_('Levels').filter(function (l) { return l.CourseID === rob || l.CourseID === dr; }).forEach(function (l) {
    saveModules_({ LevelID: l.LevelID, Modules: l.CourseID === rob
      ? [{ Name: 'Robot basics', Days: 4 }, { Name: 'Motion & loops', Days: 4 }, { Name: 'Sensors', Days: 5 }, { Name: 'Projects & test', Days: 4 }]
      : [{ Name: 'Drone safety & parts', Days: 4 }, { Name: 'Flying basics', Days: 4 }, { Name: 'Missions', Days: 4 }] });
  });
  const L1 = levelRow_(rob, 1);
  const topics = readTable_('Curriculum').filter(function (m) { return m.LevelID === L1.LevelID; });
  const qtext = [];
  topics.slice(0, 10).forEach(function (t) {
    const d = t.Day, tp = t.Topic;
    qtext.push(d + '\tWhich of these is the main idea of "' + tp + '"?\t' + tp + '\tCooking\tPainting\tSwimming\tA');
    qtext.push(d + '\tWhat does a robot use to sense the world?\tWheels\tSensors\tPaint\tPaper\tB');
    qtext.push(d + '\tWhat gives power to our robot?\tBattery\tWater\tSand\tWind only\tA');
    qtext.push(d + '\tA loop in a program makes steps…\tStop\tRepeat\tDisappear\tPrint\tB');
    qtext.push(d + '\tWhat should we do before switching on the robot?\tCheck the wiring\tShake it\tPour water\tNothing\tA');
  });
  importQuestions_({ LevelID: L1.LevelID, text: qtext.join('\n') });
  const ot = createStaff_({ Name: 'Kavin (demo)', Role: 'onlinetrainer' }).Username;
  CACHE_ = {};
  const otu = readTable_('Users').find(function (x) { return x.Username === ot; }); otu.PIN = '666666'; updateObj_('Users', otu);
  const bid = saveOnlineBatch_({ Name: 'Robotics L1 · Mon-Wed-Fri 6 pm (demo)', CourseID: rob, LevelNo: 1, Trainer: ot, Schedule: 'Mon, Wed, Fri · 6:00–7:00 pm',
    MeetLink: 'https://meet.google.com/abc-defg-hij', Capacity: 10 }).BatchID;
  const startD = addDays_(today, -24);
  ['Tanvi Rao', 'Yash Menon', 'Nila Suresh', 'Aditya Bhat', 'Meher Kaur', 'Rohan Iyer'].forEach(function (n, i) {
    saveStudent_({ StudentID: 'R' + (201 + i), Name: n, Grade: String(5 + (i % 4)), School: ['Online — Bengaluru', 'Online — Coimbatore', 'Online — Madurai'][i % 3],
      Course: rob, FromLevel: 1, ToLevel: 3, Mode: 'Online', OnlineBatch: bid, AdmissionDate: addDays_(startD, -3), JoinDate: startD, LevelStartDate: startD,
      ParentName: 'Parent of ' + n.split(' ')[0], FatherName: 'Mr. ' + n.split(' ')[1], ParentPhone1: '98450' + String(30000 + i * 173), ClosedBy: 'F001',
      Source: ['Meta Ads', 'Google Ads', 'Referral'][i % 3], ReferredBy: i % 3 === 2 ? 'R101' : '', Notes: 'DEMO',
      Fee: { PlanType: 'Installment', Total: 36000, AdmissionFee: 3000, Installments: 3, CollectAdmission: true, Mode: 'UPI' } }, admin);
  });
  CACHE_ = {};
  // classes Mon/Wed/Fri in the last 3+ weeks
  let d = startD, day = 1;
  const cls = [], oatt = [];
  while (d < today) {
    const w = dow_(d);
    if (w === 1 || w === 3 || w === 5) {
      const cur = topics.find(function (t) { return Number(t.Day) === day; }) || {};
      const id = 'OC-' + d.replace(/-/g, '') + '-DM' + day;
      cls.push({ ClassID: id, BatchID: bid, Date: d, Day: day, Topic: cur.Topic || '', Trainer: ot, Status: 'Completed', CreatedAt: d + ' 18:00',
        RecordingURL: 'https://drive.google.com/file/d/DEMOREC' + day + '/view', ExpiresOn: addDays_(d, 30) });
      for (let i = 0; i < 6; i++) {
        let j = (i * 3 + day) % 7 !== 0;
        if (i === 3 && day >= 7) j = false;      // Aditya stopped joining
        oatt.push({ ClassID: id, StudentID: 'R' + (201 + i), Date: d, Joined: j ? 'Yes' : 'No', Timestamp: d + ' 19:00' });
      }
      day++;
    }
    d = addDays_(d, 1);
  }
  appendObjs_('OnlineClasses', cls); appendObjs_('OnlineAttendance', oatt);
  const att = [];
  for (let i = 0; i < 6; i++) {
    const upTo = [9, 6, 4, 2, 8, 5][i];
    for (let k = 1; k <= upTo && k <= 10; k++) {
      if (k % 3 === 0) att.push({ AttemptID: uid_(), StudentID: 'R' + (201 + i), LevelID: L1.LevelID, Day: k, Score: 3, Total: 5, Passed: 'No', Timestamp: today + ' 10:00' });
      att.push({ AttemptID: uid_(), StudentID: 'R' + (201 + i), LevelID: L1.LevelID, Day: k, Score: 4 + ((i + k) % 2), Total: 5, Passed: 'Yes', Timestamp: today + ' 10:05' });
    }
  }
  appendObjs_('Attempts', att);
  // module marks for everyone in Robotics level 1 (modules 1 and 2)
  const mods = readTable_('Modules').filter(function (m) { return m.LevelID === L1.LevelID; });
  const marks = [];
  readTable_('Students').filter(function (s) { return s.Notes === 'DEMO' && s.CourseID === rob && String(s.CurrentLevel) === '1'; }).forEach(function (s, i) {
    mods.slice(0, 2).forEach(function (m, k) { marks.push({ MarkID: uid_(), StudentID: s.StudentID, ModuleID: m.ModuleID, Marks: 5 + ((i * 3 + k * 2) % 6), Remarks: '', By: 'admin', Date: today }); });
  });
  appendObjs_('Marks', marks);
  const ann = [{ AnnID: uid_(), Title: '🏆 Robotics Expo on 20 December!', Body: 'Bring your best project. Top 3 in each level win medals. Parents are welcome.', Audience: 'Both', Mode: 'All',
      CourseID: '', LevelNo: '', BatchID: '', StartDate: addDays_(today, -2), EndDate: '', CreatedBy: 'Demo', CreatedAt: today + ' 09:00', ImageURL: '' },
    { AnnID: uid_(), Title: 'Online batch: extra doubt-clearing session', Body: 'Saturday 11 am on the usual Google Meet link. Watch Day 6 recording before that.', Audience: 'Students', Mode: 'Online',
      CourseID: rob, LevelNo: '', BatchID: '', StartDate: addDays_(today, -1), EndDate: '', CreatedBy: 'Demo', CreatedAt: today + ' 10:00', ImageURL: '' }];
  appendObjs_('Announcements', ann);
}

/** Removes only the demo courses, trainers and students and everything linked to them. */
function clearDemoData() {
  CACHE_ = {};
  const ids = {};
  readTable_('Students').forEach(function (s) { if (s.Notes === 'DEMO') ids[s.StudentID] = 1; });
  ['Attendance', 'Progress', 'Tasks', 'LevelHistory', 'Comments', 'FeePlans', 'Payments', 'Purchases', 'Reminders', 'Marks', 'Attempts', 'OnlineAttendance', 'Users', 'Students'].forEach(function (n) {
    deleteRows_(n, readTable_(n).filter(function (r) { return ids[r.StudentID]; }));
  });
  deleteRows_('Sessions', readTable_('Sessions').filter(function (r) { return r.SessionID.indexOf('D-') === 0; }));
  const tr = readTable_('Users').filter(function (u) { return STAFF.indexOf(u.Role) >= 0 && u.Role !== 'admin' && /\(demo\)$/.test(u.Name); });
  const trn = {}; tr.forEach(function (u) { trn[u.Username] = 1; });
  deleteRows_('Sessions', readTable_('Sessions').filter(function (r) { return trn[r.Teacher]; }));
  deleteRows_('Users', tr);
  deleteRows_('Products', readTable_('Products').filter(function (p) { return p.Notes === 'DEMO'; }));
  const ob = {}; readTable_('OnlineBatches').forEach(function (b) { if (/\(demo\)$/.test(b.Name)) ob[b.BatchID] = 1; });
  deleteRows_('OnlineClasses', readTable_('OnlineClasses').filter(function (x) { return ob[x.BatchID]; }));
  deleteRows_('OnlineBatches', readTable_('OnlineBatches').filter(function (x) { return ob[x.BatchID]; }));
  deleteRows_('Announcements', readTable_('Announcements').filter(function (x) { return x.CreatedBy === 'Demo'; }));
  readTable_('Courses').filter(function (c) { return c.Description === 'DEMO'; }).forEach(function (c) {
    if (!readTable_('Students').some(function (s) { return s.CourseID === c.CourseID; })) deleteCourse_({ CourseID: c.CourseID });
  });
  return 'Demo data removed';
}

  /* ---- Supabase storage instead of Google Drive (these replace the Drive versions above) ---- */
  function saveFile_(file, sub, keepPrivate) {
    const bucket = keepPrivate ? 'private' : 'files';
    const folderName = String(sub || 'misc').replace(/[^\w\- ]+/g, '').trim().replace(/\s+/g, '-') || 'misc';
    const path = folderName + '/' + Utilities.getUuid().slice(0, 8) + '-' + String(file.name || 'file').replace(/[^\w.\-]+/g, '_').slice(0, 80);
    PLATFORM.upload(bucket, path, Utilities.base64Decode(file.data), file.mime || 'application/octet-stream');
    return PLATFORM.url(bucket, path);
  }
  function fileId_(url) {
    const s = String(url || '');
    const m = s.match(/\/storage\/v1\/object\/(?:public\/)?(files|private)\/(.+)$/);
    if (m) return m[1] + ':' + decodeURIComponent(m[2]);
    const d = s.match(/\/d\/([\w-]+)/) || s.match(/[?&]id=([\w-]+)/);
    return d ? d[1] : '';
  }

  return { api, login, publicInfo, setup, cleanupRecordings, loadDemoData, clearDemoData, SCHEMA, ACTIONS,
    feeOverview_, settings_, logReminder_, today_, payLinkPrep_, savePayLink_, recordOnlinePayment_, exportAll_, applyLateFees_, drivePrep_, setSetting_ };
}
const makeAppFromServices = (s) => makeApp(s.SpreadsheetApp, s.DriveApp, s.Utilities, s.CacheService, s.LockService, s.ScriptApp, s.Session, s.HtmlService, s.Logger, s.PLATFORM);


/* --------------------------- Supabase wiring --------------------------- */
const env = {
  SUPABASE_URL: Deno.env.get('SUPABASE_URL'),
  TZ: Deno.env.get('APP_TIMEZONE') || 'Asia/Kolkata',
  OWNER_EMAIL: Deno.env.get('OWNER_EMAIL') || '',
  CRON_SECRET: Deno.env.get('CRON_SECRET') || '',
  WA_TOKEN: Deno.env.get('WA_TOKEN') || '', WA_PHONE_ID: Deno.env.get('WA_PHONE_ID') || '',
  WA_TEMPLATE: Deno.env.get('WA_TEMPLATE') || 'institute_update', WA_LANG: Deno.env.get('WA_LANG') || 'en',
  AUTO_REMINDERS: Deno.env.get('AUTO_REMINDERS') || '', COUNTRY_CODE: Deno.env.get('COUNTRY_CODE') || '91',
  RAZORPAY_KEY_ID: Deno.env.get('RAZORPAY_KEY_ID') || '', RAZORPAY_KEY_SECRET: Deno.env.get('RAZORPAY_KEY_SECRET') || '',
  RAZORPAY_WEBHOOK_SECRET: Deno.env.get('RAZORPAY_WEBHOOK_SECRET') || '',
};
const sql = postgres(Deno.env.get('SUPABASE_DB_URL'), { prepare: false, max: 4, idle_timeout: 20 });
// server key: new projects give SUPABASE_SECRET_KEYS (JSON, key "default"); older ones give SUPABASE_SERVICE_ROLE_KEY
const serverKey = (() => { try { const j = JSON.parse(Deno.env.get('SUPABASE_SECRET_KEYS') || '{}'); if (j.default || Object.values(j)[0]) return j.default || Object.values(j)[0]; } catch (e) { /* not set */ }
  return Deno.env.get('SUPABASE_SERVICE_ROLE_KEY'); })();
const supa = createClient(env.SUPABASE_URL, serverKey, { auth: { persistSession: false } });
const storage = {
  async upload(bucket, path, bytes, mime) {
    const { error } = await supa.storage.from(bucket).upload(path, bytes, { contentType: mime, upsert: true });
    if (error) throw new Error('File upload failed: ' + error.message);
  },
  async download(bucket, path) {
    const { data, error } = await supa.storage.from(bucket).download(path);
    if (error || !data) return null;
    return { bytes: new Uint8Array(await data.arrayBuffer()), mime: data.type || 'application/octet-stream' };
  },
  async remove(bucket, path) { await supa.storage.from(bucket).remove([path]); },
  async signedUrl(bucket, path, secs) {
    const { data, error } = await supa.storage.from(bucket).createSignedUrl(path, secs, { download: true });
    if (error) throw new Error(error.message);
    return data.signedUrl;
  },
};
const dispatcher = createDispatcher({ db: createPgDb(sql), storage, env, makeApp: makeAppFromServices });
// ALLOWED_ORIGIN: one address or several separated by commas (e.g. your pages.dev link and your own domain). Empty = any site.
const ORIGINS = String(Deno.env.get('ALLOWED_ORIGIN') || '').split(',').map((x) => x.trim().replace(/[/]+$/, '').toLowerCase()).filter(Boolean);
const corsFor = (req) => {
  const o = String(req.headers.get('origin') || '').toLowerCase();
  return { 'Access-Control-Allow-Origin': !ORIGINS.length ? '*' : (ORIGINS.includes(o) ? o : ORIGINS[0]), 'Vary': 'Origin',
    'Access-Control-Allow-Headers': 'authorization, x-client-info, apikey, content-type', 'Access-Control-Allow-Methods': 'POST, OPTIONS' };
};

Deno.serve(async (req) => {
  const CORS = corsFor(req);
  if (req.method === 'OPTIONS') return new Response('ok', { headers: CORS });
  if (req.method !== 'POST') return new Response('Student Progress Tracker is running ✔', { headers: CORS });
  const rzpSig = req.headers.get('x-razorpay-signature');
  if (rzpSig) {  // Razorpay webhook: a payment link was paid
    const raw = await req.text();
    try { const r = await dispatcher.razorpayWebhook(raw, rzpSig); return new Response(JSON.stringify({ ok: true, r }), { headers: { 'Content-Type': 'application/json' } }); }
    catch (e) { console.log('razorpay webhook', e && e.message); return new Response(JSON.stringify({ ok: false, error: e && e.message }), { status: /signature|secret/i.test(String(e && e.message)) ? 401 : 500, headers: { 'Content-Type': 'application/json' } }); }
  }
  let out;
  try { out = { ok: true, result: await dispatcher.handle(await req.json()) }; }
  catch (e) { out = { ok: false, error: (e && e.message) || String(e) }; if (!(e instanceof Error)) console.log(e); }
  return new Response(JSON.stringify(out), { headers: { ...CORS, 'Content-Type': 'application/json' } });
});
