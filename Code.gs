/**
 * CCI Stockholm — Music Equipment Giving backend
 * Google Apps Script bound to a Google Sheet.
 * (Duplicated from the CCI Food Bank backend.)
 *
 * Same operational pattern as the Dinner-with-Pastor-Jessica app:
 *  - Guests pledge a gift or buy a shirt → row created, unique reference.
 *  - Guest pays via Swish with the reference in the message field.
 *  - Staff reconcile in the console, matching Swish message to the ref.
 *
 * New here (vs the dinner app):
 *  - A `kind` column: 'gift' or 'shirt'. Shirt rows carry `size` and `qty`.
 *  - References are prefixed per kind: GIFT- or TEE-. Staff can tell at a
 *    glance in Swish what each payment is for.
 *  - Shirt price lives in Config (default 200 kr) and is editable from the
 *    staff Setup tab — no redeploy needed to change it.
 *
 * Setup: see README.md. In short —
 *   1. Create a Google Sheet, Extensions > Apps Script, paste this file in.
 *   2. Fill in SHEET_ID below (the long id from the sheet URL).
 *   3. Run setup() once (grant permissions when asked).
 *   4. Deploy > New deployment > Web app > Execute as: Me,
 *      Who has access: Anyone. Copy the /exec URL into index.html.
 */

const GIFT_SHEET = 'Gifts';
const CFG_SHEET  = 'Config';
const SALT       = 'cci-musicequipment-giving-2026:'; // must match SALT in index.html
const DEFAULT_SHIRT_PRICE = 200;

/* Your Google Sheet.
   Taken from the sheet URL:
   https://docs.google.com/spreadsheets/d/PASTE_YOUR_SHEET_ID_HERE/edit
                                          ^--- copy this bit ---^        */
const SHEET_ID = '1eRVd_LSRnGvT7JoD5oZvlWMzRr0xxbIoWrvYK7tamE4'; // CCI Music Equipment

const COLS = ['id','kind','name','contact','amount','received','size','qty',
              'status','createdAt','claimedAt','receivedAt','by','note'];
const TIME_COLS = [10, 11, 12]; // 1-indexed columns kept as plain text

/* ============================ setup ============================ */

function setup() {
  const ss = ss_();
  Logger.log('Connected to: ' + ss.getName());
  ensure_();
  Logger.log('Setup complete — Gifts and Config tabs are ready. Deploy as a web app next.');
}

/* Creates the two tabs if they are missing. Safe to call on every request:
   when they already exist it is just two lookups. */
function ensure_() {
  const ss = ss_();

  let g = ss.getSheetByName(GIFT_SHEET);
  if (!g) {
    g = ss.insertSheet(GIFT_SHEET);
    g.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
    g.setFrozenRows(1);
    TIME_COLS.forEach(function(c){ g.getRange(1, c, g.getMaxRows(), 1).setNumberFormat('@'); });
    g.getRange(1, 4, g.getMaxRows(), 1).setNumberFormat('@'); // contact as text
    g.getRange(1, 7, g.getMaxRows(), 1).setNumberFormat('@'); // size as text
  } else if (g.getLastRow() === 0 || String(g.getRange(1,1).getValue()) !== 'id') {
    g.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
    g.setFrozenRows(1);
  }

  let cfg = ss.getSheetByName(CFG_SHEET);
  if (!cfg) {
    cfg = ss.insertSheet(CFG_SHEET);
    cfg.getRange(1, 1, 3, 2).setValues([
      ['key','value'],
      ['pin','1234'],
      ['shirtPrice', String(DEFAULT_SHIRT_PRICE)]
    ]);
    cfg.getRange(1, 1, 1, 2).setFontWeight('bold');
  } else {
    /* Make sure shirtPrice row exists even in a sheet that pre-dates it. */
    const vals = cfg.getDataRange().getValues();
    let found = false;
    for (let i = 1; i < vals.length; i++) if (String(vals[i][0]) === 'shirtPrice') { found = true; break; }
    if (!found) cfg.appendRow(['shirtPrice', String(DEFAULT_SHIRT_PRICE)]);
  }
  SpreadsheetApp.flush();
  return { gifts: g, cfg: cfg };
}

/* ============================ plumbing ============================ */

function ss_()       { return SpreadsheetApp.openById(SHEET_ID); }
function giftSheet_(){ return ss_().getSheetByName(GIFT_SHEET); }
function cfgSheet_() { return ss_().getSheetByName(CFG_SHEET); }

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Two ways in:
 *  - POST with a JSON body (normal path)
 *  - GET with ?p=<url-encoded JSON> (fallback — some browsers block the
 *    redirect Apps Script issues on POST, and GET always survives it)
 * Both run the same router.
 */
function doGet(e) {
  try {
    if (e && e.parameter && e.parameter.p) {
      return json_({ ok: true, data: route_(JSON.parse(e.parameter.p)) });
    }
    return json_({ ok: true, data: { alive: true } });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) throw new Error('No request body received');
    const req = JSON.parse(e.postData.contents);
    return json_({ ok: true, data: route_(req) });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function sha256_(str) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, str, Utilities.Charset.UTF_8);
  return bytes.map(function(b){ return ((b < 0 ? b + 256 : b)).toString(16).replace(/^(.)$/, '0$1'); }).join('');
}

function getConfig_() {
  const vals = cfgSheet_().getDataRange().getValues();
  const out = {};
  for (let i = 1; i < vals.length; i++) if (vals[i][0]) out[String(vals[i][0])] = vals[i][1];
  return {
    pin: String(out.pin == null ? '' : out.pin),
    shirtPrice: Math.max(1, Math.floor(Number(out.shirtPrice) || DEFAULT_SHIRT_PRICE))
  };
}
function setConfig_(key, value) {
  const sh = cfgSheet_(), vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0]) === key) { sh.getRange(i + 1, 2).setValue(value); return; }
  }
  sh.appendRow([key, value]);
}

function requireStaff_(req) {
  const cfg = getConfig_();
  if (!req.pin || req.pin !== sha256_(SALT + cfg.pin)) throw new Error('Not authorised');
  return cfg;
}

/* Minimal record for unauthenticated callers: first name only, no contact.
   Enough for a guest to see their own record on a lookup. */
function publicView_(row) {
  return {
    id: row.id,
    kind: row.kind || 'gift',
    name: firstName_(row.name),
    amount: row.amount,
    received: row.received,
    size: row.size || '',
    qty: row.qty || 0,
    status: row.status
  };
}
function firstName_(full) {
  const s = String(full == null ? '' : full).trim();
  const i = s.indexOf(' ');
  return i > 0 ? s.slice(0, i) : s;
}

function str_(v) {
  if (v instanceof Date) return v.toISOString();
  return v === null || v === undefined ? '' : String(v);
}

/* ---------- reads (cached briefly so the dashboard stays fast) ---------- */

function getAll_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('gifts');
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }

  const sh = giftSheet_(), last = sh.getLastRow(), list = [];
  if (last > 1) {
    const vals = sh.getRange(2, 1, last - 1, COLS.length).getValues();
    for (let i = 0; i < vals.length; i++) {
      if (!vals[i][0]) continue;
      const o = {};
      for (let c = 0; c < COLS.length; c++) o[COLS[c]] = str_(vals[i][c]);
      o.amount   = Number(o.amount)   || 0;
      o.received = Number(o.received) || 0;
      o.qty      = Number(o.qty)      || 0;
      if (!o.kind) o.kind = 'gift';
      list.push(o);
    }
  }
  try { cache.put('gifts', JSON.stringify(list), 20); } catch (e) {}
  return list;
}
function bust_() { try { CacheService.getScriptCache().remove('gifts'); } catch (e) {} }

function rowIndex_(id) {
  const sh = giftSheet_(), last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return i + 2;
  return -1;
}
function readRow_(row) {
  const vals = giftSheet_().getRange(row, 1, 1, COLS.length).getValues()[0];
  const o = {};
  for (let c = 0; c < COLS.length; c++) o[COLS[c]] = str_(vals[c]);
  o.amount   = Number(o.amount)   || 0;
  o.received = Number(o.received) || 0;
  o.qty      = Number(o.qty)      || 0;
  if (!o.kind) o.kind = 'gift';
  return o;
}
function writeCell_(row, colName, value) {
  giftSheet_().getRange(row, COLS.indexOf(colName) + 1).setValue(value);
}

function newId_(prefix, existingIds) {
  const chars = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  for (let tries = 0; tries < 40; tries++) {
    let s = '';
    for (let i = 0; i < 6; i++) s += chars.charAt(Math.floor(Math.random() * chars.length));
    const id = prefix + '-' + s;
    if (existingIds.indexOf(id) === -1) return id;
  }
  return prefix + '-' + Date.now().toString(36).toUpperCase().slice(-6);
}

/* ============================ routes ============================ */

/* ---------- rate limiting ----------
   Apps Script can't see client IP reliably, so we throttle per-action using a
   short rolling window in the script cache. Fail-open: if the cache is
   unavailable we allow the call rather than block real guests. */
function rateLimit_(bucket, maxPerWindow, windowSecs) {
  try {
    const cache = CacheService.getScriptCache();
    const now = Date.now();
    const slot = Math.floor(now / (windowSecs * 1000));
    const key = 'rl:' + bucket + ':' + slot;
    const cur = Number(cache.get(key) || 0) + 1;
    cache.put(key, String(cur), windowSecs + 2);
    if (cur > maxPerWindow) throw new Error('Too many requests — please wait a moment and try again.');
  } catch (e) {
    if (/Too many requests/.test(e.message)) throw e;
  }
}
function throttle_(action) {
  switch (action) {
    case 'lookup':     rateLimit_('look', 30, 60); break;
    case 'staffLogin': rateLimit_('login', 8, 300); break;
    case 'pledge':     rateLimit_('pledge', 60, 60); break;
    default: break;
  }
}

/* ---------- login lockout ---------- */
var LOCK_MAX = 5, LOCK_MINS = 15;
function lockoutCheck_() {
  try {
    const c = CacheService.getScriptCache();
    if (c.get('lockout')) throw new Error('Too many failed attempts. Try again in about ' + LOCK_MINS + ' minutes.');
  } catch (e) {
    if (/Too many failed/.test(e.message)) throw e;
  }
}
function lockoutFail_() {
  try {
    const c = CacheService.getScriptCache();
    const n = Number(c.get('loginfails') || 0) + 1;
    c.put('loginfails', String(n), LOCK_MINS * 60);
    if (n >= LOCK_MAX) c.put('lockout', '1', LOCK_MINS * 60);
  } catch (e) {}
}
function lockoutClear_() {
  try {
    const c = CacheService.getScriptCache();
    c.remove('loginfails'); c.remove('lockout');
  } catch (e) {}
}

function route_(req) {
  ensure_();
  throttle_(req.action);

  switch (req.action) {

    /* ---------- public ---------- */

    case 'ping': {
      return { ok: true };
    }

    /* Public config so the guest form can show the current shirt price
       without staff having to redeploy anything. */
    case 'config': {
      const cfg = getConfig_();
      return { shirtPrice: cfg.shirtPrice };
    }

    case 'pledge': {
      const kind = String(req.kind || 'gift') === 'shirt' ? 'shirt' : 'gift';
      const name = String(req.name || '').trim().slice(0, 80);
      const contact = String(req.contact || '').trim().slice(0, 80);
      if (name.length < 2) throw new Error('Please enter your name');

      let amount, size = '', qty = 0;
      if (kind === 'shirt') {
        /* Accepts `sizes` as an object {M:2, L:1}. Falls back to the older
           `size`+`qty` shape for backward compatibility. */
        const VALID = ['XS','S','M','L','XL','XXL','3XL'];
        let sizesIn = req.sizes;
        if ((!sizesIn || typeof sizesIn !== 'object') && req.size) {
          sizesIn = {};
          sizesIn[String(req.size).toUpperCase()] = Number(req.qty) || 1;
        }
        if (!sizesIn || typeof sizesIn !== 'object') throw new Error('Please pick at least one shirt');

        const clean = {};
        let total = 0;
        for (let i = 0; i < VALID.length; i++) {
          const k = VALID[i];
          const n = Math.max(0, Math.min(50, Math.floor(Number(sizesIn[k] || sizesIn[k.toLowerCase()]) || 0)));
          if (n > 0) { clean[k] = n; total += n; }
        }
        if (total < 1) throw new Error('Please pick at least one shirt');
        if (total > 50) throw new Error('Too many shirts — please contact us for bulk orders');

        /* Store as readable "M:2,L:1" in the sheet's size column. */
        size = VALID.filter(function(k){ return clean[k]; })
                    .map(function(k){ return k + ':' + clean[k]; })
                    .join(',');
        qty  = total;

        /* Price is server-side so a crafted request can't under-pay. */
        const cfg = getConfig_();
        amount = qty * cfg.shirtPrice;
      } else {
        amount = Math.max(1, Math.min(1000000, Math.floor(Number(req.amount) || 0)));
        if (amount < 1) throw new Error('Please enter an amount');
      }

      const lock = LockService.getScriptLock();
      lock.waitLock(20000);
      try {
        const sh = giftSheet_(), last = sh.getLastRow();
        const ids = last > 1
          ? sh.getRange(2, 1, last - 1, 1).getValues().map(function(r){ return String(r[0]); })
          : [];
        const prefix = kind === 'shirt' ? 'TEE' : 'GIFT';
        const id = newId_(prefix, ids);
        const now = new Date().toISOString();
        const isStaff = req.by === 'staff';
        const row = {
          id: id, kind: kind, name: name, contact: contact,
          amount: amount, received: 0,
          size: size, qty: qty,
          status: isStaff && req.status === 'received' ? 'received' : 'pending',
          createdAt: now,
          claimedAt: '',
          receivedAt: (isStaff && req.status === 'received') ? now : '',
          by: isStaff ? 'staff' : 'guest',
          note: ''
        };
        if (row.status === 'received') row.received = amount;
        sh.appendRow(COLS.map(function(c){ return row[c]; }));
        bust_();
        return row;
      } finally { lock.releaseLock(); }
    }

    case 'claimSent': {
      const row = rowIndex_(String(req.id || ''));
      if (row < 0) throw new Error('Record not found');
      const cur = readRow_(row);
      if (cur.status === 'pending') {
        writeCell_(row, 'status', 'claimed');
        writeCell_(row, 'claimedAt', new Date().toISOString());
        bust_();
      }
      return publicView_(readRow_(row));
    }

    case 'lookup': {
      const row = rowIndex_(String(req.id || '').toUpperCase());
      if (row < 0) throw new Error('Record not found');
      return publicView_(readRow_(row));
    }

    /* ---------- staff ---------- */

    case 'staffLogin': {
      lockoutCheck_();
      try { requireStaff_(req); }
      catch (e) { lockoutFail_(); throw e; }
      lockoutClear_();
      return { ok: true };
    }

    case 'staffList': {
      const cfg = requireStaff_(req);
      return { gifts: getAll_(), shirtPrice: cfg.shirtPrice };
    }

    case 'staffAction': {
      requireStaff_(req);
      const id = String(req.id || '');
      const row = rowIndex_(id);
      if (row < 0) throw new Error('Record not found');
      const now = new Date().toISOString();
      const cur = readRow_(row);

      switch (req.act) {
        case 'receive': {
          /* Confirm the gift was received. Received amount defaults to the
             pledged amount, but staff can override (e.g. donor sent a
             different number in Swish). */
          const amt = req.amount != null
            ? Math.max(0, Math.floor(Number(req.amount) || 0))
            : cur.amount;
          writeCell_(row, 'received', amt);
          writeCell_(row, 'status', 'received');
          writeCell_(row, 'receivedAt', now);
          if (!cur.claimedAt) writeCell_(row, 'claimedAt', now);
          break;
        }
        case 'unreceive': {
          /* Move back to claimed (guest still says they paid) if a mistake. */
          writeCell_(row, 'received', 0);
          writeCell_(row, 'status', cur.claimedAt ? 'claimed' : 'pending');
          writeCell_(row, 'receivedAt', '');
          break;
        }
        case 'notfound': {
          /* Guest tapped 'I've sent' but staff can't find it in Swish. Move
             it back to 'pending' so it doesn't clutter the reconciliation
             queue. Not a delete — the pledge history stays. */
          writeCell_(row, 'status', 'pending');
          writeCell_(row, 'claimedAt', '');
          break;
        }
        case 'note': {
          writeCell_(row, 'note', String(req.note || '').slice(0, 200));
          break;
        }
        case 'delete': {
          giftSheet_().deleteRow(row);
          bust_();
          return { deleted: true, id: id };
        }
        default: throw new Error('Unknown action');
      }
      bust_();
      return readRow_(row);
    }

    case 'staffSetPin': {
      requireStaff_(req);
      const np = String(req.newPin || '').trim();
      if (np.length < 6) throw new Error('Use at least 6 characters');
      setConfig_('pin', np);
      return { ok: true };
    }

    case 'staffSetShirtPrice': {
      requireStaff_(req);
      const p = Math.max(1, Math.min(100000, Math.floor(Number(req.price) || 0)));
      if (p < 1) throw new Error('Enter a valid price');
      setConfig_('shirtPrice', String(p));
      return { ok: true, shirtPrice: p };
    }

    default:
      throw new Error('Unknown action: ' + req.action);
  }
}
