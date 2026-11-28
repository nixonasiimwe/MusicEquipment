/**
 * CCI Stockholm — Music Equipment Giving backend
 * Google Apps Script bound to a Google Sheet.
 * (Duplicated from the CCI Food Bank backend.)
 *
 * Same operational pattern as the Food Bank app:
 *  - Guests pledge a gift towards an equipment need → row created, unique
 *    GIFT- reference.
 *  - Guest pays via Swish with the reference in the message field.
 *  - Staff reconcile in the console, matching Swish message to the ref.
 *
 * Equipment needs live in the "Needs" tab and are managed by staff from the
 * Setup tab of the console (add / edit / pause / remove) — no redeploy
 * needed as needs change. Each gift records which need it was for in the
 * `item` / `itemId` columns ('' = wherever it's needed most).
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
const NEED_SHEET = 'Needs';
const SALT       = 'cci-musicequipment-giving-2026:'; // must match SALT in index.html
const DEFAULT_NEEDS = [['Microphones', 0, 'Help us get new microphones for the worship team.']];

/* Your Google Sheet.
   Taken from the sheet URL:
   https://docs.google.com/spreadsheets/d/PASTE_YOUR_SHEET_ID_HERE/edit
                                          ^--- copy this bit ---^        */
const SHEET_ID = '1eRVd_LSRnGvT7JoD5oZvlWMzRr0xxbIoWrvYK7tamE4'; // CCI Music Equipment

const COLS = ['id','kind','name','contact','amount','received','item','itemId',
              'status','createdAt','claimedAt','receivedAt','by','note'];
const TIME_COLS = [10, 11, 12]; // 1-indexed columns kept as plain text
const NEED_COLS = ['id','name','goal','description','active','createdAt'];

/* ============================ setup ============================ */

function setup() {
  const ss = ss_();
  Logger.log('Connected to: ' + ss.getName());
  ensure_();
  Logger.log('Setup complete — Gifts, Needs and Config tabs are ready. Deploy as a web app next.');
}

/* Creates the tabs if they are missing. Safe to call on every request:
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
  } else if (g.getLastRow() === 0 || String(g.getRange(1,1).getValue()) !== 'id' || String(g.getRange(1,7).getValue()) !== 'item') {
    g.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
    g.setFrozenRows(1);
  }

  let cfg = ss.getSheetByName(CFG_SHEET);
  if (!cfg) {
    cfg = ss.insertSheet(CFG_SHEET);
    cfg.getRange(1, 1, 2, 2).setValues([['key','value'], ['pin','1234']]);
    cfg.getRange(1, 1, 1, 2).setFontWeight('bold');
  }

  let n = ss.getSheetByName(NEED_SHEET);
  if (!n) {
    n = ss.insertSheet(NEED_SHEET);
    n.getRange(1, 1, 1, NEED_COLS.length).setValues([NEED_COLS]).setFontWeight('bold');
    n.setFrozenRows(1);
    n.getRange(1, 6, n.getMaxRows(), 1).setNumberFormat('@');
    const now = new Date().toISOString();
    DEFAULT_NEEDS.forEach(function(d, i){
      n.appendRow(['NEED-' + (i + 1), d[0], d[1], d[2], true, now]);
    });
  }
  SpreadsheetApp.flush();
  return { gifts: g, cfg: cfg, needs: n };
}

/* ============================ plumbing ============================ */

function ss_()       { return SpreadsheetApp.openById(SHEET_ID); }
function giftSheet_(){ return ss_().getSheetByName(GIFT_SHEET); }
function cfgSheet_() { return ss_().getSheetByName(CFG_SHEET); }
function needSheet_(){ return ss_().getSheetByName(NEED_SHEET); }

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
  return { pin: String(out.pin == null ? '' : out.pin) };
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
    item: row.item || '',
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

/* ---------- equipment needs ---------- */

function getNeeds_() {
  const sh = needSheet_(), last = sh.getLastRow(), list = [];
  if (last > 1) {
    const vals = sh.getRange(2, 1, last - 1, NEED_COLS.length).getValues();
    for (let i = 0; i < vals.length; i++) {
      if (!vals[i][0]) continue;
      list.push({
        id: String(vals[i][0]),
        name: String(vals[i][1]),
        goal: Math.max(0, Math.floor(Number(vals[i][2]) || 0)),
        description: String(vals[i][3] || ''),
        active: vals[i][4] === true || String(vals[i][4]).toUpperCase() === 'TRUE'
      });
    }
  }
  return list;
}

/* Needs with running totals: raised = received kr, pending = pledged not yet received. */
function needsWithTotals_(gifts) {
  const list = getNeeds_();
  const byId = {};
  list.forEach(function(n){ n.raised = 0; n.pending = 0; byId[n.id] = n; });
  (gifts || getAll_()).forEach(function(g){
    const n = byId[g.itemId];
    if (!n) return;
    if (g.status === 'received') n.raised += Number(g.received) || 0;
    else n.pending += Number(g.amount) || 0;
  });
  return list;
}

function needRow_(id) {
  const sh = needSheet_(), last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return i + 2;
  return -1;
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

    /* Public config: the active equipment needs with progress totals. */
    case 'config': {
      const list = needsWithTotals_().filter(function(n){ return n.active; })
        .map(function(n){ return { id: n.id, name: n.name, goal: n.goal, description: n.description, active: true, raised: n.raised }; });
      return { needs: list };
    }

    case 'pledge': {
      const kind = 'gift';
      const name = String(req.name || '').trim().slice(0, 80);
      const contact = String(req.contact || '').trim().slice(0, 80);
      if (name.length < 2) throw new Error('Please enter your name');

      const amount = Math.max(1, Math.min(1000000, Math.floor(Number(req.amount) || 0)));
      if (!(Number(req.amount) >= 1)) throw new Error('Please enter an amount');

      /* Which need is this for? '' means wherever it's needed most. */
      let item = '', itemId = String(req.needId || '');
      if (itemId) {
        const need = getNeeds_().filter(function(n){ return n.id === itemId; })[0];
        if (!need || (!need.active && req.by !== 'staff')) throw new Error('That item is no longer open for giving — please pick another.');
        item = need.name;
      }

      const lock = LockService.getScriptLock();
      lock.waitLock(20000);
      try {
        const sh = giftSheet_(), last = sh.getLastRow();
        const ids = last > 1
          ? sh.getRange(2, 1, last - 1, 1).getValues().map(function(r){ return String(r[0]); })
          : [];
        const prefix = 'GIFT';
        const id = newId_(prefix, ids);
        const now = new Date().toISOString();
        const isStaff = req.by === 'staff';
        const row = {
          id: id, kind: kind, name: name, contact: contact,
          amount: amount, received: 0,
          item: item, itemId: itemId,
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
      requireStaff_(req);
      const gifts = getAll_();
      return { gifts: gifts, needs: needsWithTotals_(gifts) };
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

    case 'staffSaveNeed': {
      requireStaff_(req);
      const n = req.need || {};
      const name = String(n.name || '').trim().slice(0, 60);
      if (name.length < 2) throw new Error('Enter a name for the item');
      const goal = Math.max(0, Math.min(10000000, Math.floor(Number(n.goal) || 0)));
      const desc = String(n.description || '').trim().slice(0, 200);
      const active = n.active !== false;
      const lock = LockService.getScriptLock();
      lock.waitLock(20000);
      try {
        const sh = needSheet_();
        const row = n.id ? needRow_(String(n.id)) : -1;
        if (row > 0) {
          sh.getRange(row, 2, 1, 4).setValues([[name, goal, desc, active]]);
          /* Keep the readable item name on existing gifts in sync. */
          const gs = giftSheet_(), last = gs.getLastRow();
          if (last > 1) {
            const ic = COLS.indexOf('item') + 1, idc = COLS.indexOf('itemId') + 1;
            const ids = gs.getRange(2, idc, last - 1, 1).getValues();
            for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(n.id)) gs.getRange(i + 2, ic).setValue(name);
            bust_();
          }
        } else {
          const existing = getNeeds_().map(function(x){ return x.id; });
          let num = existing.length + 1;
          while (existing.indexOf('NEED-' + num) >= 0) num++;
          sh.appendRow(['NEED-' + num, name, goal, desc, active, new Date().toISOString()]);
        }
      } finally { lock.releaseLock(); }
      return { needs: needsWithTotals_() };
    }

    case 'staffDeleteNeed': {
      requireStaff_(req);
      const row = needRow_(String(req.id || ''));
      if (row < 0) throw new Error('Item not found');
      needSheet_().deleteRow(row);
      return { needs: needsWithTotals_() };
    }

    case 'staffSetNeeds': {
      requireStaff_(req);
      const raw = Array.isArray(req.names) ? req.names : [];
      const seen = {};
      const names = [];
      for (let i = 0; i < raw.length; i++) {
        const s = String(raw[i] || '').trim().slice(0, 60);
        const k = s.toLowerCase();
        if (s.length >= 2 && !seen[k]) { seen[k] = true; names.push(s); }
      }
      if (!names.length) throw new Error('Type at least one giving option');

      const lock = LockService.getScriptLock();
      lock.waitLock(20000);
      try {
        const sh = needSheet_();
        const existing = getNeeds_();
        const byLower = {};
        existing.forEach(function(n){ byLower[n.name.toLowerCase()] = n; });

        const keptIds = {};
        const now = new Date().toISOString();
        let nextNum = existing.length + 1;
        const usedIds = existing.map(function(n){ return n.id; });

        names.forEach(function(nm){
          const hit = byLower[nm.toLowerCase()];
          if (hit) {
            keptIds[hit.id] = true;
            const r = needRow_(hit.id);
            if (r > 0) {
              sh.getRange(r, 2).setValue(nm);
              sh.getRange(r, 5).setValue(true);
            }
          } else {
            while (usedIds.indexOf('NEED-' + nextNum) >= 0) nextNum++;
            const newId = 'NEED-' + nextNum;
            usedIds.push(newId);
            keptIds[newId] = true;
            sh.appendRow([newId, nm, 0, '', true, now]);
          }
        });

        /* Pause any existing needs not in the submitted list so guests only see what was typed. */
        existing.forEach(function(n){
          if (!keptIds[n.id] && n.active) {
            const r = needRow_(n.id);
            if (r > 0) sh.getRange(r, 5).setValue(false);
          }
        });
      } finally { lock.releaseLock(); }
      return { needs: needsWithTotals_() };
    }

    default:
      throw new Error('Unknown action: ' + req.action);
  }
}
