/**
 * Pitman Pizza Stock Take: connects the website to this Google Sheet.
 *
 * Settings live in the sheet's "Settings" tab, not in this code, so they can be
 * changed without touching Apps Script:
 *   Shop PIN | (your PIN)
 *   Sites    | Bedlington, Morpeth, Bunker
 *
 * Paste this whole file into Extensions → Apps Script, then
 * Deploy → Manage deployments → ✏️ → Version: New version → Deploy.
 */

const SETTINGS = 'Settings';
const COMBINED = 'Combined Stock';
const LOG = 'Count Log';

// Columns on each site tab: A Category, B Stock item, C Par level, D In stock
const COL_ITEM = 2, COL_PAR = 3, COL_COUNT = 4;

function doGet() {
  return json_({ ok: true, data: 'Pitman Pizza stock take is running.' });
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    const cfg = settings_();
    if (!cfg.pin) throw new Error('No Shop PIN set in the Settings tab.');
    if (String(body.pin || '').trim() !== cfg.pin) throw new Error('Wrong PIN');

    switch (body.action) {
      case 'version':  return json_({ ok: true, data: { version: 2 } });
      case 'status':   return json_({ ok: true, data: { sites: cfg.sites, status: status_(cfg.sites) } });
      case 'site':     return json_({ ok: true, data: site_(body.site, cfg) });
      case 'save':     return json_({ ok: true, data: save_(body, cfg) });
      case 'combined': return json_({ ok: true, data: combined_(cfg) });
      default: throw new Error('Unknown action');
    }
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function tab_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('No tab called "' + name + '"');
  return sh;
}

/** Reads the Settings tab: column A = setting name, column B = value. */
function settings_() {
  const rows = tab_(SETTINGS).getDataRange().getDisplayValues();
  const map = {};
  rows.forEach(function (r) { if (r[0]) map[String(r[0]).trim().toLowerCase()] = String(r[1] || '').trim(); });
  const sites = (map['sites'] || '').split(',').map(function (s) { return s.trim(); }).filter(String);
  if (!sites.length) throw new Error('No Sites listed in the Settings tab.');
  return { pin: map['shop pin'] || '', sites: sites };
}

function checkSite_(site, cfg) {
  if (cfg.sites.indexOf(site) < 0) throw new Error('Unknown site: ' + site);
}

function num_(v) {
  if (v === '' || v === null) return null;
  const n = Number(v);
  return isNaN(n) ? null : n;
}

function site_(site, cfg) {
  checkSite_(site, cfg);
  const sh = tab_(site);
  const last = sh.getLastRow();
  const rows = last > 1 ? sh.getRange(2, 1, last - 1, 4).getValues() : [];
  const items = [];
  rows.forEach(function (r, i) {
    if (!String(r[1]).trim()) return;
    items.push({ row: i + 2, category: String(r[0]), item: String(r[1]), par: num_(r[2]) || 0, count: num_(r[3]) });
  });
  return { site: site, items: items, status: status_(cfg.sites)[site] || null };
}

function save_(body, cfg) {
  const site = body.site;
  checkSite_(site, cfg);
  const name = String(body.name || 'Unknown').slice(0, 60);
  const counts = body.counts || [];
  const isPar = body.field === "par";          // "par" edits Par level, otherwise In stock
  const col = isPar ? COL_PAR : COL_COUNT;
  const sh = tab_(site);

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const last = sh.getLastRow();
    const names = last > 1 ? sh.getRange(2, COL_ITEM, last - 1, 1).getValues() : [];

    // Check everything first so a bad entry never leaves a half-saved count.
    const writes = counts.map(function (c) {
      const row = Number(c.row);
      if (!(row >= 2 && row <= last) || String(names[row - 2][0]) !== String(c.item)) {
        throw new Error('The sheet has changed since you opened it ("' + c.item + '"). Refresh and try again.');
      }
      let v = isPar ? 0 : '';
      if (c.count !== null && c.count !== '' && c.count !== undefined) {
        v = Number(c.count);
        if (isNaN(v) || v < 0) throw new Error((isPar ? "Bad par level for " : "Bad count for ") + c.item);
      }
      return { row: row, item: c.item, value: v };
    });

    const now = new Date();
    writes.forEach(function (w) { sh.getRange(w.row, col).setValue(w.value); });

    if (writes.length) {
      const log = logTab_();
      log.getRange(log.getLastRow() + 1, 1, writes.length, 5)
        .setValues(writes.map(function (w) { return [now, name, site, isPar ? "Par level: " + w.item : w.item, w.value]; }));
      if (!isPar) PropertiesService.getScriptProperties().setProperty('status_' + site,
        JSON.stringify({ by: name, at: now.toISOString(), n: writes.length }));
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return site_(site, cfg);
}

/** Reads Combined Stock by its header names, so columns can move or sites be added. */
function combined_(cfg) {
  const sh = tab_(COMBINED);
  const data = sh.getDataRange().getValues();
  const head = (data[0] || []).map(function (h) { return String(h).trim().toLowerCase(); });
  const col = function (name) { return head.indexOf(name.toLowerCase()); };
  const cItem = col('stock item'), cCat = col('category');
  const cPar = col('total par'), cStock = col('total stock'), cNeed = col('need to order');
  const cSites = cfg.sites.map(function (s) { return col(s); });

  const out = [];
  data.slice(1).forEach(function (r) {
    if (cItem < 0 || !String(r[cItem]).trim()) return;
    out.push({
      category: cCat < 0 ? '' : String(r[cCat]), item: String(r[cItem]),
      counts: cSites.map(function (c) { return c < 0 ? null : num_(r[c]); }),
      par: cPar < 0 ? null : num_(r[cPar]),
      stock: cStock < 0 ? null : num_(r[cStock]),
      need: cNeed < 0 ? null : num_(r[cNeed])
    });
  });
  return { sites: cfg.sites, rows: out };
}

function status_(sites) {
  const props = PropertiesService.getScriptProperties();
  const out = {};
  sites.forEach(function (s) {
    const v = props.getProperty('status_' + s);
    out[s] = v ? JSON.parse(v) : null;
  });
  return out;
}

function logTab_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(LOG);
  if (!sh) {
    sh = ss.insertSheet(LOG);
    sh.appendRow(['When', 'Who', 'Site', 'Stock item', 'Count']);
    sh.setFrozenRows(1);
  }
  return sh;
}
