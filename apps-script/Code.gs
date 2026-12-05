/**
 * Pitman Pizza Stock Take: connects the website to this Google Sheet.
 *
 * Paste this whole file into Extensions → Apps Script in the "Pitman Pizza Stock Take"
 * sheet, change the PIN below, then Deploy → New deployment → Web app
 * (Execute as: Me, Who has access: Anyone). Copy the web app URL into config.js.
 */

const PIN = 'CHANGE-ME';          // the shop PIN staff type into the website
const SITES = ['Bedlington', 'Morpeth', 'Bunker'];
const COMBINED = 'Combined Stock';
const LOG = 'Count Log';

// Columns on each site tab: A Category, B Stock item, C Par level, D In stock, E NEED
const COL_ITEM = 2, COL_PAR = 3, COL_COUNT = 4;

function doGet() {
  return json_({ ok: true, data: 'Pitman Pizza stock take is running.' });
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    if (PIN === 'CHANGE-ME') throw new Error('Set a PIN at the top of the Apps Script first.');
    if (String(body.pin) !== String(PIN)) throw new Error('Wrong PIN');

    switch (body.action) {
      case 'status':   return json_({ ok: true, data: { sites: SITES, status: status_() } });
      case 'site':     return json_({ ok: true, data: site_(body.site) });
      case 'save':     return json_({ ok: true, data: save_(body) });
      case 'combined': return json_({ ok: true, data: combined_() });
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

function checkSite_(site) {
  if (SITES.indexOf(site) < 0) throw new Error('Unknown site: ' + site);
}

function num_(v) {
  if (v === '' || v === null) return null;
  const n = Number(v);
  return isNaN(n) ? null : n;
}

function site_(site) {
  checkSite_(site);
  const sh = tab_(site);
  const last = sh.getLastRow();
  const rows = last > 1 ? sh.getRange(2, 1, last - 1, 4).getValues() : [];
  const items = [];
  rows.forEach(function (r, i) {
    if (!String(r[1]).trim()) return;
    items.push({ row: i + 2, category: String(r[0]), item: String(r[1]), par: num_(r[2]) || 0, count: num_(r[3]) });
  });
  return { site: site, items: items, status: status_()[site] || null };
}

function save_(body) {
  const site = body.site;
  checkSite_(site);
  const name = String(body.name || 'Unknown').slice(0, 60);
  const counts = body.counts || [];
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
      let v = '';
      if (c.count !== null && c.count !== '' && c.count !== undefined) {
        v = Number(c.count);
        if (isNaN(v) || v < 0) throw new Error('Bad count for ' + c.item);
      }
      return { row: row, item: c.item, value: v };
    });

    const now = new Date();
    writes.forEach(function (w) { sh.getRange(w.row, COL_COUNT).setValue(w.value); });

    if (writes.length) {
      const log = logTab_();
      log.getRange(log.getLastRow() + 1, 1, writes.length, 5)
        .setValues(writes.map(function (w) { return [now, name, site, w.item, w.value]; }));
      PropertiesService.getScriptProperties().setProperty('status_' + site,
        JSON.stringify({ by: name, at: now.toISOString(), n: writes.length }));
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return site_(site);
}

function combined_() {
  const sh = tab_(COMBINED);
  const last = sh.getLastRow();
  const rows = last > 1 ? sh.getRange(2, 1, last - 1, 8).getValues() : [];
  const out = [];
  rows.forEach(function (r) {
    if (!String(r[1]).trim()) return;
    out.push({
      category: String(r[0]), item: String(r[1]),
      counts: [num_(r[2]), num_(r[3]), num_(r[4])],
      par: num_(r[5]), stock: num_(r[6]), need: num_(r[7])
    });
  });
  return { sites: SITES, rows: out };
}

function status_() {
  const props = PropertiesService.getScriptProperties();
  const out = {};
  SITES.forEach(function (s) {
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
