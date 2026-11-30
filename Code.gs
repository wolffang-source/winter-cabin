// Winter Cabin Trip: stores the shopping list, activity votes and ideas in this Google Sheet.
// Paste this into Extensions > Apps Script, replacing whatever is there.

const FAMILIES = ['gonzalez', 'rodriguez', 'polanco'];
const SHEETS = {
  Items: ['id', 'name', 'qty', 'who', 'done', 'updated'],
  Votes: ['family', 'activities', 'updated'],
  Ideas: ['id', 'name', 'updated']
};
const MAX_ROWS = 300;

function sheet_(name) {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let sh = book.getSheetByName(name);
  if (!sh) {
    sh = book.insertSheet(name);
    const h = SHEETS[name];
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold');
    sh.setFrozenRows(1);
    // Plain text, so an entry starting with "=" is never treated as a formula.
    sh.getRange(1, 1, sh.getMaxRows(), h.length).setNumberFormat('@');
  }
  return sh;
}

function rows_(name) {
  const sh = sheet_(name), h = SHEETS[name], last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, h.length).getValues().map(function (r) {
    const o = {};
    h.forEach(function (k, i) { o[k] = r[i]; });
    return o;
  });
}

function find_(name, key) {
  const sh = sheet_(name), last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === key) return i + 2;
  return -1;
}

function upsert_(name, key, values) {
  const sh = sheet_(name), row = find_(name, key);
  if (row > 0) {
    sh.getRange(row, 1, 1, values.length).setValues([values]);
  } else {
    if (sh.getLastRow() - 1 >= MAX_ROWS) throw new Error('The list is full.');
    sh.getRange(sh.getLastRow() + 1, 1, 1, values.length).setNumberFormat('@').setValues([values]);
  }
}

function remove_(name, key) {
  const row = find_(name, key);
  if (row > 0) sheet_(name).deleteRow(row);
}

function clean_(v, max) { return String(v == null ? '' : v).trim().slice(0, max); }

function state_() {
  return {
    ok: true,
    items: rows_('Items'),
    votes: rows_('Votes').map(function (v) {
      let list = [];
      try { list = JSON.parse(v.activities) || []; } catch (e) {}
      return { family: v.family, activities: list };
    }),
    ideas: rows_('Ideas')
  };
}

function reply_(body) {
  return ContentService.createTextOutput(JSON.stringify(body)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() { return reply_(state_()); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const r = JSON.parse(e.postData.contents);
    const now = new Date().toISOString();
    const id = clean_(r.id, 40);
    const needsId = ['saveItem', 'deleteItem', 'addIdea', 'deleteIdea'].indexOf(r.action) >= 0;
    if (needsId && !/^[a-z0-9-]+$/i.test(id)) return reply_({ ok: false, error: 'Bad id.' });

    if (r.action === 'saveItem') {
      const name = clean_(r.name, 80);
      const who = clean_(r.who, 20);
      if (!name) return reply_({ ok: false, error: 'Enter an item.' });
      if (who && FAMILIES.indexOf(who) < 0) return reply_({ ok: false, error: 'Unknown family.' });
      upsert_('Items', id, [id, name, clean_(r.qty, 30), who, r.done ? 'yes' : '', now]);
    } else if (r.action === 'deleteItem') {
      remove_('Items', id);
    } else if (r.action === 'setVotes') {
      const fam = clean_(r.family, 20);
      if (FAMILIES.indexOf(fam) < 0) return reply_({ ok: false, error: 'Unknown family.' });
      const list = (Array.isArray(r.activities) ? r.activities : []).slice(0, 40).map(function (a) { return clean_(a, 60); }).filter(String);
      upsert_('Votes', fam, [fam, JSON.stringify(list), now]);
    } else if (r.action === 'addIdea') {
      const name = clean_(r.name, 60);
      if (!name) return reply_({ ok: false, error: 'Enter an activity.' });
      upsert_('Ideas', id, [id, name, now]);
    } else if (r.action === 'deleteIdea') {
      remove_('Ideas', id);
    } else {
      return reply_({ ok: false, error: 'Unknown action.' });
    }
    return reply_(state_());
  } catch (err) {
    return reply_({ ok: false, error: err && err.message === 'The list is full.' ? err.message : 'The list is busy. Try again.' });
  } finally {
    lock.releaseLock();
  }
}
