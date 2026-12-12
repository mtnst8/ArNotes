/* ---------------- batch actions & tag management ----------------
 * Sheet changes happen immediately; each Doc's first line ("Notebook: … | Tags: …")
 * is refreshed through a small queue so big batches stay fast.
 */

function notesTable_() {
  var sh = ss_().getSheetByName('Notes');
  var vals = sh.getDataRange().getValues();
  vals.shift();
  return { sh: sh, rows: vals };
}

function col_(name) { return NOTE_COLS.indexOf(name); }

function splitTags_(s) { return s ? String(s).split(TAG_SEP).filter(String) : []; }

function ensureTags_(names) {
  var known = {}; readTable_('Tags').forEach(function (t) { known[t.name] = 1; });
  var add = names.filter(function (t) { return t && !known[t]; }).map(function (t) { return [t, '']; });
  if (add.length) { var sh = ss_().getSheetByName('Tags'); sh.getRange(sh.getLastRow() + 1, 1, add.length, 2).setValues(add); }
}

/**
 * ch: { addTags:[], removeTags:[], notebook:'Inbox'|'Cabinet', starred:true|false }
 * Returns the updated notes (id, tags, notebook, starred, updated).
 */
function api_batchUpdate(ids, ch) {
  var want = {}; ids.forEach(function (id) { want[id] = 1; });
  if (ch.addTags && ch.addTags.length) ensureTags_(ch.addTags);
  var t = notesTable_(), now = new Date(), out = [], queue = [];
  t.rows.forEach(function (r, i) {
    var id = r[col_('id')]; if (!want[id]) return;
    var tags = splitTags_(r[col_('tags')]), before = r[col_('tags')] + '|' + r[col_('notebook')];
    (ch.removeTags || []).forEach(function (x) { tags = tags.filter(function (g) { return g !== x; }); });
    (ch.addTags || []).forEach(function (x) { if (tags.indexOf(x) < 0) tags.push(x); });
    r[col_('tags')] = tags.join(TAG_SEP);
    if (ch.notebook && !(ch.notebook === 'Cabinet' && !tags.length)) r[col_('notebook')] = ch.notebook;   // Cabinet needs at least one tag
    if (ch.starred !== undefined && ch.starred !== null) {
      r[col_('starred')] = !!ch.starred;
      if (r[col_('source')] !== 'link') { try { DriveApp.getFileById(r[col_('docId')]).setStarred(!!ch.starred); } catch (e) {} }
    }
    r[col_('updated')] = now;
    t.sh.getRange(i + 2, 1, 1, NOTE_COLS.length).setValues([r]);
    if (r[col_('tags')] + '|' + r[col_('notebook')] !== before && r[col_('source')] !== 'link') queue.push(r[col_('docId')]);
    out.push({ id: id, tags: tags, notebook: r[col_('notebook')], starred: r[col_('starred')] === true, updated: now.toISOString() });
  });
  queueHeaders_(queue);
  flushHeaders_(15000);
  return out;
}

/** Move notes to Drive trash (recoverable for 30 days) and drop them from the index. */
/* ---------- Trash: deleted notes wait here 30 days (tags and filing kept), then are deleted for good ----------
 * A trashed note keeps its row with notebook "Trash"; the Trash sheet remembers where it was and when it went. */
var TRASH_DAYS_ = 30;
function trashSheet_() {
  var ss = ss_(), sh = ss.getSheetByName('Trash');
  if (!sh) { sh = ss.insertSheet('Trash'); sh.getRange(1, 1, 1, 3).setValues([['id', 'from', 'at']]).setFontWeight('bold'); sh.setFrozenRows(1); try { sh.hideSheet(); } catch (e) {} }
  return sh;
}
function trashInfo_() {
  var sh = trashSheet_(), v = sh.getDataRange().getValues(), m = {}; v.shift();
  v.forEach(function (r, i) { if (r[0]) m[String(r[0])] = { row: i + 2, from: String(r[1] || 'Inbox'), at: r[2] instanceof Date ? r[2] : new Date(r[2] || Date.now()) }; });
  return { sh: sh, m: m };
}
/** Delete notes: they go to the Trash. */
function api_batchTrash(ids) {
  var want = {}; (ids || []).forEach(function (id) { want[id] = 1; });
  var t = notesTable_(), nb = col_('notebook'), info = trashInfo_(), now = new Date(), add = [], n = 0;
  t.rows.forEach(function (r, i) {
    var id = r[col_('id')]; if (!want[id] || r[nb] === 'Trash') return;
    if (!info.m[id]) add.push([id, r[nb] || 'Inbox', now]);
    t.sh.getRange(i + 2, nb + 1).setValue('Trash'); n++;
  });
  if (add.length) info.sh.getRange(info.sh.getLastRow() + 1, 1, add.length, 3).setValues(add);
  return n;
}
/** Put notes back where they were. */
function api_trashRestore(ids) {
  var want = {}; (ids || []).forEach(function (id) { want[id] = 1; });
  var t = notesTable_(), nb = col_('notebook'), info = trashInfo_(), rows = [], n = 0;
  t.rows.forEach(function (r, i) {
    var id = r[col_('id')]; if (!want[id] || r[nb] !== 'Trash') return;
    t.sh.getRange(i + 2, nb + 1).setValue((info.m[id] && info.m[id].from) || 'Inbox'); n++;
    if (info.m[id]) rows.push(info.m[id].row);
  });
  rows.sort(function (a, b) { return b - a; }).forEach(function (r) { info.sh.deleteRow(r); });
  return n;
}
/** What's in the Trash: [{id, from, at}] (the notes themselves come with the app's normal list). */
function api_trashList() {
  var info = trashInfo_(), out = [];
  readTable_('Notes', true).forEach(function (n) { if (n.notebook === 'Trash') { var x = info.m[n.id]; out.push({ id: n.id, from: x ? x.from : 'Inbox', at: (x ? x.at : new Date()).toISOString() }); } });
  return { days: TRASH_DAYS_, items: out };
}
/** Delete notes in the Trash for good (their Docs go to Google Drive's trash). */
function api_trashPurge(ids) {
  var inTrash = {}; readTable_('Notes', true).forEach(function (n) { if (n.notebook === 'Trash') inTrash[n.id] = 1; });
  ids = (ids || []).filter(function (id) { return inTrash[id]; }); if (!ids.length) return 0;
  var n = purgeNotes_(ids), info = trashInfo_(), want = {}; ids.forEach(function (id) { want[id] = 1; });
  Object.keys(info.m).filter(function (id) { return want[id]; }).map(function (id) { return info.m[id].row; }).sort(function (a, b) { return b - a; }).forEach(function (r) { info.sh.deleteRow(r); });
  return n;
}
function api_trashEmpty() { return api_trashPurge(readTable_('Notes', true).filter(function (n) { return n.notebook === 'Trash'; }).map(function (n) { return n.id; })); }
/** Notes in the Trash longer than 30 days are deleted for good (checked at most once a day). */
function purgeOldTrash_() {
  var p = props_(), day = Utilities.formatDate(new Date(), 'UTC', 'yyyy-MM-dd'); if (p.getProperty('trashSweep') === day) return 0;
  p.setProperty('trashSweep', day);
  var cut = Date.now() - TRASH_DAYS_ * 864e5, info = trashInfo_();
  var old = Object.keys(info.m).filter(function (id) { return info.m[id].at.getTime() < cut; });
  return old.length ? api_trashPurge(old) : 0;
}
/** Delete notes for good: the Doc and attachments only these notes use go to Google Drive's trash; the row goes. */
function purgeNotes_(ids) {
  var want = {}; ids.forEach(function (id) { want[id] = 1; });
  var t = notesTable_(), del = [];
  t.rows.forEach(function (r, i) { if (want[r[col_('id')]]) del.push({ row: i + 2, docId: r[col_('docId')], link: r[col_('source')] === 'link' || r[col_('source')] === 'shared' }); });   // a friend's note is only taken off your list
  // attachments used only by these notes go to trash too
  var attSh = ss_().getSheetByName('Attachments'), att = attSh.getDataRange().getValues(); att.shift();
  var refs = {}; att.forEach(function (a) { if (a[1]) refs[a[1]] = (refs[a[1]] || 0) + (want[a[0]] ? 0 : 1); });
  att.forEach(function (a) { if (want[a[0]] && a[1] && !refs[a[1]] && a[5] !== 'link') { try { DriveApp.getFileById(a[1]).setTrashed(true); } catch (e) {} refs[a[1]] = 1; } });
  for (var k = att.length - 1; k >= 0; k--) if (want[att[k][0]]) attSh.deleteRow(k + 2);
  del.sort(function (a, b) { return b.row - a.row; }).forEach(function (d) {
    if (!d.link) { try { DriveApp.getFileById(d.docId).setTrashed(true); } catch (e) {} }   // linked file stays put
    t.sh.deleteRow(d.row);
  });
  return del.length;
}

/* ---- tag management ---- */

/** Tag order (Tags sheet column C): at the top level a number = pinned to the top in that order; under a parent = manual order. Blank = alphabetical after. */
function tagSheetOrder_() { var sh = ss_().getSheetByName('Tags'); if (String(sh.getRange(1, 3).getValue()) !== 'order') sh.getRange(1, 3).setValue('order').setFontWeight('bold'); return sh; }
function api_tagOrder(parent, names) {
  parent = String(parent || ''); var pos = {}; (names || []).forEach(function (n, i) { pos[String(n)] = i + 1; });
  var sh = tagSheetOrder_(), n = sh.getLastRow() - 1; if (n < 1) return true;
  var v = sh.getRange(2, 1, n, 3).getValues();
  sh.getRange(2, 3, n, 1).setValues(v.map(function (r) { return [String(r[1] || '') === parent ? (pos[String(r[0])] || '') : r[2]]; }));
  return true;
}
/** The tags ArNotes makes for Google accounts (not to be mixed up with tags that happen to start with @). */
function acctTags_() { var s = {}, m = accountMap_(); Object.keys(m).forEach(function (e) { if (m[e]) s[m[e]] = 1; }); return s; }

function api_renameTag(oldName, newName) {
  newName = String(newName || '').trim(); if (!newName || newName === oldName) return false;
  var tagSh = ss_().getSheetByName('Tags'), tags = tagSh.getDataRange().getValues();
  var exists = tags.some(function (r) { return String(r[0]) === newName; });   // existing name = merge
  for (var i = tags.length - 1; i >= 1; i--) {
    if (String(tags[i][1]) === oldName) tagSh.getRange(i + 1, 2).setValue(newName);       // children follow
    if (String(tags[i][0]) === oldName) { if (exists) tagSh.deleteRow(i + 1); else tagSh.getRange(i + 1, 1).setValue(newName); }
  }
  retagNotes_(function (tg) { var out = []; tg.forEach(function (g) { g = g === oldName ? newName : g; if (out.indexOf(g) < 0) out.push(g); }); return out; });
  tagRenamed_(oldName, newName);
  return true;
}

function api_moveTag(name, parent) {
  if (name === parent) return false;
  var tagSh = ss_().getSheetByName('Tags'), tags = tagSh.getDataRange().getValues();
  // refuse to move a tag under its own descendant
  var p = parent, guard = 0, parentOf = {}; tags.forEach(function (r) { parentOf[String(r[0])] = String(r[1]); });
  while (p && guard++ < 20) { if (p === name) throw new Error('Cannot move a tag inside itself'); p = parentOf[p]; }
  for (var i = 1; i < tags.length; i++) if (String(tags[i][0]) === name) { tagSh.getRange(i + 1, 2, 1, 2).setValues([[parent || '', '']]); return true; }   // a new parent: its old place in the order no longer applies
  tagSh.appendRow([name, parent || '']);
  return true;
}

/** Delete a tag: removed from all notes; its sub-tags move up to its parent. */
function api_deleteTag(name) {
  var tagSh = ss_().getSheetByName('Tags'), tags = tagSh.getDataRange().getValues(), parent = '';
  tags.forEach(function (r) { if (String(r[0]) === name) parent = String(r[1]); });
  for (var i = tags.length - 1; i >= 1; i--) {
    if (String(tags[i][1]) === name) tagSh.getRange(i + 1, 2).setValue(parent);
    if (String(tags[i][0]) === name) tagSh.deleteRow(i + 1);
  }
  retagNotes_(function (tg) { return tg.filter(function (g) { return g !== name; }); });
  tagDeleted_(name);
  return true;
}

function retagNotes_(fn) {
  var t = notesTable_(), queue = [];
  t.rows.forEach(function (r, i) {
    var before = splitTags_(r[col_('tags')]), after = fn(before.slice());
    if (after.join(TAG_SEP) !== before.join(TAG_SEP)) {
      t.sh.getRange(i + 2, col_('tags') + 1).setValue(after.join(TAG_SEP));
      queue.push(r[col_('docId')]);
    }
  });
  queueHeaders_(queue);
  flushHeaders_(10000);
}

/* ---- Doc first-line refresh queue ---- */

function queueHeaders_(docIds) {
  if (!docIds.length) return;
  var p = props_(), q = (p.getProperty('headerQueue') || '').split(',').filter(String);
  docIds.forEach(function (d) { if (q.indexOf(d) < 0) q.push(d); });
  p.setProperty('headerQueue', q.join(','));
}

function flushHeaders_(budgetMs) {
  var lock = LockService.getUserLock();
  if (!lock.tryLock(100)) return 0;
  try {
    var p = props_(), q = (p.getProperty('headerQueue') || '').split(',').filter(String);
    if (!q.length) return 0;
    var byDoc = {}; notesTable_().rows.forEach(function (r) { byDoc[r[col_('docId')]] = r; });
    var start = Date.now(), done = 0;
    while (q.length && Date.now() - start < budgetMs) {
      var d = q.shift(), r = byDoc[d];
      if (r && r[col_('source')] !== 'link' && r[col_('source')] !== 'shared') {   // never write into a linked file or a friend's note
        try {
          var doc = DocumentApp.openById(d), body = doc.getBody(), first = body.getChild(0);
          var line = headerLine_(r[col_('notebook')], splitTags_(r[col_('tags')]));
          if (first.getType() === DocumentApp.ElementType.PARAGRAPH && /^Notebook:/.test(first.asParagraph().getText())) first.asParagraph().setText(line);
          else body.insertParagraph(0, line);
          doc.saveAndClose();
        } catch (e) {}
      }
      done++;
    }
    p.setProperty('headerQueue', q.join(','));
    return q.length;
  } finally { lock.releaseLock(); }
}

/** One-time fix: store tag names as plain text so names like "2018" aren't turned into numbers. */
function fixTextFormats() {
  ['Tags', 'Notes'].forEach(function (nm) {
    var sh = ss_().getSheetByName(nm), cols = nm === 'Tags' ? [1, 2] : [col_('tags') + 1];
    cols.forEach(function (c) {
      var rg = sh.getRange(1, c, sh.getMaxRows(), 1), v = rg.getValues().map(function (r) { return [r[0] === '' ? '' : String(r[0])]; });
      rg.setNumberFormat('@').setValues(v);
    });
  });
  return 'ok';
}

/** One-time: move Cabinet notes that have no tags back to the Inbox. */
function moveUntaggedCabinetToInbox() {
  var t = notesTable_(), ids = [];
  t.rows.forEach(function (r) { if (String(r[col_('notebook')]) === 'Cabinet' && !splitTags_(r[col_('tags')]).length) ids.push(r[col_('id')]); });
  if (ids.length) api_batchUpdate(ids, { notebook: 'Inbox' });
  Logger.log('Moved ' + ids.length + ' untagged Cabinet notes to the Inbox');
  return ids.length;
}

/** Called by the app in the background; returns how many Doc header lines are still waiting. */
function api_flushHeaders() { return flushHeaders_(20000); }

/* ---------------- Drop folder & file upload ----------------
 * Anything put in ArNotes/Drop becomes an Inbox note:
 *   Google Doc            → becomes the note itself
 *   Word / text / HTML    → converted to a Doc note (original kept as an attachment)
 *   anything else         → a note named after the file, with the file attached (images shown inline)
 *   a sub-folder          → ONE note named after the folder, with every file in it attached
 * processDrop runs every 15 minutes (installDropTrigger), and right away after an in-app upload.
 */

var CONVERTIBLE_ = {
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document': 1, 'application/msword': 1,
  'application/rtf': 1, 'text/rtf': 1, 'application/vnd.oasis.opendocument.text': 1, 'text/plain': 1, 'text/html': 1, 'text/markdown': 1
};

function dropFolder_() {
  var p = props_(), root = DriveApp.getFolderById(p.getProperty('rootId'));
  var f = getOrCreateFolder_(p.getProperty('dropId'), 'Drop', root);
  p.setProperty('dropId', f.getId());
  return f;
}

/** Run once: creates ArNotes/Drop and the 15-minute check. */
function installDropTrigger() {
  var f = dropFolder_();
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'processDrop') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('processDrop').timeBased().everyMinutes(15).create();
  Logger.log('Drop folder ready: ' + f.getUrl());
  return f.getUrl();
}

function processDrop() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return [];
  try { warmCode_(); } catch (e) {}
  var made = [], start = Date.now();
  try {
    var drop = dropFolder_();
    var fi = drop.getFiles();
    while (fi.hasNext() && Date.now() - start < 240000) {
      var f = fi.next();
      try { made.push(noteFromFile_(f)); } catch (e) { Logger.log('Drop failed for ' + f.getName() + ': ' + e); }
    }
    var di = drop.getFolders();
    while (di.hasNext() && Date.now() - start < 240000) {
      var d = di.next();
      try { var r = noteFromFolder_(d); if (r) made.push(r); } catch (e) { Logger.log('Drop failed for folder ' + d.getName() + ': ' + e); }
    }
    try { made = made.concat(processLinks_(start)); } catch (e) { Logger.log('Links: ' + e); }
    try { syncPhotos_(Date.now() - 60000); } catch (e) { Logger.log('Photos: ' + e); }
    try { photoIdDedupe_(); } catch (e) {}
    try { if (Date.now() - start < 200000) processMail_(Date.now(), 40000); } catch (e) { Logger.log('Mail: ' + e); }
    try { scanQueue_(90000); } catch (e) { Logger.log('Scan: ' + e); }
    try { licenceDaily_(); } catch (e) { Logger.log('Licence: ' + e); }
    try { if (Date.now() - start < 170000) backupDaily_(); } catch (e) { Logger.log('Backup: ' + e); }
    try { buildReceiptReport_(); } catch (e) { Logger.log('Receipt report: ' + e); }
    try { if (Date.now() - start < 230000) geoWork_(Date.now(), 45000); } catch (e) { Logger.log('Geo: ' + e); }
    try { if (Date.now() - start < 250000) photoDedupe_(40000); } catch (e) { Logger.log('Dedupe: ' + e); }
    try { if (Date.now() - start < 260000) incomingShares_(true); } catch (e) { Logger.log('Shared with me: ' + e); }
    try { if (Date.now() - start < 270000) shareSync_(null, 25000, true); } catch (e) { Logger.log('Sharing: ' + e); }
  } finally { lock.releaseLock(); }
  try { flushHeaders_(5000); } catch (e) {}
  return made;
}

function baseName_(name) { return String(name).replace(/\.[A-Za-z0-9]{1,5}$/, '') || 'Untitled Note'; }

function addNoteRow_(title, docId, nAtt) {
  var now = new Date(), id = Utilities.getUuid();
  var n = { id: id, title: title, notebook: 'Inbox', tags: '', created: now, updated: now, docId: docId, starred: false, source: 'drop', sourceUrl: '', author: '', attachments: nAtt || 0 };
  ss_().getSheetByName('Notes').appendRow(noteToRow_(n));
  return { id: id, title: title, notebook: 'Inbox', tags: [], created: now.toISOString(), updated: now.toISOString(), docId: docId, starred: false, att: nAtt || 0, sourceUrl: '' };
}

function attachFile_(noteId, f) {
  var p = props_();
  f.moveTo(DriveApp.getFolderById(p.getProperty('attId')));
  ss_().getSheetByName('Attachments').appendRow([noteId, f.getId(), f.getName(), f.getMimeType(), f.getSize(), '']);
}

/** Adds a file to an open Doc body. Photos show as a picture: the phone's preview if one came with it, else the
 *  original (jpeg/png/gif Docs will take), else Drive's resized copy, with a link to the original under it.
 *  Anything else (or a photo none of those work for) becomes a 📎 link. */
function appendFileToBody_(body, f, preview) {
  var mime = f.getMimeType();
  if (/^image\//.test(mime)) {
    if (!preview && /^image\/(jpeg|png|gif)$/.test(mime) && f.getSize() <= MAX_INLINE_BYTES) {
      try { inlineImg_(body.appendParagraph(''), f.getBlob()); return; } catch (e) {}
    }
    var b = preview || thumbBlob_(f.getId(), 3);
    if (b) {
      try {
        inlineImg_(body.appendParagraph(''), b);
        body.appendParagraph('Original photo: ').appendText(f.getName()).setLinkUrl(f.getUrl());
        return;
      } catch (e) {}
    }
  }
  body.appendParagraph('📎 ' + f.getName()).setLinkUrl(f.getUrl());
}
/** Picture sizes in notes: fits in a 520 px box, so a tall phone photo still leaves room to write under it. */
var NOTE_IMG_ = 520;
function inlineImg_(par, blob, maxW, maxH) {
  var img = par.appendInlineImage(blob), w = img.getWidth(), h = img.getHeight();
  maxW = maxW || NOTE_IMG_; maxH = maxH || maxW;
  var k = Math.min(1, maxW / w, maxH / h);
  if (k < 1) img.setWidth(Math.round(w * k)).setHeight(Math.round(h * k));
  return img;
}
/** Typed in ArNotes: add text to the end of a note (works on any phone, no Google Docs app needed). */
function api_addText(id, text) {
  text = String(text || '').replace(/\r/g, ''); if (!text.trim()) return { ok: false };
  var n = readTable_('Notes').filter(function (x) { return x.id === id; })[0];
  if (!n) throw new Error('Note not found');
  if (n.source === 'sheet') throw new Error('This note is a spreadsheet: open it to add to it');
  if (n.source === 'link') throw new Error('This is a linked Drive file: add text in the original');
  if (n.source === 'shared') throw new Error('This note belongs to a friend: open it to change it');
  var doc = DocumentApp.openById(n.docId), body = doc.getBody();
  text.split('\n').forEach(function (line) { body.appendParagraph(line); });
  doc.saveAndClose();
  return api_updateNote(id, {});
}
/** Drive's resized copy of a picture (1600 px). Fresh uploads can take a few seconds to get one, so it retries. */
function thumbBlob_(fileId, tries) {
  var h = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
  for (var i = 0; i < (tries || 1); i++) {
    if (i) Utilities.sleep(2000);
    try {
      var m = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(fileId) + '?fields=thumbnailLink&supportsAllDrives=true', { headers: h, muteHttpExceptions: true });
      var t = m.getResponseCode() === 200 ? JSON.parse(m.getContentText()).thumbnailLink : '';
      if (!t) continue;
      var r = UrlFetchApp.fetch(String(t).replace(/=s\d+$/, '=s1600'), { headers: h, muteHttpExceptions: true });
      if (r.getResponseCode() === 200) return r.getBlob().setName('photo.jpg');
    } catch (e) {}
  }
  return null;
}
/** Notes that got a 📎 link instead of their photo: put the picture in, keep a link to the original. Returns how many. */
function api_inlinePhotos(noteId) {
  var n = readTable_('Notes').filter(function (x) { return x.id === noteId; })[0];
  if (!n || !n.docId) return 0;
  var doc; try { doc = DocumentApp.openById(n.docId); } catch (e) { return 0; }
  var body = doc.getBody(), fixed = 0;
  for (var i = body.getNumChildren() - 1; i >= 0; i--) {
    var el = body.getChild(i); if (el.getType() !== DocumentApp.ElementType.PARAGRAPH) continue;
    var par = el.asParagraph(), txt = par.getText(); if (txt.indexOf('📎') !== 0) continue;
    var url = par.getLinkUrl() || (par.editAsText().getLinkUrl(txt.length - 1)) || '';
    var m = String(url).match(/\/d\/([A-Za-z0-9_-]{20,})|[?&]id=([A-Za-z0-9_-]{20,})/); if (!m) continue;
    var id = m[1] || m[2], f; try { f = DriveApp.getFileById(id); } catch (e) { continue; }
    if (!/^image\//.test(f.getMimeType())) continue;
    var b = null;
    if (/^image\/(jpeg|png|gif)$/.test(f.getMimeType()) && f.getSize() <= 4 * 1024 * 1024) b = f.getBlob();
    var ok = false;
    if (b) { try { inlineImg_(body.insertParagraph(i, ''), b); ok = true; } catch (e) {} }
    if (!ok) { b = thumbBlob_(id, 2); if (b) { try { inlineImg_(body.insertParagraph(i, ''), b); ok = true; } catch (e) {} } }
    if (!ok) continue;
    var lp = body.getChild(i + 1).asParagraph();
    lp.setText('Original photo: ' + f.getName()); lp.setLinkUrl(null); lp.editAsText().setLinkUrl(16, lp.getText().length - 1, f.getUrl());
    fixed++;
  }
  doc.saveAndClose();
  return fixed;
}

function newNoteDoc_(title) {
  var doc = DocumentApp.create(title);
  doc.getBody().getChild(0).asParagraph().setText(headerLine_('Inbox', []));
  DriveApp.getFileById(doc.getId()).moveTo(DriveApp.getFolderById(props_().getProperty('notesId')));
  return doc;
}

function convertToDoc_(f, title) {
  var res = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + f.getId() + '/copy?fields=id', {
    method: 'post', contentType: 'application/json',
    payload: JSON.stringify({ name: title, mimeType: 'application/vnd.google-apps.document', parents: [props_().getProperty('notesId')] }),
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('Convert failed (' + res.getResponseCode() + '): ' + res.getContentText().slice(0, 200));
  return JSON.parse(res.getContentText()).id;
}

function noteFromFile_(f, preview) {
  var fid = f.getId(), att = ss_().getSheetByName('Attachments').getDataRange().getValues();
  for (var k = 1; k < att.length; k++) if (att[k][1] === fid) {            // already a note (e.g. the Drop check and an upload raced): return that note
    var had = readTable_('Notes', true).filter(function (x) { return x.id === att[k][0]; })[0];
    if (had) return { id: had.id, title: had.title, notebook: had.notebook, tags: splitTags_(had.tags), created: new Date(had.created).toISOString(), updated: new Date(had.updated).toISOString(), docId: had.docId, starred: !!had.starred, att: +had.attachments || 1, sourceUrl: had.sourceUrl || '', dup: true };
  }
  var mime = f.getMimeType(), title = baseName_(f.getName());
  if (mime === MimeType.GOOGLE_DOCS) {
    f.moveTo(DriveApp.getFolderById(props_().getProperty('notesId')));
    var d = DocumentApp.openById(f.getId()); d.getBody().insertParagraph(0, headerLine_('Inbox', [])); d.saveAndClose();
    return addNoteRow_(f.getName(), f.getId(), 0);
  }
  if (CONVERTIBLE_[mime]) {
    var docId = convertToDoc_(f, title);
    var d2 = DocumentApp.openById(docId); d2.getBody().insertParagraph(0, headerLine_('Inbox', [])); d2.saveAndClose();
    var n = addNoteRow_(title, docId, 1);
    attachFile_(n.id, f);
    return n;
  }
  var doc = newNoteDoc_(title);
  appendFileToBody_(doc.getBody(), f, preview);
  doc.saveAndClose();
  var n2 = addNoteRow_(title, doc.getId(), 1);
  attachFile_(n2.id, f);
  return n2;
}

function noteFromFolder_(d) {
  var files = [], it = d.getFiles(); while (it.hasNext()) files.push(it.next());
  if (!files.length) { if (!d.getFolders().hasNext()) d.setTrashed(true); return null; }
  var doc = newNoteDoc_(d.getName()), body = doc.getBody();
  files.forEach(function (f) { appendFileToBody_(body, f); });
  doc.saveAndClose();
  var n = addNoteRow_(d.getName(), doc.getId(), files.length);
  files.forEach(function (f) { attachFile_(n.id, f); });
  if (!d.getFiles().hasNext() && !d.getFolders().hasNext()) d.setTrashed(true);
  return n;
}

/** In-app upload: one file per call (base64). Saved with the attachments and made into a note right away. */
function api_uploadFile(name, mime, b64, previewB64) {
  var t0 = Date.now(), bytes = Utilities.base64Decode(b64), blob = Utilities.newBlob(bytes, mime || 'application/octet-stream', name);
  var key = 'up:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, bytes));
  var seen = recentUpload_(key); if (seen) return seen;           // the same file sent again (a phone resending after the app was paused): no second note
  var f = DriveApp.getFolderById(props_().getProperty('attId')).createFile(blob);   // not the Drop folder: its 15-minute check would make a second note of it
  var pv = previewB64 ? Utilities.newBlob(Utilities.base64Decode(previewB64), 'image/jpeg', 'preview.jpg') : null;
  var t1 = Date.now(), lock = LockService.getScriptLock(); lock.waitLock(30000);
  var t2 = Date.now();
  try {
    seen = recentUpload_(key); if (seen) { try { f.setTrashed(true); } catch (e) {} return seen; }   // its twin finished while this one waited
    var n = noteFromFile_(f, pv);
    try { CacheService.getScriptCache().put(key, JSON.stringify(n), 1800); } catch (e) {}
    n._ms = { save: t1 - t0, lock: t2 - t1, note: Date.now() - t2 }; return n;
  } finally { lock.releaseLock(); }
}
/** The note made from the same file in the last 30 minutes, if it is still there (not deleted). */
function recentUpload_(key) {
  var c = null; try { c = CacheService.getScriptCache().get(key); } catch (e) {}
  if (!c) return null;
  var n = JSON.parse(c), live = readTable_('Notes').some(function (x) { return x.id === n.id; });
  if (!live) return null;
  n.dup = true; return n;
}

/** Timings of the last thing shared from a phone (for finding slow steps). */
function api_logShare(t) { props_().setProperty('lastShare', JSON.stringify({ at: new Date().toISOString(), t: t }).slice(0, 8000)); return true; }
function api_lastShare() { return JSON.parse(props_().getProperty('lastShare') || 'null'); }

function api_dropFolderUrl() { return dropFolder_().getUrl(); }

/** One-time: trash the uploaded "ArNote-import" working folder in Drive (restorable 30 days). */
function trashImportFolder() {
  var it = DriveApp.getFoldersByName('ArNote-import'), n = 0;
  var attId = props_().getProperty('attId'), rootId = props_().getProperty('rootId');
  while (it.hasNext()) {
    var f = it.next(); if (f.isTrashed() || f.getId() === attId || f.getId() === rootId) continue;
    // safety: only trash it if nothing ArNotes uses lives inside (no sub-folders, no files besides the import list)
    var subs = f.getFolders(), full = false; while (subs.hasNext()) { var s = subs.next(); if (s.getFiles().hasNext() || s.getFolders().hasNext()) full = true; }
    if (full) { Logger.log('Skipped (a sub-folder still has files): ' + f.getUrl()); continue; }
    var fi = f.getFiles(), ok = true; while (fi.hasNext()) { if (!/notes\.jsonl$/i.test(fi.next().getName())) ok = false; }
    if (!ok) { Logger.log('Skipped (has other files): ' + f.getUrl()); continue; }
    f.setTrashed(true); n++;
  }
  Logger.log('Trashed ' + n + ' ArNote-import folder(s)');
  return n;
}


/* ---- Home screen extras: scratch pad + pinned note ---- */
function api_homeExtras() { var p = props_(); return { scratch: p.getProperty('scratch') || '', pinned: p.getProperty('pinnedNote') || '' }; }
function api_setScratch(text) { props_().setProperty('scratch', String(text || '').slice(0, 8500)); return true; }
function api_setPinned(id) { if (id) props_().setProperty('pinnedNote', String(id)); else props_().deleteProperty('pinnedNote'); return true; }

/* ---- Merge notes ----
 * ids[0] is the note that survives (keeps its Doc, created date and notebook).
 * The others' bodies are appended to it under a heading with their title, their tags
 * and attachments are copied over, and they go to the ArNotes Trash (Restore puts them back; gone for good after 30 days).
 */
function api_mergeNotes(ids, title) {
  if (!ids || ids.length < 2) throw new Error('Pick at least two notes to merge');
  var t = notesTable_(), byId = {};
  t.rows.forEach(function (r, i) { byId[r[col_('id')]] = { r: r, row: i + 2 }; });
  ids = ids.filter(function (id) { return byId[id]; });
  if (ids.some(function (id) { return byId[id].r[col_('source')] === 'sheet'; })) throw new Error('Spreadsheet notes can\'t be merged');
  if (ids.length < 2) throw new Error('Notes not found');
  if (ids.some(function (id) { return byId[id].r[col_('source')] === 'link' || byId[id].r[col_('source')] === 'shared'; })) throw new Error('Linked notes and friends\' notes can\'t be merged (that would change the original files).');
  var keep = byId[ids[0]], kr = keep.r;
  var doc = DocumentApp.openById(kr[col_('docId')]), body = doc.getBody();
  var tags = splitTags_(kr[col_('tags')]), starred = kr[col_('starred')] === true, att = +kr[col_('attachments')] || 0;
  var T = DocumentApp.ElementType;
  ids.slice(1).forEach(function (id) {
    var o = byId[id].r;
    splitTags_(o[col_('tags')]).forEach(function (g) { if (tags.indexOf(g) < 0) tags.push(g); });
    if (o[col_('starred')] === true) starred = true;
    att += +o[col_('attachments')] || 0;
    body.appendHorizontalRule();
    body.appendParagraph(String(o[col_('title')])).setHeading(DocumentApp.ParagraphHeading.HEADING2);
    try {
      var src = DocumentApp.openById(o[col_('docId')]).getBody();
      for (var k = 0; k < src.getNumChildren(); k++) {
        var el = src.getChild(k), ty = el.getType();
        if (k === 0 && ty === T.PARAGRAPH && /^Notebook:/.test(el.asParagraph().getText())) continue;   // skip the header line
        try {
          if (ty === T.PARAGRAPH) body.appendParagraph(el.copy().asParagraph());
          else if (ty === T.LIST_ITEM) body.appendListItem(el.copy().asListItem());
          else if (ty === T.TABLE) body.appendTable(el.copy().asTable());
          else if (ty === T.PAGE_BREAK) body.appendPageBreak();
        } catch (e) {}
      }
    } catch (e) { body.appendParagraph('(could not copy this note\'s text)'); }
  });
  if (title && String(title).trim()) {
    kr[col_('title')] = String(title).trim();
    try { DriveApp.getFileById(kr[col_('docId')]).setName(kr[col_('title')]); } catch (e) {}
  }
  var first = body.getChild(0);
  var line = headerLine_(kr[col_('notebook')], tags);
  if (first.getType() === T.PARAGRAPH && /^Notebook:/.test(first.asParagraph().getText())) first.asParagraph().setText(line);
  doc.saveAndClose();
  // attachments follow the merged note
  var attSh = ss_().getSheetByName('Attachments'), av = attSh.getDataRange().getValues();
  var others = {}; ids.slice(1).forEach(function (id) { others[id] = 1; });
  var copies = [];   // copied, not moved: a merged-away note restored from the Trash still has its attachments
  for (var a = 1; a < av.length; a++) if (others[av[a][0]]) { var cp = av[a].slice(); cp[0] = ids[0]; copies.push(cp); }
  if (copies.length) attSh.getRange(attSh.getLastRow() + 1, 1, copies.length, copies[0].length).setValues(copies);
  var now = new Date();
  kr[col_('tags')] = tags.join(TAG_SEP); kr[col_('starred')] = starred; kr[col_('attachments')] = att; kr[col_('updated')] = now;
  t.sh.getRange(keep.row, 1, 1, NOTE_COLS.length).setValues([kr]);
  if (starred) { try { DriveApp.getFileById(kr[col_('docId')]).setStarred(true); } catch (e) {} }
  // the merged-away notes go to the ArNotes Trash (Restore brings them back; deleted for good after 30 days)
  api_batchTrash(ids.slice(1));
  return { id: ids[0], title: String(kr[col_('title')]), tags: tags, starred: starred, att: att, updated: now.toISOString() };
}

/* ---------------- JSON API for the installable ArNotes app ----------------
 * The app (served from GitHub Pages) POSTs {k: key, fn: 'api_x', a: [args]} as plain text.
 * Every call must carry this server's private key (Script Property 'apiKey').
 * Run apiSetup() once in the editor: it creates the key and logs the pairing link.
 */
var APP_URL = 'https://mtnst8.github.io/ArNotes/';

function doPost(e) {
  var out;
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (typeof req.s === 'string' && req.s) {   // read-only share link (see Share section)
      out = { ok: true, result: shareDispatch_(req.s, String(req.fn || ''), Array.isArray(req.a) ? req.a : []) };
      return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
    }
    if (req.inv === 'doc') {                          // setup steps / getting-started guide (public how-to text)
      out = { ok: true, result: isLicenceServer_() ? adminDocPublic_(String(req.kind || '')) : null };
      return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
    }
    if (req.inv === 'get' || req.inv === 'accept') {   // the invite page (public; only answers a valid invite token)
      out = { ok: true, result: isLicenceServer_() ? inviteReq_(req) : null };
      return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
    }
    if (req.lic === 'code') {                      // a copy on the list fetching the released code
      out = { ok: true, result: isLicenceServer_() ? releaseFor_(req) : null };
      return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
    }
    if (req.lic === 'check') {                     // another ArNotes checking in with Brian's (no key: it only says yes/no)
      out = { ok: true, result: isLicenceServer_() ? licCheck_(req) : { ok: false, reason: 'not a licence server' } };
      return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
    }
    var key = props_().getProperty('apiKey');
    if (!key || typeof req.k !== 'string' || req.k !== key) throw new Error('Not authorized: this device needs to be paired again');
    var fn = String(req.fn || '');
    if (fn !== 'api_appInfo' && !licenceState_().ok) throw new Error('ArNotes access has ended for this account. Your notes and photos are still in your Google Drive.');
    if (!/^api_[A-Za-z0-9]+$/.test(fn) || typeof globalThis[fn] !== 'function') throw new Error('Unknown action: ' + fn);
    out = { ok: true, result: globalThis[fn].apply(null, Array.isArray(req.a) ? req.a : []) };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** Run once from the editor. Creates the private key (if missing) and logs the pairing link. */
function apiSetup() {
  var p = props_(), key = p.getProperty('apiKey');
  if (!key) {
    key = Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid() + Date.now())).replace(/=+$/, '');
    p.setProperty('apiKey', key);
  }
  Logger.log('Private key: ' + key);
  Logger.log('Next: Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone), copy the Web app URL, then open ' + APP_URL +
    ' and choose "Or enter server address and key".');
  return 'ok';
}

/** Change the key (all paired devices must pair again). */
function apiRotateKey() { props_().deleteProperty('apiKey'); return apiSetup(); }

function pairingLink_(serverUrl, key) {
  return APP_URL + '#pair=' + Utilities.base64EncodeWebSafe(serverUrl + '|' + key).replace(/=+$/, '');
}

/** Basic facts the app needs (no hard-coded IDs in the app, so other people can run their own server). */
function api_appInfo(dev) {
  var drop = null; try { drop = dropFolder_().getUrl(); } catch (e) {}
  var link = null; try { link = linkFolder_().getUrl(); } catch (e) {}
  noteUsed_(); try { noteDevice_(dev); } catch (e) {}
  var p = props_(), own = isLicenceServer_(), notes = []; if (!own) { try { notes = JSON.parse(p.getProperty('releaseNotes') || '[]'); } catch (e) {} }
  return { user: Session.getEffectiveUser().getEmail(), dropUrl: drop, linkUrl: link, version: 2, build: ARNOTE_BUILD, licence: licenceState_(),
    release: +p.getProperty(own ? 'releaseN' : 'releaseInstalled') || 0, notes: notes };
}

/** Which kinds of device open this ArNotes (e.g. "iPhone app", "Windows"), so Brian can see who has it on their phone.
 * Only the kind of device and the day last seen; a new kind is reported to Brian's list straight away. */
function noteDevice_(dev) {
  dev = String(dev || '').replace(/[^A-Za-z ]/g, '').slice(0, 20); if (!dev) return;
  var p = props_(), d = {}; try { d = JSON.parse(p.getProperty('devices') || '{}'); } catch (e) {}
  var isNew = !d[dev], t = today_(); if (d[dev] === t) return;
  d[dev] = t; p.setProperty('devices', JSON.stringify(d));
  if (isNew && !isLicenceServer_()) { try { licenceCheck_(); } catch (e) {} }
}
function devicesText_() {
  var d = {}; try { d = JSON.parse(props_().getProperty('devices') || '{}'); } catch (e) {}
  return Object.keys(d).sort(function (a, b) { return d[b] < d[a] ? -1 : d[b] > d[a] ? 1 : 0; }).join(', ');
}

/* ---------------- People using ArNotes (licence) ----------------
 * Brian's own ArNotes (this script ID) is the licence server and keeps the "Users" sheet.
 * Every other copy checks in once a day with its owner's email, an install id, its build and the last day the app was opened —
 * nothing else (no notes, tags or photos). Someone removed (or never added) gets ok:false and their app shows
 * "access ended"; their notes and photos in their own Drive are never touched. */
var ARNOTE_BUILD = 59;
var LICENCE_SCRIPT_ID = '1NmFRd6lH63u-JBeTJfg0IyMZtDJj6jxw8WNfbOdh_TSTuOpVZ5JJ2s4B';
var LICENCE_URL = 'https://script.google.com/macros/s/AKfycbyFPAGYJE1bVycoBv8QamFeUHuBjbCAhogOM8mSU7vn20CVO_Ex1XJYfRy7f7lZES-_Kg/exec';
var USER_COLS = ['email', 'name', 'status', 'plan', 'added', 'lastUsed', 'lastCheckin', 'build', 'install', 'note', 'contact', 'invite', 'invited', 'accepted', 'devices'];
var TEMPLATE_COPY_URL = 'https://docs.google.com/spreadsheets/d/1U4jJdCdPe7nZbzf2oSH7BCsAdAevRlnWYheZxxoFUTk/copy';
function isLicenceServer_() { return ScriptApp.getScriptId() === LICENCE_SCRIPT_ID; }
function today_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function noteUsed_() { var p = props_(), d = today_(); if (p.getProperty('lastUsed') !== d) p.setProperty('lastUsed', d); }
function usersSheet_() {
  if (!isLicenceServer_()) throw new Error('Only the owner can manage people');
  var sh = ensureSheet_('Users', USER_COLS);
  if (sh.getLastColumn() < USER_COLS.length) sh.getRange(1, 1, 1, USER_COLS.length).setValues([USER_COLS]).setFontWeight('bold');
  return sh;
}
function userRows_() {
  var sh = usersSheet_(), n = sh.getLastRow() - 1, tz = Session.getScriptTimeZone(); if (n < 1) return { sh: sh, rows: [] };
  var d = function (x) { return x instanceof Date ? Utilities.formatDate(x, tz, 'yyyy-MM-dd') : String(x || ''); };
  return { sh: sh, rows: sh.getRange(2, 1, n, USER_COLS.length).getValues().map(function (r, i) {
    var o = { row: i + 2 }; USER_COLS.forEach(function (c, j) { o[c] = /^(added|lastUsed|lastCheckin|invited|accepted)$/.test(c) ? d(r[j]) : String(r[j] === null ? '' : r[j]); }); o.email = o.email.toLowerCase(); return o; }) };
}
function api_users() { return userRows_().rows.map(function (u) { delete u.row; delete u.install; u.invite = u.invite ? 1 : 0; return u; }); }
function api_userAdd(email, name, note) {
  email = String(email || '').trim().toLowerCase(); if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('That isn\'t an email address');
  var t = userRows_(); if (t.rows.some(function (u) { return u.email === email; })) throw new Error(email + ' is already on the list');
  t.sh.appendRow([email, String(name || '').trim().slice(0, 60), 'active', 'free', today_(), '', '', '', '', String(note || '').slice(0, 200), email, '', '', '', '']);
  return api_users();
}
/** ch: {status: 'active'|'removed', name, plan, note} */
function api_userSet(email, ch) {
  email = String(email || '').toLowerCase(); var t = userRows_(), u = t.rows.filter(function (x) { return x.email === email; })[0];
  if (!u) throw new Error('Not on the list'); ch = ch || {};
  if (ch.status !== undefined) t.sh.getRange(u.row, 3).setValue(ch.status === 'removed' ? 'removed' : 'active');
  if (ch.name !== undefined) t.sh.getRange(u.row, 2).setValue(String(ch.name).slice(0, 60));
  if (ch.plan !== undefined) t.sh.getRange(u.row, 4).setValue(String(ch.plan).slice(0, 20));
  if (ch.note !== undefined) t.sh.getRange(u.row, 10).setValue(String(ch.note).slice(0, 200));
  return api_users();
}
/** Take someone off the list entirely (typos, test entries). To stop someone using ArNotes, set them to removed instead — that keeps the record. */
function api_userDelete(email) {
  email = String(email || '').toLowerCase(); var t = userRows_(), u = t.rows.filter(function (x) { return x.email === email; })[0];
  if (u) t.sh.deleteRow(u.row);
  return api_users();
}
/* ---------- Brian's editable notes: invite email, setup steps, getting started, release notes ----------
 * Each is an ordinary ArNotes note in the Cabinet; ArNotes reads it when it's needed, so edits take effect right away. */
var STEPS_DEFAULT_HTML_ = '<p>Follow these once. Your notes and photos stay in your own Google Drive.</p>' +
  '<h2>On a computer (about 10 minutes)</h2><ol>' +
  '<li>Be signed in to Google as {account}. (If you use several Google accounts, sign out of the others or use a private window.) Then open {copy link} and click <b>Make a copy</b>.</li>' +
  '<li>In your copy, wait a few seconds for the <b>ArNotes</b> menu at the top (refresh the page if it doesn\'t appear), then choose <b>ArNotes → Set up ArNotes</b>.</li>' +
  '<li>Google asks for permission: choose {account}. If you see <i>Google hasn\'t verified this app</i>, click <b>Advanced → Go to ArNotes</b>, then <b>Allow</b>. (It\'s "unverified" only because it\'s a private app, not one from an app store. What each permission is for is explained under <i>Before you start</i> above.)</li>' +
  '<li>When it says ArNotes is set up: <b>Extensions → Apps Script</b>, then <b>Deploy</b> (blue button, top right) <b>→ New deployment →</b> the gear <b>→ Web app</b>. Set <b>Execute as: Me</b> and <b>Who has access: Anyone</b>, click <b>Deploy</b>, allow the permissions, then click <b>Copy</b> under <i>Web app URL</i>. ("Anyone" only lets your phone reach your ArNotes; it still needs your private pairing link.)</li>' +
  '<li>Back in the spreadsheet: <b>ArNotes → Open the app</b>, paste the address, and click <b>Get my pairing link</b>. Click <b>Open ArNotes here</b> to start, and <b>email the pairing link to yourself</b> for your phone. Keep it private: it\'s the key to your notes.</li></ol>' +
  '<h2>iPhone</h2><p>Open the pairing link from your email in <b>Safari</b> (or Chrome), tap <b>Share</b> (the square with the arrow) <b>→ Add to Home Screen</b>. ArNotes is now an app on your phone.</p>' +
  '<p>To send photos from your gallery or a text: iPhone doesn\'t let web apps appear in the Share menu, so tap <b>Share → Mail</b> and send them to your ArNotes email address. You\'ll find it in ArNotes under <b>Settings → Getting things in → Email to ArNotes</b>; if your phone sends from a different address, allow that address there too. Or open ArNotes and add photos from there.</p>' +
  '<h2>Android</h2><p>Open the pairing link from your email in <b>Chrome</b>, tap the <b>⋮</b> menu <b>→ Install app</b> (or <b>Add to Home screen</b>). ArNotes is now an app on your phone.</p>' +
  '<p>Then in your gallery or a text, tap <b>Share → ArNotes</b> to send photos straight in.</p>' +
  '<h2>No smartphone</h2><p>Use the pairing link on any computer or tablet. If you get a smartphone later, come back to this page.</p>';
var GUIDE_DEFAULT_HTML_ = '<p>ArNotes works like a mailbox and a filing cabinet: new things land in your <b>Inbox</b>, you give them a tag or two, and they go to the <b>Cabinet</b>, where you can always find them.</p>' +
  '<h2>1. Get things in</h2><ul>' +
  '<li><b>Write a note:</b> tap <b>+ Note</b>. A note that is just a web link gets the page\'s title, a short description and its picture.</li>' +
  '<li><b>Photos and files:</b> in the Inbox, tap <b>+ Add files</b> (on a computer you can also drag files onto ArNotes). On Android, use <b>Share → ArNotes</b> from your gallery or a text, then choose <b>Make notes</b> (a note for each) or <b>Add to Photos</b> (your gallery).</li>' +
  '<li><b>Web pages and bookmarks, from an Android phone:</b> in Chrome open the page, tap <b>⋮ → Share → ArNotes</b>. It lands in your Inbox with its title, description and picture.</li>' +
  '<li><b>Web pages and bookmarks, from a computer:</b> once, go to <b>Settings → Getting things in → Save to ArNotes button</b> and drag the <b>📌 Save to ArNotes</b> button to your bookmarks bar (<b>Ctrl+Shift+B</b> shows the bar; do this in each Chrome profile you use). Then on any page click <b>Save to ArNotes</b>. Select some text on the page first and it\'s saved with it.</li>' +
  '<li><b>Email:</b> forward any email to your ArNotes address (<b>Settings → Getting things in → Email to ArNotes</b>). An email that is just a link becomes a web-page note. On iPhone this is also how to send photos, texts and web pages: <b>Share → Mail</b>.</li>' +
  '<li><b>Receipts and business cards:</b> photos of them are read and tagged for you, ready to check in the Inbox.</li>' +
  '<li><b>Check for new</b> in the Inbox brings in new emails and Drive files right away; otherwise ArNotes checks every 15 minutes.</li></ul>' +
  '<h2>2. Wrangle what\'s already in Google Drive</h2><ul>' +
  '<li>Leave it where it is. In the Inbox choose <b>🔗 Link Drive files</b> and pick files or whole folders. ArNotes lists them with your notes without moving or copying anything.</li>' +
  '<li>Then wrangle them with tags, like any note, and drill down to them by tag instead of digging through folders.</li>' +
  '<li>New files that land in a linked folder show up in your Inbox to wrangle. Manage linked folders under <b>Settings → Getting things in → Linked Drive folders</b>.</li></ul>' +
  '<h2>3. Tag and file</h2><ul>' +
  '<li>Open a note in your <b>Inbox</b> and add tags. Tags are grouped under <b>Who</b>, <b>What</b>, <b>When</b> and <b>Where</b>; add your own under any of them in <b>Tags</b>. To make a new tag while tagging, type its name and choose <b>Create…</b>, then pick where it goes in the tag tree (it starts at the top) and press <b>Create here</b>.</li>' +
  '<li>Then file it to the <b>Cabinet</b>. To tag several notes at once, tick their checkboxes and choose <b>Tags…</b> While notes are ticked, the single-note buttons are greyed out so changes go to all of them.</li></ul>' +
  '<h2>4. Find things</h2><ul>' +
  '<li><b>Home</b> shows your Tasks, newest notes, Inbox and more in boxes. Drag a box by its title to move it (on a phone, press and hold the title, then drag). Each device keeps its own layout; <b>Reset box layout</b> puts it back.</li>' +
  '<li><b>Search</b> (top left) looks through titles and text. Hover over it or click it (on a phone, tap it) to see your recent searches, the notes you opened lately and what just came in.</li>' +
  '<li><b>Tags</b> lets you drill down: tap a tag, then a tag inside it.</li>' +
  '<li><b>Tag as you write:</b> in <b>＋ Note</b>, press <b>🏷 Add tags</b> under the title. <b>Save → Inbox</b> as usual, or <b>Save → Cabinet</b> to file it straight away.</li>' +
  '<li><b>Edit in the Inbox:</b> click (or tap) into a note\'s text in the Inbox preview and it opens for editing, same as <b>✏️ Edit</b>. Press <b>✓ Done editing</b> when you\'re finished.</li>' +
  '<li><b>Merge:</b> tick two or more notes and press <b>Merge</b>. The top note in the list is kept (use ↑ to choose); the others\' text is added to it under their titles, with their tags and attachments. The others go to <b>Trash</b>, so <b>↩ Restore</b> brings them back if you change your mind.</li>' +
  '<li><b>Bookmark</b> a note (★) to keep it in <b>Shortcuts</b>.</li>' +
  '<li><b>Trash:</b> deleted notes wait in <b>Trash</b> (left menu) for 30 days with their tags. Tick them and press <b>↩ Restore</b> to put them back where they were, or <b>Delete forever</b>; <b>Empty trash</b> clears it.</li>' +
  '<li><b>ArNotes Friends:</b> share a note with friends who use ArNotes with <b>👥 Share</b> on the note (or tick several), or a whole tag from its ⋯ menu (notes you tag later are shared too). View only is the default (they can\'t download, print or copy); choose Edit to work on it together. Notes shared with you show up in <b>Shared with me</b> on Home, under <b>ArNotes Friends › their name</b>. Stop sharing any time from the same 👥 Share box or Settings → Sharing & people.</li>' +
  '<li><b>Places:</b> in Google Maps (or Apple Maps, Waze, MapQuest) tap <b>Share → ArNotes</b> on a place or dropped pin. You get a place note: 📍 name and address, a small map, <b>Open in Maps</b>, tagged Where.</li>' +
  '<li><b>From an AI chat:</b> copy an answer from Claude, ChatGPT or Gemini and paste it into <b>＋ Note</b> (or share it to ArNotes): headings, bold, lists and tables come through as real formatting. On a computer you can also select the answer and click <b>📌 Save to ArNotes</b>.</li>' +
  '<li><b>Editing on a phone:</b> press <b>✏️ Edit</b> and the note opens in ArNotes\' own editor: change the text, with bold, italic, headings and lists, then <b>Save</b>. Pictures and tables stay as they are (shown as grey boxes); to change those, use <b>Edit in Google Docs</b>.</li>' +
  '<li><b>Spreadsheets:</b> for quick math, lists and logs, press <b>＋ Note</b> → <b>▦ Spreadsheet</b>. It makes a blank Google Sheet that is a note like any other (tags, Inbox, Cabinet, search, Tasks). Edit it right in ArNotes on a computer; on a phone it opens in the Google Sheets app.</li>' +
  '<li><b>Tasks:</b> put any note on your to-do list with <b>☑ Add to Tasks</b> (on the note, its preview, or the selection bar for several). A photo too: <b>☑ Add to Tasks</b> in the photo viewer or the Photos selection bar makes a task with the photo in it. In the <b>Tasks</b> box on Home, type a task and press Enter (or <b>＋ Add task</b>); the line clears for the next one. Click a task to open it for editing. Any note tagged <b>Tasks</b> (When › Now › Tasks) shows there too. Tick the ones you\'ve done and press <b>✓ Completed</b> to move them to When › Completed, press <b>🗑 Delete task</b> to send them to the trash (Undo brings them back), or tap a task\'s tag to move it to another When tag. ArNotes starts you with a <b>Welcome to ArNotes</b> note and three how-to tasks (install, getting started, how to use), and each update adds a <b>What\'s new</b> task.</li></ul>' +
  '<h2>5. Edit, add to and share notes</h2><ul>' +
  '<li><b>✏️ Edit:</b> in the Inbox preview or on the note page, opens the note for editing right in ArNotes (it is a Google Doc; changes save by themselves). Press <b>Done</b> when finished. On a phone, <b>Edit in Google Docs</b> opens the Docs app.</li>' +
  '<li><b>＋ Add text:</b> type a few lines and they go at the end of the note, with no Google Docs needed. Handy on a phone, or to write under a photo.</li>' +
  '<li><b>✉ Send:</b> emails one note, or several ticked notes, to anyone from your own Gmail. The text and pictures are in the email, with a PDF attached. Start typing a name to pick someone you have emailed.</li>' +
  '<li><b>To text a note from your phone:</b> in the Send box choose <b>Share as PDF</b>, then pick Messages.</li>' +
  '<li><b>🖨 Print</b> and <b>⇩ Download</b> (PDF) are on the note page and in the Inbox preview.</li></ul>' +
  '<h2>6. Photos</h2><ul><li><b>Photos</b> is one gallery for all your pictures: browse by tag, or by place on the map.</li>' +
  '<li><b>📝 Note with this photo</b> starts a note with the picture in it, ready to write about. Tick several photos for <b>Note with these photos</b>.</li>' +
  '<li>A photo that was mistaken for a document? <b>📷 Just a photo</b> removes the note and puts the photo back in Photos.</li>' +
  '<li>A business card ArNotes didn\'t spot? Tick the photo (or open it) and press <b>👤 Business card</b>, or press <b>👤 It\'s a business card</b> on a note. ArNotes reads it, names the note for the person and business, and tags it <b>Business Card</b>.</li>' +
  '<li>Download photos and videos as the original files; on a phone, <b>Save to phone</b> puts them in your camera roll.</li></ul>' +
  '<h2>7. Receipts</h2><ul><li>Give each receipt a <b>Job</b> and an <b>Expense category</b>. <b>Receipts</b> shows them by job and category, billed or not, and prints a clean report.</li><li>Billed to the customer? Tick the box in the <b>Billed</b> column of the Receipts table, or on the receipt\'s preview. No need to open the receipt.</li></ul>' +
  '<h2>8. Get help from AI</h2><ul><li>Tick the notes you want help with (or open one) and choose <b>Export for AI</b>. You get one file (or text to paste) that Claude, ChatGPT or Gemini can read.</li></ul>' +
  '<h2>9. Privacy and permissions</h2><ul><li>ArNotes runs in your own Google account; your notes, photos and email never go to anyone else. <b>Settings → Help & backup → Permissions & privacy</b> explains, in plain words, each permission Google asked you for and how to remove ArNotes\' access if you ever want to.</li></ul>' +
  '<p>Your notes are Google Docs in the <b>ArNotes</b> folder of your Google Drive, and a backup is made every day. See this guide again any time under <b>Settings → Help & backup → Getting started</b>.</p>';
var RELEASES_DEFAULT_ = ['Next release',
  '- What\'s new: after each update, ArNotes shows you what changed, once (like this).',
  '- Getting started: a short guide to ArNotes, under Settings → Help & backup → Getting started.',
  '- Getting started explains wrangling what you already keep in Google Drive: leave it there and tag it in ArNotes.',
  '- Permissions & privacy: Settings → Help & backup explains, in plain words, each permission Google asked for when you set up ArNotes.',
  '- Export for AI: tick some notes and choose Export for AI to get one file that Claude, ChatGPT or Gemini can read, so an AI can help with them.', '',
  'Release 7 · Oct 26, 2026', '- Your ArNotes tells its owner which kinds of device it is used on (for example iPhone or Windows), so setup help can be pointed at the right phone. Nothing else about your devices is shared.', '',
  'Release 6 · Oct 26, 2026', '- "Open the app" in the spreadsheet: the address box fits the window.', '',
  'Release 5 · Oct 26, 2026', '- ArNotes repairs itself if an update ever arrives damaged.', '- The ArNotes menu in the spreadsheet always shows Open the app.', '',
  'Release 4 · Oct 26, 2026', '- "Open the app" asks once for your web app address and checks it, so your pairing link always works.', '',
  'Release 3 · Oct 26, 2026', '- First automatic update test.', '',
  'Release 2 · Oct 26, 2026', '- Clearer setup wording.', '',
  'Release 1 · Oct 26, 2026', '- First release for friends and family.'].join('\n');
var ADMIN_NOTES_ = {
  invite: { prop: 'inviteNoteId', title: 'ArNotes invite email' },
  steps: { prop: 'stepsNoteId', title: 'ArNotes setup steps', html: function () { return STEPS_DEFAULT_HTML_; } },
  guide: { prop: 'guideNoteId', title: 'ArNotes getting started', html: function () { return GUIDE_DEFAULT_HTML_; } },
  releases: { prop: 'releasesNoteId', title: 'ArNotes release notes' }
};
/** Owner: the note for one of these (made from the default the first time). */
function api_adminNote(kind) {
  if (!isLicenceServer_()) throw new Error('Only the owner can edit this');
  var a = ADMIN_NOTES_[kind]; if (!a) throw new Error('Unknown note');
  var p = props_(), id = p.getProperty(a.prop);
  if (id) { try { findNoteRow_(id); return { id: id }; } catch (e) {} }
  var n = a.html ? createHtmlNote_(a.title, a.html()) : api_createNote(a.title, kind === 'invite' ? INVITE_DEFAULT_ : RELEASES_DEFAULT_, []);
  try { api_updateNote(n.id, { notebook: 'Cabinet' }); } catch (e) {}
  p.setProperty(a.prop, n.id);
  return { id: n.id };
}
function api_inviteNote() { return api_adminNote('invite'); }
/** A note made from HTML (Drive converts it to a formatted Google Doc), registered like api_createNote. */
/** Replace a Doc's contents (below its Notebook line) with HTML, converted by Google Docs. */
function replaceDocFromHtml_(docId, html) {
  var b = 'arnote' + Date.now(), meta = { name: 'ArNotes temp', mimeType: 'application/vnd.google-apps.document' };
  var body = '--' + b + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + JSON.stringify(meta) + '\r\n--' + b +
    '\r\nContent-Type: text/html; charset=UTF-8\r\n\r\n<html><body>' + html + '</body></html>\r\n--' + b + '--';
  var r = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart', { method: 'post', contentType: 'multipart/related; boundary=' + b,
    payload: Utilities.newBlob(body).getBytes(), headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (r.getResponseCode() >= 300) throw new Error('Could not convert the text (' + r.getResponseCode() + ')');
  var tmpId = JSON.parse(r.getContentText()).id, T = DocumentApp.ElementType;
  try {
    var src = DocumentApp.openById(tmpId).getBody(), doc = DocumentApp.openById(docId), dst = doc.getBody();
    var first = dst.getChild(0), head = first.getType() === T.PARAGRAPH && /^Notebook:/.test(first.asParagraph().getText()) ? first.asParagraph().getText() : '';
    dst.clear();
    var p0 = dst.getChild(0).asParagraph(); p0.setText(head || '');
    for (var i = 0; i < src.getNumChildren(); i++) {
      var el = src.getChild(i).copy(), ty = el.getType();
      if (ty === T.PARAGRAPH) dst.appendParagraph(el.asParagraph()); else if (ty === T.LIST_ITEM) dst.appendListItem(el.asListItem()); else if (ty === T.TABLE) dst.appendTable(el.asTable());
    }
    if (!head) dst.removeChild(dst.getChild(0));
    doc.saveAndClose();
  } finally { try { DriveApp.getFileById(tmpId).setTrashed(true); } catch (e) {} }
}
function createHtmlNote_(title, html) {
  var b = 'arnote' + Date.now(), meta = { name: title, mimeType: 'application/vnd.google-apps.document', parents: [props_().getProperty('notesId')] };
  var body = '--' + b + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + JSON.stringify(meta) + '\r\n--' + b +
    '\r\nContent-Type: text/html; charset=UTF-8\r\n\r\n<html><body><p>' + headerLine_('Inbox', []) + '</p>' + html + '</body></html>\r\n--' + b + '--';
  var r = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart', { method: 'post', contentType: 'multipart/related; boundary=' + b,
    payload: Utilities.newBlob(body).getBytes(), headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (r.getResponseCode() >= 300) throw new Error('Could not create the note (' + r.getResponseCode() + ')');
  var docId = JSON.parse(r.getContentText()).id, now = new Date(), id = Utilities.getUuid();
  ss_().getSheetByName('Notes').appendRow(noteToRow_({ id: id, title: title, notebook: 'Inbox', tags: '', created: now, updated: now, docId: docId, starred: false, source: 'arenote', sourceUrl: '', author: '', attachments: 0 }));
  return { id: id, docId: docId };
}
function adminDocId_(kind) {
  var id = props_().getProperty(ADMIN_NOTES_[kind].prop); if (!id) return null;
  try { return ss_().getSheetByName('Notes').getRange(findNoteRow_(id), NOTE_COLS.indexOf('docId') + 1).getValue(); } catch (e) { return null; }
}
/** A note as safe, simple HTML for a public page: headings, paragraphs, lists, bold/italic, links. Nothing else survives. */
function cleanDocHtml_(docId) {
  var r = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + docId + '/export?mimeType=text/html', { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) return '';
  return cleanHtml_(r.getContentText('UTF-8'));
}
function cleanHtml_(h) {
  var css = (h.match(/<style[^>]*>([\s\S]*?)<\/style>/i) || [])[1] || '', fmt = {};
  css.replace(/\.(c\d+)\{([^}]*)\}/g, function (m, c, d) { fmt[c] = { b: /font-weight:\s*(700|bold)/.test(d), i: /font-style:\s*italic/.test(d) }; return m; });
  var body = (h.match(/<body[^>]*>([\s\S]*)<\/body>/i) || [])[1] || h;
  body = body.replace(/<(script|style|title|head)\b[\s\S]*?<\/\1>/gi, '');
  body = body.replace(/<p\b[^>]*>(?:(?!<\/p>)[\s\S])*?Notebook:(?:(?!<\/p>)[\s\S])*?<\/p>/, '');      // ArNotes' header line
  var out = [], stack = [];
  body.replace(/<(\/?)([a-zA-Z0-9]+)([^>]*)>|([^<]+)/g, function (m, close, tag, attrs, text) {
    if (text !== undefined) { out.push(text); return m; }
    tag = tag.toLowerCase();
    if (tag === 'span') {
      if (close) { out.push(stack.pop() || ''); return m; }
      var cls = ((attrs.match(/class="([^"]*)"/) || [])[1] || '').split(/\s+/), b = false, it = false;
      cls.forEach(function (c) { if (fmt[c]) { b = b || fmt[c].b; it = it || fmt[c].i; } });
      var sty = (attrs.match(/style="([^"]*)"/) || [])[1] || ''; if (/font-weight:\s*(700|bold)/.test(sty)) b = true; if (/font-style:\s*italic/.test(sty)) it = true;
      out.push((b ? '<b>' : '') + (it ? '<i>' : '')); stack.push((it ? '</i>' : '') + (b ? '</b>' : '')); return m;
    }
    if (/^(p|br|ol|ul|li|h1|h2|h3|h4|b|i|strong|em)$/.test(tag)) {
      var extra = !close && tag === 'ol' ? ((attrs.match(/start="(\d+)"/) || [])[0] || '') : '';
      out.push('<' + close + tag + (extra ? ' ' + extra : '') + '>'); return m;
    }
    if (tag === 'a') {
      if (close) { out.push('</a>'); return m; }
      var href = ((attrs.match(/href="([^"]*)"/) || [])[1] || '').replace(/&amp;/g, '&');
      var q = href.match(/^https:\/\/www\.google\.com\/url\?q=([^&]+)/); if (q) href = decodeURIComponent(q[1]);
      out.push(/^https?:\/\//.test(href) ? '<a href="' + href.replace(/"/g, '&quot;') + '" target="_blank" rel="noopener">' : '<a>'); return m;
    }
    return m;                                       // any other tag is dropped, its text kept
  });
  return out.join('').replace(/<p>\s*<\/p>/g, '').replace(/<(b|i)>\s*<\/\1>/g, '').trim();
}
/** Public (no key): the setup steps (split into sections by heading) or the getting-started guide. */
function adminDocPublic_(kind) {
  if (kind !== 'steps' && kind !== 'guide') return null;
  var cache = CacheService.getScriptCache(), key = 'adm_' + kind, hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  var docId = adminDocId_(kind), html = docId ? cleanDocHtml_(docId) : '';
  if (!html) html = ADMIN_NOTES_[kind].html();
  var res = { html: html };
  if (kind === 'steps') {
    var parts = html.split(/(?=<h[1-4]>)/), secs = [];
    parts.forEach(function (s) { var m = s.match(/^<h[1-4]>([\s\S]*?)<\/h[1-4]>/); secs.push({ title: m ? m[1].replace(/<[^>]+>/g, '').trim() : '', html: s }); });
    res.sections = secs;
  }
  try { cache.put(key, JSON.stringify(res), 120); } catch (e) {}
  return res;
}

/** Owner (used by Claude for wording fixes): exact-text replacements in one of these notes, and/or lines added under "Next release".
 * edits = { replace: [[find, with], …], next: ['- line', …] }. Returns how many replacements were made. */
function api_adminEdit(kind, edits) {
  if (!isLicenceServer_()) throw new Error('Only the owner can edit this');
  api_adminNote(kind); edits = edits || {};
  if (edits.rebuild) {                 // replace the note's text with the built-in version (used when the guide is brought up to date)
    var def = ADMIN_NOTES_[kind] && ADMIN_NOTES_[kind].html ? ADMIN_NOTES_[kind].html() : ''; if (!def) throw new Error('No built-in text for ' + kind);
    replaceDocFromHtml_(adminDocId_(kind), def);
    try { CacheService.getScriptCache().remove('adm_' + kind); } catch (e) {}
    return { rebuilt: true };
  }
  var doc = DocumentApp.openById(adminDocId_(kind)), body = doc.getBody(), done = 0;
  var rx = function (x) { return String(x).replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); };
  (edits.replace || []).forEach(function (r) {
    var n = body.getText().split(String(r[0])).length - 1;
    if (n) { body.replaceText(rx(r[0]), String(r[1]).replace(/\$/g, '$$$$')); done += n; }
  });
  if (edits.next && edits.next.length && kind === 'releases') {
    var kids = body.getNumChildren(), at = -1;
    for (var i = 0; i < kids; i++) { var c = body.getChild(i); if (c.getType() === DocumentApp.ElementType.PARAGRAPH && /^\s*Next release\s*$/i.test(c.asParagraph().getText())) { at = i; break; } }
    if (at < 0) { body.insertParagraph(1, 'Next release'); at = 1; }
    var pos = at + 1;   // after the existing Next release lines
    while (pos < body.getNumChildren()) { var t = body.getChild(pos); if (t.getType() !== DocumentApp.ElementType.PARAGRAPH) break; var tx = t.asParagraph().getText(); if (/^\s*Release\s+\d+/i.test(tx) || !tx.trim()) break; pos++; }
    edits.next.forEach(function (l, k) { body.insertParagraph(pos + k, String(l)).setHeading(DocumentApp.ParagraphHeading.NORMAL); });
  }
  doc.saveAndClose();
  try { CacheService.getScriptCache().remove('adm_' + kind); } catch (e) {}
  return { replaced: done };
}
/* ---------- Release notes: "Next release" lines become the release's What's new ---------- */
function releasesText_() {
  var docId = adminDocId_('releases'); if (!docId) return RELEASES_DEFAULT_;
  try { return DocumentApp.openById(docId).getBody().getText().replace(/\r/g, '').replace(/^\s*Notebook:[^\n]*\n?/, ''); } catch (e) { return RELEASES_DEFAULT_; }
}
/** {draft, history:[{n, title, text}]} */
function parseReleases_(t) {
  var lines = t.split('\n'), draft = [], hist = [], cur = null, inNext = false;
  lines.forEach(function (l) {
    var m = l.match(/^\s*Release\s+(\d+)\b(.*)$/i);
    if (/^\s*Next release\s*$/i.test(l)) { inNext = true; cur = null; return; }
    if (m) { inNext = false; cur = { n: +m[1], title: l.trim(), lines: [] }; hist.push(cur); return; }
    if (inNext) draft.push(l); else if (cur) cur.lines.push(l);
  });
  var clean = function (a) { return a.join('\n').replace(/^\s+|\s+$/g, ''); };
  return { draft: clean(draft), history: hist.map(function (h) { return { n: h.n, title: h.title, text: clean(h.lines) }; }) };
}
/** After a release: the draft moves under "Release N · date"; "Next release" starts empty. */
function rotateReleases_(n, note) {
  api_adminNote('releases');
  var r = parseReleases_(releasesText_());
  var title = 'Release ' + n + ' · ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMM d, yyyy');
  r.history = r.history.filter(function (h) { return h.n !== n; });
  r.history.unshift({ n: n, title: title, text: String(note || '').trim() });
  writeReleasesDoc_('', r.history);
  return r.history.slice(0, 12);
}
/** Rewrite the release-notes note: header line, "Next release" + draft lines, then each release. (Docs won't delete a section's last
 * paragraph, so the body is cleared and rebuilt rather than pruned.) */
function writeReleasesDoc_(draft, history) {
  var doc = DocumentApp.openById(adminDocId_('releases')), body = doc.getBody(), H = DocumentApp.ParagraphHeading;
  body.clear();
  body.getChild(0).asParagraph().setText(headerLine_('Cabinet', [])); body.getChild(0).asParagraph().setHeading(H.NORMAL);
  body.appendParagraph('Next release').setHeading(H.HEADING2);
  String(draft || '').split('\n').filter(function (l) { return l.trim(); }).forEach(function (l) { body.appendParagraph(l).setHeading(H.NORMAL); });
  body.appendParagraph('').setHeading(H.NORMAL);
  history.forEach(function (h) {
    body.appendParagraph(h.title).setHeading(H.HEADING3);
    String(h.text || '').split('\n').forEach(function (l) { body.appendParagraph(l).setHeading(H.NORMAL); });
    body.appendParagraph('').setHeading(H.NORMAL);
  });
  doc.saveAndClose();
}
/** Owner: rebuild the release history from the last published release (it carries the notes of the last 12 releases). */
function api_releasesRepair() {
  if (!isLicenceServer_()) throw new Error('Only the owner can do this');
  var rel = JSON.parse(DriveApp.getFileById(props_().getProperty('releaseFile')).getBlob().getDataAsString());
  var hist = rel.notes || [{ n: rel.n, title: 'Release ' + rel.n, text: rel.note || '' }];
  var known = {}; hist.forEach(function (h) { String(h.text || '').split('\n').forEach(function (l) { if (l.trim()) known[l.trim()] = 1; }); });
  var draft = parseReleases_(releasesText_()).draft.split('\n').filter(function (l) { return l.trim() && !known[l.trim()]; }).join('\n');
  writeReleasesDoc_(draft, hist);
  return { releases: hist.map(function (h) { return h.n; }), draft: draft };
}

/* ---------- Export notes for AI: one Markdown file ---------- */
function api_exportMarkdown(ids) {
  ids = (ids || []).slice(0, 40);
  var notes = readTable_('Notes'), byId = {}; notes.forEach(function (n) { byId[n.id] = n; });
  var atts = readTable_('Attachments'), tok = ScriptApp.getOAuthToken(), tz = Session.getScriptTimeZone();
  var d = function (x) { return x ? Utilities.formatDate(new Date(x), tz, 'yyyy-MM-dd') : ''; };
  return ids.map(function (id) {
    var n = byId[id]; if (!n) return '';
    var out = ['## ' + String(n.title || 'Untitled'), ''];
    var tags = String(n.tags || '').split(TAG_SEP).filter(String);
    out.push('- Tags: ' + (tags.length ? tags.join(', ') : '(none)'));
    out.push('- Notebook: ' + n.notebook);
    out.push('- Created: ' + d(n.created) + (d(n.updated) && d(n.updated) !== d(n.created) ? ' · Updated: ' + d(n.updated) : ''));
    if (n.author) out.push('- From: ' + n.author);
    if (n.sourceUrl) out.push('- Source: ' + n.sourceUrl);
    var a = atts.filter(function (x) { return x.noteId === id; });
    if (a.length) out.push('- Attachments: ' + a.map(function (x) { return '[' + x.filename + '](https://drive.google.com/file/d/' + x.fileId + '/view)'; }).join(', '));
    out.push('');
    var text = '';
    if (n.source === 'sheet') { try { text = sheetMarkdown_(n.docId); } catch (e) { text = '(Could not read this spreadsheet.)'; } }
    if (n.source === 'link') {
      var meta = null; try { meta = driveMeta_(n.docId); } catch (e) {}
      if (meta && meta.mimeType !== 'application/vnd.google-apps.document') text = 'Linked file: [' + meta.name + '](' + (meta.webViewLink || n.sourceUrl) + ')' + (/^image\//.test(meta.mimeType) ? ' (photo)' : '');
    }
    if (!text) {
      var fetch = function (mime) { var r = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + n.docId + '/export?mimeType=' + encodeURIComponent(mime), { headers: { Authorization: 'Bearer ' + tok }, muteHttpExceptions: true }); return r.getResponseCode() === 200 ? r.getContentText('UTF-8') : null; };
      text = fetch('text/markdown') || fetch('text/plain') || '(Could not read this note.)';
      text = text.replace(/^﻿/, '').replace(/^[\s\S]*?Notebook:[^\n]*\n/, function (m) { return m.length < 400 ? '' : m; })
        .replace(/^\[image\d+\]:\s*<?data:[^\n]*$/gm, '').replace(/!\[([^\]]*)\]\[image\d+\]/g, '[picture]').replace(/!\[([^\]]*)\]\(data:[^)]*\)/g, '[picture]').trim();
    }
    out.push(text, '', '---', '');
    return out.join('\n');
  }).join('\n');
}

/* ---------- Invites: Brian types an email and clicks Invite; they confirm their Google account on the invite page ---------- */
function inviteToken_() { return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Date.now())).replace(/=+$/, '').slice(0, 32); }
function api_userInvite(contact, name, noEmail) {
  contact = String(contact || '').trim().toLowerCase(); if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(contact)) throw new Error('That isn\'t an email address');
  var t = userRows_(); if (t.rows.some(function (u) { return u.email === contact || u.contact === contact; })) throw new Error(contact + ' is already on the list (use Resend)');
  var tok = inviteToken_(); name = String(name || '').trim().slice(0, 60);
  t.sh.appendRow([contact, name, 'invited', 'free', today_(), '', '', '', '', '', contact, tok, today_(), '', '']);
  if (!noEmail) inviteEmail_(contact, name, tok);
  return api_users();
}
function api_userResend(email) {
  email = String(email || '').toLowerCase(); var t = userRows_(), u = t.rows.filter(function (x) { return x.email === email; })[0];
  if (!u) throw new Error('Not on the list');
  var tok = u.invite || inviteToken_();
  t.sh.getRange(u.row, 12, 1, 2).setValues([[tok, today_()]]);
  inviteEmail_(u.contact || u.email, u.name, tok);
  return api_users();
}
/* The invite email is an ordinary ArNotes note ("ArNotes invite email", in the Cabinet) that Brian can edit like any note.
 * First line "Subject: …"; {first name}, {invite button} and {from} are filled in when it is sent. */
var INVITE_DEFAULT_ = ['Subject: You\'re invited to ArNotes', '',
  'Hi {first name},', '',
  'You\'re invited to ArNotes, the notes-and-photos app I\'ve been building.', '',
  'What it does:',
  '- Notes, photos, receipts, business cards and documents in one place, organized by tags (Who / What / When / Where to start).',
  '- Everything lives in YOUR own Google Drive. I can\'t see your notes, and nothing is stored anywhere else.',
  '- Photos: one gallery you can drill into by tag or by place on a map.',
  '- Receipts: tag by job and expense category, mark billed / not billed, print a clean report.',
  '- Email in: forward any email (receipts, invoices, anything) to your ArNotes address and it lands in your Inbox to tag.',
  '- Already keep lots in Google Drive? Leave it where it is and wrangle it with tags in ArNotes, so you can drill down to it.',
  '- Works with AI: tick some notes and export them as one Markdown file that Claude, ChatGPT or Gemini can read, so an AI can help you with them.',
  '- Daily backup, and new features show up on their own.', '',
  'Start here (about 10 minutes, best on a computer; you\'ll need a Google account, a free Gmail is fine):',
  '{invite button}', '',
  'Then put it on your phone too. That\'s where it shines: snap a receipt or a business card, or send photos from your gallery or a text, and it\'s filed in seconds. The same link shows the phone steps.', '',
  'Any questions, just reply.'].join('\n');
function inviteText_() {
  var docId = adminDocId_('invite');
  if (docId) { try { var t = DocumentApp.openById(docId).getBody().getText().replace(/^\s*Notebook:[^\n]*\n?/, ''); if (t.trim()) return t; } catch (e) {} }
  return INVITE_DEFAULT_;
}
function inviteEmail_(to, name, tok) {
  var link = APP_URL + '#invite=' + tok, me = Session.getEffectiveUser().getEmail(), first = String(name || '').split(/\s+/)[0];
  var t = inviteText_().replace(/\r/g, ''), subject = 'You\'re invited to ArNotes';
  var m = t.match(/^\s*Subject:\s*(.+)\n?/i); if (m) { subject = m[1].trim(); t = t.slice(m[0].length); }
  t = t.replace(/^\s*\n/, '').replace(/[ \t]*\{first name\}/gi, first ? ' ' + first : '').replace(/\{from\}/gi, me);
  if (!/\{invite button\}/i.test(t)) t += '\n\n{invite button}';
  var esc = function (x) { return String(x).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  var plain = t.replace(/\{invite button\}/gi, link);
  var html = esc(t).replace(/\{invite button\}/gi, '<a href="' + esc(link) + '" style="display:inline-block;background:#2f6f4f;color:#fff;padding:10px 18px;border-radius:8px;text-decoration:none;font-weight:bold">Set up ArNotes</a>').replace(/\n/g, '<br>');
  gmailSend_({ to: to, subject: subject, plain: plain, html: '<div style="font:15px/1.5 sans-serif;max-width:560px">' + html + '</div>', replyTo: me });
}
/** Public (no key): the invite page reads and accepts an invite by its token. Says nothing unless the token matches. */
function inviteReq_(req) {
  var tok = String(req.t || ''); if (!/^[A-Za-z0-9_-]{20,}$/.test(tok)) return null;
  var lock = LockService.getScriptLock(); try { lock.waitLock(10000); } catch (e) {}
  try {
    var t = userRows_(), u = t.rows.filter(function (x) { return x.invite === tok; })[0];
    if (!u || u.status === 'removed') return null;
    if (req.inv === 'accept' && !u.accepted) {
      var acct = String(req.account || '').trim().toLowerCase();
      if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(acct)) throw new Error('That isn\'t an email address');
      if (t.rows.some(function (x) { return x.row !== u.row && x.email === acct; })) throw new Error(acct + ' is already in use for ArNotes');
      t.sh.getRange(u.row, 1).setValue(acct); t.sh.getRange(u.row, 3).setValue('active'); t.sh.getRange(u.row, 14).setValue(today_());
      u.email = acct; u.accepted = today_();
    }
    return { name: u.name, contact: u.contact || u.email, account: u.email, accepted: !!u.accepted, copyUrl: TEMPLATE_COPY_URL, from: Session.getEffectiveUser().getEmail() };
  } finally { try { lock.releaseLock(); } catch (e) {} }
}
function licCheck_(req) {
  var email = String(req.email || '').trim().toLowerCase(); if (!email) return { ok: false, status: 'unknown' };
  var lock = LockService.getScriptLock(); try { lock.waitLock(10000); } catch (e) {}
  try {
    var t = userRows_(), u = t.rows.filter(function (x) { return x.email === email; })[0];
    if (!u) return { ok: false, status: 'unknown' };
    var used = /^\d{4}-\d\d-\d\d$/.test(String(req.lastUsed || '')) ? String(req.lastUsed) : '';
    t.sh.getRange(u.row, 6, 1, 4).setValues([[used && used > u.lastUsed ? used : u.lastUsed, today_(), String(+req.build || ''), String(req.install || '').slice(0, 60)]]);
    if (u.status === 'invited') {                 // set up straight from the invite without the form: that counts as accepting
      u.status = 'active'; t.sh.getRange(u.row, 3).setValue('active'); if (!u.accepted) t.sh.getRange(u.row, 14).setValue(today_());
    }
    if (typeof req.devices === 'string' && req.devices) t.sh.getRange(u.row, 15).setValue(req.devices.slice(0, 120));
    return { ok: u.status === 'active', status: u.status, plan: u.plan, release: +props_().getProperty('releaseN') || 0 };
  } finally { try { lock.releaseLock(); } catch (e) {} }
}
/* ---------- First-time setup of a friend's ArNotes (called by the starter's "Set up ArNotes") ---------- */
var STARTER_TAGS_ = [['Who', '', 1], ['What', '', 2], ['When', '', 3], ['Where', '', 4], ['Receipt', '', 5], ['Business Card', '', 6], ['Document', '', 7], ['Photos', '', 8],
  ['Family', 'Who', ''], ['Friends', 'Who', ''],
  ['Projects', 'What', ''], ['Jobs', 'What', ''], ['Example Job', 'Jobs', ''], ['Vehicles', 'What', ''], ['Equipment', 'What', ''], ['Finances', 'What', ''], ['Taxes', 'What', ''],
  ['Insurance', 'What', ''], ['Manuals & Warranties', 'What', ''], ['Recipes', 'What', ''],
  ['Now', 'When', 1], ['Tasks', 'Now', ''], ['Next', 'When', 2], ['Soon', 'When', 3], ['Later', 'When', 4], ['Someday', 'When', 5], ['Waiting', 'When', 6], ['Completed', 'When', 7],
  ['Home', 'Where', ''], ['Work', 'Where', ''], ['Videos', 'Photos', ''],
  ['Google Drive Accounts', '', ''],
  ['Expense Categories', '', ''], ['Materials', 'Expense Categories', ''], ['Tools & Equipment', 'Expense Categories', ''], ['Fuel', 'Expense Categories', ''], ['Vehicle', 'Expense Categories', ''],
  ['Meals', 'Expense Categories', ''], ['Office', 'Expense Categories', ''], ['Utilities', 'Expense Categories', ''], ['Subcontractors', 'Expense Categories', ''],
  ['Fees & Permits', 'Expense Categories', ''], ['Cash', 'Expense Categories', ''], ['Other', 'Expense Categories', '']];
function arnoteSetupAll_() {
  var p = props_(), ss = SpreadsheetApp.getActiveSpreadsheet();
  p.setProperty('sheetId', ss.getId());
  var tags = ss.getSheetByName('Tags') || ss.insertSheet('Tags');
  if (tags.getLastRow() < 2) {
    tags.getRange(1, 1, 1, 3).setValues([['name', 'parent', 'order']]).setFontWeight('bold'); tags.setFrozenRows(1);
    tags.getRange(2, 1, STARTER_TAGS_.length, 3).setValues(STARTER_TAGS_);
  }
  setup();
  apiSetup();
  installDropTrigger();
  if (!p.getProperty('receiptCfg')) p.setProperty('receiptCfg', JSON.stringify({ cols: [{ name: 'Job', parent: 'Jobs' }, { name: 'Category', parent: 'Expense Categories' }], cards: {} }));
  try { var cf = p.getProperty('codeFile'); if (cf) DriveApp.getFileById(cf).moveTo(DriveApp.getFolderById(p.getProperty('rootId'))); } catch (e) {}
  noteUsed_(); try { licenceCheck_(); } catch (e) {}
  return 'Your ArNotes folder, index and starter tags are ready.\n\nLast step (once): in this spreadsheet choose Extensions → Apps Script. In the window that opens click Deploy (top right) → New deployment → the gear ⚙ → Web app. Set "Execute as: Me" and "Who has access: Anyone", click Deploy and allow the permissions, then click Copy under "Web app URL".\n\nThen come back here, choose ArNotes → Open the app and paste that address. You\'ll get your pairing link for your phone and computer.';
}

/* ---------- Updates: Brian releases a version; copies on the list load it ----------
 * A friend's ArNotes is a small fixed starter (Loader.gs) that runs the ArNotes code kept in a file in their own Drive.
 * Brian's "Release this version" packages the server code from the GitHub repo (server/Code.gs + server/Batch.gs);
 * each copy's daily check downloads a newer release into its code file. No republishing, no Google switches. */
var RELEASE_SOURCES = ['server/Code.gs', 'server/Batch.gs'];
function releaseRaw_(path) {
  var tok = props_().getProperty('ghToken'), h = tok ? { Authorization: 'token ' + tok } : {};
  var r = UrlFetchApp.fetch('https://raw.githubusercontent.com/mtnst8/ArNotes/main/' + path + '?t=' + Date.now(), { headers: h, muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw new Error('Could not read ' + path + ' from GitHub (' + r.getResponseCode() + ')');
  return r.getContentText();
}
/** Owner: publish the current server code (as kept in GitHub) as the next release. */
function api_releaseNow(note) {
  if (!isLicenceServer_()) throw new Error('Only the owner can release');
  var code = RELEASE_SOURCES.map(function (p) { return '/* ===== ' + p + ' ===== */\n' + releaseRaw_(p); }).join('\n\n');
  if (code.indexOf('function doPost(') < 0 || code.indexOf('function setup(') < 0) throw new Error('The code from GitHub looks incomplete; nothing was released');
  try { new Function(code); } catch (e) { throw new Error('The code from GitHub has an error (' + e.message + '); nothing was released'); }
  var p = props_(), n = (+p.getProperty('releaseN') || 0) + 1, at = new Date().toISOString();
  note = String(note || '').trim().slice(0, 3000);
  var hist = []; try { hist = parseReleases_(releasesText_()).history; } catch (e) {}
  hist = [{ n: n, title: 'Release ' + n + ' · ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMM d, yyyy'), text: note }].concat(hist.filter(function (h) { return h.n < n; })).slice(0, 12);
  var rel = JSON.stringify({ n: n, at: at, note: note, notes: hist, code: code });
  var root = DriveApp.getFolderById(p.getProperty('rootId')), id = p.getProperty('releaseFile'), f = null;
  if (id) { try { f = DriveApp.getFileById(id); if (f.isTrashed()) f = null; } catch (e) { f = null; } }
  if (f) f.setContent(rel); else { f = root.createFile('ArNotes release.json', rel, 'application/json'); p.setProperty('releaseFile', f.getId()); }
  p.setProperties({ releaseN: String(n), releaseAt: at, releaseNote: note.slice(0, 2000) });
  try { rotateReleases_(n, note); } catch (e) { Logger.log('Release notes: ' + e); }
  try { releaseTask_(n, note); } catch (e) { Logger.log('Release task: ' + e); }
  return api_releaseInfo();
}
function api_releaseInfo() {
  var p = props_();
  if (isLicenceServer_()) { var dr = ''; try { dr = parseReleases_(releasesText_()).draft; } catch (e) {}
    return { owner: true, n: +p.getProperty('releaseN') || 0, at: p.getProperty('releaseAt') || '', note: p.getProperty('releaseNote') || '', draft: dr }; }
  var l = {}; try { l = JSON.parse(p.getProperty('licence') || '{}'); } catch (e) {}
  return { owner: false, installed: +p.getProperty('releaseInstalled') || 0, latest: +l.release || 0, at: p.getProperty('updatedAt') || '', error: p.getProperty('updateErr') || '' };
}
function releaseFor_(req) {
  var l = licCheck_(req); if (!l.ok) return null;
  var id = props_().getProperty('releaseFile'); if (!id) return null;
  return DriveApp.getFileById(id).getBlob().getDataAsString();
}
/** A copy (run by the starter): keep the starter's quick copy of the code fresh. When the sheet opens, Google
 * doesn't let the starter read Drive, so the ArNotes menu only appears if this quick copy is there. Same keys as Loader.gs. */
function warmCode_(src) {
  if (typeof ARNOTE_STUBS_ === 'undefined') return;           // Brian's own ArNotes runs its code directly
  var p = props_(), at = +p.getProperty('codeWarmAt') || 0, cache = CacheService.getScriptCache();
  if (!src && Date.now() - at < 4 * 3600e3 && cache.get('arnote_code_n')) return;
  try {
    if (!src) { var id = p.getProperty('codeFile'); if (!id) return; src = DriveApp.getFileById(id).getBlob().getDataAsString(); }
    var parts = {}, size = 90000, k = 0;
    for (var j = 0; j < src.length; j += size) parts['arnote_code_' + (k++)] = src.slice(j, j + size);
    cache.putAll(parts, 21600); cache.put('arnote_code_n', String(k), 21600);
    p.setProperty('codeWarmAt', String(Date.now()));
  } catch (e) {}
}
/** A copy: download the latest release into this ArNotes' code file; the starter uses it from the next run. */
function selfUpdate_() {
  if (isLicenceServer_()) return null;
  var p = props_(), r = UrlFetchApp.fetch(LICENCE_URL, { method: 'post', contentType: 'text/plain', muteHttpExceptions: true,
    payload: JSON.stringify({ lic: 'code', email: Session.getEffectiveUser().getEmail(), install: p.getProperty('installId') || '', build: +p.getProperty('releaseInstalled') || 0 }) });
  var body = (JSON.parse(r.getContentText()) || {}).result; if (!body) throw new Error('No update available for this account');
  var rel = JSON.parse(body);
  if (+rel.n <= (+p.getProperty('releaseInstalled') || 0)) return null;
  if (String(rel.code || '').indexOf('function doPost(') < 0) throw new Error('The update looks incomplete; kept the current version');
  try { new Function(rel.code); } catch (e) { throw new Error('The update has an error; kept the current version'); }
  var id = p.getProperty('codeFile'), f = null;
  if (id) { try { f = DriveApp.getFileById(id); if (f.isTrashed()) f = null; } catch (e) { f = null; } }
  if (f) f.setContent(rel.code);
  else { f = (p.getProperty('rootId') ? DriveApp.getFolderById(p.getProperty('rootId')) : DriveApp.getRootFolder()).createFile('ArNotes code.js', rel.code, 'text/plain'); p.setProperty('codeFile', f.getId()); }
  warmCode_(rel.code);
  var notes = (rel.notes || [{ n: rel.n, title: 'Release ' + rel.n, text: rel.note || '' }]).slice(0, 12), nj = JSON.stringify(notes);
  while (nj.length > 8000 && notes.length > 1) { notes.pop(); nj = JSON.stringify(notes); }
  if (nj.length > 8000) nj = JSON.stringify([{ n: rel.n, title: 'Release ' + rel.n, text: String(rel.note || '').slice(0, 6000) }]);
  p.setProperties({ releaseInstalled: String(rel.n), updatedAt: new Date().toISOString(), updateErr: '', releaseNotes: nj });
  return rel.n;
}
function api_updateNow() { licenceCheck_(); var n = selfUpdate_(); return { updated: n, info: api_releaseInfo() }; }

/** This copy asks Brian's ArNotes whether it may run. Stored with the time; failures keep the last answer. */
function licenceCheck_() {
  if (isLicenceServer_()) return { ok: true, owner: true };
  var p = props_(), inst = p.getProperty('installId'); if (!inst) { inst = Utilities.getUuid(); p.setProperty('installId', inst); }
  var res = null;
  try {
    var r = UrlFetchApp.fetch(LICENCE_URL, { method: 'post', contentType: 'text/plain', muteHttpExceptions: true,
      payload: JSON.stringify({ lic: 'check', email: Session.getEffectiveUser().getEmail(), install: inst, build: +p.getProperty('releaseInstalled') || 0, lastUsed: p.getProperty('lastUsed') || '', devices: devicesText_() }) });
    res = (JSON.parse(r.getContentText()) || {}).result;
  } catch (e) { Logger.log('Licence check: ' + e); }
  if (res && typeof res.ok === 'boolean') { res.at = new Date().toISOString(); p.setProperty('licence', JSON.stringify(res)); return res; }
  return null;
}
function licenceDaily_() {
  if (isLicenceServer_()) return;
  var l = {}; try { l = JSON.parse(props_().getProperty('licence') || '{}'); } catch (e) {}
  if (!l.at || Date.now() - new Date(l.at).getTime() > 20 * 3600e3) l = licenceCheck_() || l;
  if (l && l.ok && +l.release > (+props_().getProperty('releaseInstalled') || 0)) { try { selfUpdate_(); } catch (e) { props_().setProperty('updateErr', String(e.message || e)); } }
}
/** ok unless Brian's list says removed/unknown. Never checked yet → check now. Can't reach Brian's for 14 days → still ok (grace). */
function licenceState_() {
  if (isLicenceServer_()) return { ok: true, owner: true };
  var l = null; try { l = JSON.parse(props_().getProperty('licence') || 'null'); } catch (e) {}
  if (!l) l = licenceCheck_();
  if (!l) return { ok: true, status: 'unchecked' };
  return { ok: !!l.ok, status: l.status, plan: l.plan, at: l.at };
}

/** Note body as clean HTML for the app's reading view (header line removed), plus attachments. */
function api_noteView(id, o) {
  var n = readTable_('Notes').filter(function (x) { return x.id === id; })[0];
  if (!n) throw new Error('Note not found');
  if (n.source === 'sheet') return { html: sheetHtml_(n.docId), atts: [], docId: n.docId, sheet: true };
  if (n.source === 'shared') return sharedView_(n);
  if (n.source === 'link') {
    var meta = driveMeta_(n.docId);
    if (!meta) return { html: '<p style="font:14px sans-serif">This linked file is missing or no longer shared with you.</p>', atts: [], docId: n.docId, link: { url: n.sourceUrl } };
    if (/^image\//.test(meta.mimeType) && !(o && o.embed))      // photos load straight from Drive in the app (fast, cached); the app falls back to api_photoView
      return { html: photoPreviewHtml_(n.docId, meta), photo: n.docId, atts: [], docId: n.docId, link: { url: meta.webViewLink || n.sourceUrl, mime: meta.mimeType, name: meta.name }, loc: linkLocation_(n.docId) };
    if (meta.mimeType !== 'application/vnd.google-apps.document')
      return { html: linkedPreviewHtml_(n.docId, meta), atts: [], docId: n.docId, link: { url: meta.webViewLink || n.sourceUrl, mime: meta.mimeType, name: meta.name }, loc: linkLocation_(n.docId) };
  }
  var res = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + n.docId + '/export?mimeType=text/html',
    { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  var html = res.getResponseCode() === 200 ? res.getContentText('UTF-8') : '<p>(Could not load this note: ' + res.getResponseCode() + ')</p>';
  html = html.replace(/<p\b[^>]*>(?:(?!<\/p>)[\s\S])*?Notebook:(?:(?!<\/p>)[\s\S])*?<\/p>/, '');
  var atts = readTable_('Attachments').filter(function (a) { return a.noteId === id; })
    .map(function (a) { return { fileId: a.fileId, filename: String(a.filename), mime: a.mime, bytes: +a.bytes }; });
  return { html: html, atts: atts, docId: n.docId, loc: n.source === 'link' ? linkLocation_(n.docId) : null };
}

/** Small page thumbnails for note cards, as data URIs. */
function api_thumbs(ids) {
  var byId = {}; readTable_('Notes').forEach(function (n) { byId[n.id] = n.docId; });
  var out = {}, start = Date.now();
  (ids || []).slice(0, 24).forEach(function (id) {
    if (!byId[id] || Date.now() - start > 20000) return;
    try {
      var b = DriveApp.getFileById(byId[id]).getThumbnail();
      if (b) out[id] = 'data:' + (b.getContentType() || 'image/png') + ';base64,' + Utilities.base64Encode(b.getBytes());
    } catch (e) {}
  });
  return out;
}

/** One-time (Nov 2026): the name changed from ArNote to ArNotes. Renames the Drive folders, the Sheet, the Gmail
 *  labels and the help notes. Safe to run again: anything already renamed is left alone. dry = only report. */
function api_renameToArNotes(dry) {
  var p = props_(), out = { drive: [], gmail: [], notes: [], titlesLeft: [] };
  function ren(f, to) { if (!f) return; var from = f.getName(); if (from === to) return; out.drive.push(from + ' → ' + to); if (!dry) f.setName(to); }
  function byId(k, folder) { var id = p.getProperty(k); if (!id) return null; try { return folder ? DriveApp.getFolderById(id) : DriveApp.getFileById(id); } catch (e) { return null; } }
  ren(byId('rootId', 1), 'ArNotes');
  ren(DriveApp.getFileById(ss_().getId()), 'ArNotes');
  ren(byId('photoRootId', 1), 'ArNotes Photos');
  ren(byId('backupId', 1), 'ArNotes Backups');
  var cf = byId('codeFile'); if (cf && /^ArNote code/.test(cf.getName())) ren(cf, 'ArNotes code.js');
  if (isLicenceServer_()) { try { var tf = DriveApp.getFileById('1U4jJdCdPe7nZbzf2oSH7BCsAdAevRlnWYheZxxoFUTk'); ren(tf, String(tf.getName()).replace(/\bArNote\b/g, 'ArNotes')); } catch (e) { out.drive.push('template: ' + e.message); } }
  // Gmail labels: the saved-emails label first, then its parent
  [['ArNote/Saved', 'ArNotes/Saved'], ['ArNote', 'ArNotes']].forEach(function (x) {
    var labs = gmailLabels_(), old = labs.filter(function (l) { return l.name === x[0]; })[0]; if (!old) return;
    var neu = labs.filter(function (l) { return l.name === x[1]; })[0];
    if (!neu) {
      out.gmail.push(x[0] + ' → ' + x[1]); if (dry) return;
      gmail_('labels/' + old.id, 'patch', { name: x[1] });
    } else {                                    // both exist (the new one was already made): move the emails over, remove the old label
      var n = 0; for (var t = gmailSearch_('label:' + x[0].toLowerCase().replace(/[\/ ]/g, '-'), 100); t.length; t = gmailSearch_('label:' + x[0].toLowerCase().replace(/[\/ ]/g, '-'), 100)) {
        n += t.length; if (dry) break; t.forEach(function (id) { gmailModifyThread_(id, [neu.id], [old.id]); });
      }
      out.gmail.push(x[0] + ' merged into ' + x[1] + ' (' + n + ' conversations)'); if (!dry) gmail_('labels/' + old.id, 'delete');
    }
  });
  // help notes (invite email, setup steps, guide, release notes): their Doc name, their text and their title in the index
  var sh = ss_().getSheetByName('Notes'), notes = readTable_('Notes');
  Object.keys(ADMIN_NOTES_).forEach(function (k) {
    var id = p.getProperty(ADMIN_NOTES_[k].prop); if (!id) return;
    var n = notes.filter(function (x) { return x.id === id; })[0]; if (!n) return;
    try {
      var d = DocumentApp.openById(n.docId), b = d.getBody(), before = b.getText();
      if (!dry) { b.replaceText("ArNote's", "ArNotes'"); b.replaceText("ArNote’s", "ArNotes’"); b.replaceText('\\bArNote\\b', 'ArNotes'); b.replaceText('mtnst8\\.github\\.io/ArNote/', 'mtnst8.github.io/ArNotes/'); b.replaceText('\\+arnote@', '+arnotes@'); d.setName(String(d.getName()).replace(/\bArNote\b/g, 'ArNotes')); d.saveAndClose(); }
      var c = (before.match(/\bArNote\b|\+arnote@/g) || []).length; if (c) out.notes.push(n.title + ': ' + c + ' change' + (c > 1 ? 's' : ''));
      var t2 = String(n.title).replace(/\bArNote\b/g, 'ArNotes');
      if (t2 !== n.title && !dry) sh.getRange(findNoteRow_(id), NOTE_COLS.indexOf('title') + 1).setValue(t2);
    } catch (e) { out.notes.push(n.title + ': ' + e.message); }
  });
  var admin = {}; Object.keys(ADMIN_NOTES_).forEach(function (k) { admin[p.getProperty(ADMIN_NOTES_[k].prop)] = 1; });
  notes.forEach(function (n) { if (!admin[n.id] && /\bArNote\b/.test(n.title)) out.titlesLeft.push(n.title); });
  return out;
}

/* ---------------- Linked notes ----------------
 * A linked note points at a file that stays where it is in Drive (Notes row: source = 'link', docId = that file).
 * ArNotes never renames, edits, stars or trashes a linked file. Removing the note only removes the link.
 * Ways in: a shortcut put in ArNotes/Link (checked with the Drop folder every 15 minutes), pasted links
 * (api_linkFiles), or a linked folder: every file in it (and its sub-folders) gets a note in the Cabinet,
 * tagged with its folder's name, and new files are picked up on each check.
 */
function linkFolder_() {
  var p = props_(), root = DriveApp.getFolderById(p.getProperty('rootId'));
  var f = getOrCreateFolder_(p.getProperty('linkId'), 'Link', root);
  p.setProperty('linkId', f.getId());
  return f;
}

function linkedIndex_() {
  var m = {}; readTable_('Notes', true).forEach(function (n) { if (n.source === 'link') m[n.docId] = n.id; });
  return m;
}

function linkTitle_(f) {
  var name = f.getName();
  return /^application\/vnd\.google-apps\./.test(f.getMimeType()) ? name : (name.replace(/\.[A-Za-z0-9]{1,5}$/, '') || name);
}

function createLinkedNote_(f, notebook, tags, index) {
  if (index[f.getId()]) return null;
  var now = new Date(), id = Utilities.getUuid(), owner = fileOwner_(f), acct = accountTagFor_(owner);
  tags = (tags || []).slice(); if (acct && tags.indexOf(acct) < 0) tags.push(acct);
  var n = { id: id, title: linkTitle_(f), notebook: notebook || 'Inbox', tags: tags.join(TAG_SEP), created: now, updated: now,
    docId: f.getId(), starred: false, source: 'link', sourceUrl: f.getUrl(), author: owner, attachments: 0 };
  ss_().getSheetByName('Notes').appendRow(noteToRow_(n));
  index[f.getId()] = id;
  return { id: id, title: n.title, notebook: n.notebook, tags: tags || [], created: now.toISOString(), updated: now.toISOString(),
    docId: n.docId, starred: false, att: 0, sourceUrl: n.sourceUrl, link: true };
}

function ensureTagParent_(name, parent) {
  var exists = readTable_('Tags').some(function (t) { return String(t.name) === name; });
  if (!exists) ss_().getSheetByName('Tags').appendRow([name, parent || '']);
}

function watchList_() { try { return JSON.parse(props_().getProperty('watchFolders') || '[]'); } catch (e) { return []; } }

/** Link every file in a folder (and sub-folders), tagged with the folder name; sub-folders become tags under it. */
function syncFolder_(folder, index, start, parentTag, notebook) {
  var tag = folder.getName(), out = [];
  ensureTagParent_(tag, parentTag || '');
  var it = folder.getFiles();
  while (it.hasNext() && Date.now() - start < 240000) {
    var f = it.next();
    if (f.getMimeType() === MimeType.SHORTCUT) continue;
    var n = createLinkedNote_(f, notebook || 'Inbox', [tag], index); if (n) out.push(n);
  }
  var sub = folder.getFolders();
  while (sub.hasNext() && Date.now() - start < 240000) out = out.concat(syncFolder_(sub.next(), index, start, tag, notebook));
  return out;
}
/** A linked folder's tag goes under the tag of the Google account that shares it (e.g. Brewhouse › Cabin Build). */
function folderParentTag_(folder) { try { return accountTagFor_(fileOwner_(folder)); } catch (e) { return ''; } }
function countFiles_(folder, cap) {
  var n = 0, it = folder.getFiles(); while (it.hasNext() && n < cap) { it.next(); n++; }
  var sub = folder.getFolders(); while (sub.hasNext() && n < cap) n += countFiles_(sub.next(), cap - n);
  return n;
}
var LINK_INBOX_MAX_ = 25;   // linking a bigger folder files its notes straight to the Cabinet instead of flooding the Inbox
function watchFolder_(folder, index, start) {
  var w = watchList_();
  if (w.indexOf(folder.getId()) < 0) { w.push(folder.getId()); props_().setProperty('watchFolders', JSON.stringify(w)); }
  var nb = countFiles_(folder, LINK_INBOX_MAX_ + 1) > LINK_INBOX_MAX_ ? 'Cabinet' : 'Inbox';
  var made = syncFolder_(folder, index, start, folderParentTag_(folder), nb);
  made.notebook = nb;
  return made;
}

/** Called from processDrop (every 15 minutes): shortcuts in ArNotes/Link, plus new files in linked folders. */
function processLinks_(start) {
  var index = linkedIndex_(), made = [];
  var it = linkFolder_().getFiles();
  while (it.hasNext() && Date.now() - start < 240000) {
    var s = it.next();
    try {
      if (s.getMimeType() === MimeType.SHORTCUT) {
        var tid = s.getTargetId(), target = null, isFolder = false;
        try { target = DriveApp.getFileById(tid); } catch (e) { try { target = DriveApp.getFolderById(tid); isFolder = true; } catch (e2) {} }
        if (target && !isFolder && target.getMimeType() === MimeType.FOLDER) { try { target = DriveApp.getFolderById(tid); isFolder = true; } catch (e) { target = null; } }
        if (target) {
          if (isFolder) made = made.concat(watchFolder_(target, index, start));
          else { var n = createLinkedNote_(target, 'Inbox', [], index); if (n) made.push(n); }
        }
        s.setTrashed(true);   // only the shortcut; the original is untouched
      } else {
        made.push(noteFromFile_(s));   // a real file put here is imported like the Drop folder
      }
    } catch (e) { Logger.log('Link failed for ' + s.getName() + ': ' + e); }
  }
  watchList_().forEach(function (fid) {
    if (Date.now() - start > 240000) return;
    try { var fo = DriveApp.getFolderById(fid); made = made.concat(syncFolder_(fo, index, start, folderParentTag_(fo), 'Inbox')); } catch (e) {}   // new files: Inbox, to wrangle
  });
  return made;
}

/** Paste-a-link: Drive file or folder links (one or many). */
function api_linkFiles(text) {
  var ids = String(text || '').match(/[-\w]{25,}/g) || [], seen = {}, index = linkedIndex_(), start = Date.now();
  var out = { notes: [], folders: [], failed: 0, already: 0 };
  ids.forEach(function (id) {
    if (seen[id]) return; seen[id] = 1;
    var f = null, folder = null;
    try { f = DriveApp.getFileById(id); } catch (e) { try { folder = DriveApp.getFolderById(id); } catch (e2) {} }
    if (f && f.getMimeType() === MimeType.FOLDER) { f = null; try { folder = DriveApp.getFolderById(id); } catch (e) {} }   // Drive also hands folders back as "files"
    if (f) { var n = createLinkedNote_(f, 'Inbox', [], index); if (n) out.notes.push(n); else out.already++; }
    else if (folder) { var made = watchFolder_(folder, index, start); out.folders.push({ name: folder.getName(), count: made.length, notebook: made.notebook, parent: folderParentTag_(folder) }); out.notes = out.notes.concat(made); }
    else out.failed++;
  });
  return out;
}

function api_linkedFolders() {
  return watchList_().map(function (id) { try { var f = DriveApp.getFolderById(id); return { id: id, name: f.getName(), url: f.getUrl() }; } catch (e) { return { id: id, name: '(missing folder)', url: '' }; } });
}

function api_unwatchFolder(id) {
  props_().setProperty('watchFolders', JSON.stringify(watchList_().filter(function (x) { return x !== id; })));
  return true;
}

function driveMeta_(id) {
  var r = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id + '?fields=mimeType,name,thumbnailLink,size,webViewLink',
    { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  return r.getResponseCode() === 200 ? JSON.parse(r.getContentText()) : null;
}

/** Reading-view HTML for a linked file that isn't a Google Doc: the picture itself, or a large page-1 preview. */
function photoPreviewHtml_(id, meta) {
  var src = 'https://drive.google.com/thumbnail?id=' + encodeURIComponent(id) + '&sz=w1600&authuser=' + encodeURIComponent(Session.getEffectiveUser().getEmail());
  return '<html><body style="font:14px sans-serif;color:#444;text-align:center"><img src="' + src + '" style="max-width:100%;box-shadow:0 1px 6px rgba(0,0,0,.25)">' +
    '<p style="color:#888;font-size:12px">' + String(meta.name || '').replace(/[<>&"]/g, '') + '</p></body></html>';
}

function linkedPreviewHtml_(id, meta) {
  var src = '';
  try {
    if (/^image\//.test(meta.mimeType) && +meta.size < 5 * 1024 * 1024) {
      var b = DriveApp.getFileById(id).getBlob();
      src = 'data:' + meta.mimeType + ';base64,' + Utilities.base64Encode(b.getBytes());
    } else if (meta.thumbnailLink) {
      var r = UrlFetchApp.fetch(meta.thumbnailLink.replace(/=s\d+$/, '=s1600'), { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
      if (r.getResponseCode() === 200) src = 'data:' + (r.getHeaders()['Content-Type'] || 'image/png') + ';base64,' + Utilities.base64Encode(r.getContent());
    }
  } catch (e) {}
  var name = String(meta.name || '').replace(/[<>&"]/g, '');
  return '<html><body style="font:14px sans-serif;color:#444;text-align:center">' +
    (src ? '<img src="' + src + '" style="max-width:100%;box-shadow:0 1px 6px rgba(0,0,0,.25)">' +
      (/^image\//.test(meta.mimeType) ? '' : '<p style="color:#888">Preview of the first page · open the file to see all of it</p>')
      : '<p style="margin-top:40px">No preview for this kind of file.<br>Use “Open in Drive” to see it.</p>') +
    '<p style="color:#888;font-size:12px">' + name + '</p></body></html>';
}

/* ---------------- Email → ArNotes ----------------
 * Two ways in: send/forward to <you>+arnotes@<domain> (only from allowed senders), or put the Gmail label "ArNotes" on any email.
 * Each email becomes an Inbox note (subject = title, the email = body, attachments attached, #Tags in the subject applied).
 * Done threads get the label "ArNotes/Saved" and are archived.
 */
function mailAddress_() { var e = Session.getEffectiveUser().getEmail(), i = e.indexOf('@'); return e.slice(0, i) + '+arnotes' + e.slice(i); }
function mailSenders_() {
  var v = []; try { v = JSON.parse(props_().getProperty('mailSenders') || '[]'); } catch (e) {}
  var me = Session.getEffectiveUser().getEmail().toLowerCase(); if (v.indexOf(me) < 0) v.unshift(me);
  return v;
}
function api_mailInfo() {
  var last = null; try { last = JSON.parse(props_().getProperty('mailLast') || 'null'); } catch (e) {}
  return { address: mailAddress_(), senders: mailSenders_(), me: Session.getEffectiveUser().getEmail().toLowerCase(), last: last };
}
function api_setMailSenders(list) {
  var clean = (list || []).map(function (s) { return String(s).trim().toLowerCase(); }).filter(function (s) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(s); });
  props_().setProperty('mailSenders', JSON.stringify(clean.filter(function (s, i) { return clean.indexOf(s) === i; })));
  return mailSenders_();
}
/** Inbox "Check for new": everything the 15-minute job brings in, right now — email, the Drop folder, new files in linked folders,
 * and photos added from the app read for receipts, cards and documents. Returns counts. (Backups, maps, the full photo-library walk stay on the 15-minute job.) */
function api_checkNow() {
  var lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) throw new Error('ArNotes is busy bringing things in already; try again in a minute');
  var start = Date.now(), out = { mail: 0, files: 0, scanned: 0, ms: {} }, lap = start;
  var t = function (k) { var n = Date.now(); out.ms[k] = n - lap; lap = n; };
  try {
    try { var m = processMail_(Date.now(), 60000); out.mail = (m && m.added) || 0; } catch (e) { Logger.log('Mail: ' + e); } t('mail');
    try {
      var drop = dropFolder_(), fi = drop.getFiles();
      while (fi.hasNext() && Date.now() - start < 120000) { try { noteFromFile_(fi.next()); out.files++; } catch (e) {} }
      var di = drop.getFolders();
      while (di.hasNext() && Date.now() - start < 120000) { try { if (noteFromFolder_(di.next())) out.files++; } catch (e) {} }
    } catch (e) { Logger.log('Drop: ' + e); } t('drop');
    try { out.files += (processLinks_(start) || []).length; } catch (e) { Logger.log('Links: ' + e); } t('links');
    try { out.shared = incomingShares_(true) || 0; out.files += out.shared; } catch (e) { Logger.log('Shared with me: ' + e); } t('shared');
    // (No photo-library walk here: it takes ~40 s on a big library. App uploads are indexed at once; Photos has its own Check for new.)
    try { var q = photoRows_().filter(function (p) { return p.scan === 'q'; }).length;
      if (q && Date.now() - start < 200000) { scanQueue_(Math.max(20000, 230000 - (Date.now() - start))); out.scanned = q - photoRows_().filter(function (p) { return p.scan === 'q'; }).length; } } catch (e) { Logger.log('Scan: ' + e); } t('scan');
    return out;
  } finally { lock.releaseLock(); }
}
function api_mailCheckNow() {
  var lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) throw new Error('ArNotes is busy; try again in a minute');
  try { return processMail_(Date.now(), 150000); } finally { lock.releaseLock(); }
}
/* ---------------- Gmail, through Google's Gmail API ----------------
 * ArNotes asks only for Google's "gmail.modify" permission ("Read, compose, and send emails from your Gmail account"):
 * read the emails sent to the ArNotes address, label and archive them, and send. It can't permanently delete email.
 * (Apps Script's built-in GmailApp would need full Gmail access, "…and permanently delete all your email", so it isn't used.)
 * gmailThread_ hands back messages with the same methods ArNotes used from GmailApp (getSubject, getBody, getAttachments, …). */
var GM_ = 'https://gmail.googleapis.com/gmail/v1/users/me/';
function gmail_(path, method, body) {
  var o = { method: method || 'get', headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true };
  if (body !== undefined) { o.contentType = 'application/json'; o.payload = JSON.stringify(body); }
  var r = UrlFetchApp.fetch(/^https:/.test(path) ? path : GM_ + path, o), c = r.getResponseCode(), t = r.getContentText();
  if (c >= 300) throw new Error('Gmail ' + c + ': ' + t.slice(0, 200));
  return t ? JSON.parse(t) : {};
}
/** Copies made before Nov 2026 have the Gmail service off (and full Gmail access): they keep using GmailApp.
 *  Decided once (cached 6 h): the Gmail API answers → use it; "not been used / disabled" → the old way. */
function gmailLegacy_() {
  if (gmailLegacy_.v !== undefined) return gmailLegacy_.v;
  var c = CacheService.getScriptCache(), hit = c.get('gmailLegacy');
  if (hit !== null) return (gmailLegacy_.v = hit === '1');
  var legacy = false;
  try { gmail_('labels'); } catch (e) { legacy = /\b403\b/.test(e.message) && /SERVICE_DISABLED|accessNotConfigured|has not been used|is disabled/i.test(e.message); if (!legacy) throw e; }
  try { c.put('gmailLegacy', legacy ? '1' : '0', 21600); } catch (e) {}
  return (gmailLegacy_.v = legacy);
}
function gmailLabels_() {
  if (gmailLegacy_()) return GmailApp.getUserLabels().map(function (l) { return { id: l.getName(), name: l.getName() }; });
  return gmail_('labels').labels || [];
}
/** The id of a Gmail label by name (made if create and missing; a nested name like "ArNotes/Saved" needs its parent first). */
function gmailLabelId_(name, create) {
  if (gmailLegacy_()) { var gl = GmailApp.getUserLabelByName(name) || (create ? GmailApp.createLabel(name) : null); return gl ? name : null; }
  var l = gmailLabels_().filter(function (x) { return x.name === name; })[0];
  if (l) return l.id; if (!create) return null;
  return gmail_('labels', 'post', { name: name, labelListVisibility: 'labelShow', messageListVisibility: 'show' }).id;
}
/** Thread ids matching a Gmail search, newest first. */
function gmailSearch_(q, max) {
  if (gmailLegacy_()) return GmailApp.search(q, 0, max).map(function (t) { return t.getId(); });
  var out = [], tok = '';
  do {
    var r = gmail_('threads?maxResults=' + Math.min(100, max - out.length) + '&q=' + encodeURIComponent(q) + (tok ? '&pageToken=' + tok : ''));
    (r.threads || []).forEach(function (t) { out.push(t.id); }); tok = r.nextPageToken;
  } while (tok && out.length < max);
  return out;
}
function gmailModifyThread_(id, add, remove) {
  if (gmailLegacy_()) {
    var th = GmailApp.getThreadById(id);
    (add || []).forEach(function (n) { th.addLabel(GmailApp.getUserLabelByName(n) || GmailApp.createLabel(n)); });
    (remove || []).forEach(function (n) { if (n === 'INBOX') th.moveToArchive(); else { var l = GmailApp.getUserLabelByName(n); if (l) th.removeLabel(l); } });
    return;
  }
  gmail_('threads/' + id + '/modify', 'post', { addLabelIds: add || [], removeLabelIds: remove || [] }); }
/** A conversation: { getId(), labelIds, messages: [message…] } (messages oldest first, like GmailApp). */
function gmailThread_(id) {
  if (gmailLegacy_()) {
    var gt = GmailApp.getThreadById(id);
    return { getId: function () { return gt.getId(); }, labelIds: gt.getLabels().map(function (l) { return l.getName(); }), messages: gt.getMessages() };
  }
  var t = gmail_('threads/' + id + '?format=full'), ids = {};
  var msgs = (t.messages || []).map(function (m) { (m.labelIds || []).forEach(function (l) { ids[l] = 1; }); return gmailMsg_(m); });
  return { getId: function () { return t.id; }, labelIds: Object.keys(ids), messages: msgs };
}
function gmailMsg_(raw) {
  var hdr = {}, plain = null, html = null, atts = [];
  (raw.payload.headers || []).forEach(function (h) { var k = h.name.toLowerCase(); if (!(k in hdr)) hdr[k] = h.value; });
  var partHdr = function (pt, name) { var h = (pt.headers || []).filter(function (x) { return x.name.toLowerCase() === name; })[0]; return h ? h.value : ''; };
  var text = function (pt) {
    var cs = (partHdr(pt, 'content-type').match(/charset="?([^";\s]+)/i) || [])[1] || 'UTF-8', bytes = Utilities.base64DecodeWebSafe(pt.body.data);
    try { return Utilities.newBlob(bytes).getDataAsString(cs); } catch (e) { return Utilities.newBlob(bytes).getDataAsString(); }
  };
  (function walk(pt) {
    var mt = String(pt.mimeType || '').toLowerCase();
    if (/^multipart\//.test(mt)) { (pt.parts || []).forEach(walk); return; }
    var isText = (mt === 'text/plain' || mt === 'text/html') && !pt.filename && !/^attachment/i.test(partHdr(pt, 'content-disposition'));
    if (isText) { if (pt.body && pt.body.data) { if (mt === 'text/plain' && plain === null) plain = text(pt); if (mt === 'text/html' && html === null) html = text(pt); } return; }
    if (!pt.body || !(pt.body.attachmentId || pt.body.data)) return;
    var cid = partHdr(pt, 'content-id').replace(/[<>]/g, ''), name = pt.filename || cid || 'attachment';
    atts.push({ part: pt, name: name, type: mt || 'application/octet-stream', size: pt.body.size || 0 });
  })(raw.payload);
  var blobOf = function (a) {
    var data = a.part.body.data || gmail_('messages/' + raw.id + '/attachments/' + a.part.body.attachmentId).data;
    return Utilities.newBlob(Utilities.base64DecodeWebSafe(data), a.type, a.name);
  };
  var escH = function (x) { return String(x).replace(/[&<>]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]; }); };
  return {
    getId: function () { return raw.id; },
    getHeader: function (n) { return hdr[String(n).toLowerCase()] || ''; },
    getFrom: function () { return hdr.from || ''; }, getTo: function () { return hdr.to || ''; },
    getCc: function () { return hdr.cc || ''; }, getBcc: function () { return hdr.bcc || ''; },
    getSubject: function () { return hdr.subject || ''; },
    getDate: function () { return new Date(+raw.internalDate); },
    getPlainBody: function () { return plain !== null ? plain : String(html || '').replace(/<(br|\/p|\/div|\/tr|\/li)\b[^>]*>/gi, '\n').replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>'); },
    getBody: function () { return html !== null ? html : escH(plain || '').replace(/\n/g, '<br>'); },
    getAttachments: function () {
      return atts.map(function (a) {
        return { getName: function () { return a.name; }, getSize: function () { return a.size; }, getContentType: function () { return a.type; },
          copyBlob: function () { return blobOf(a); }, getBytes: function () { return blobOf(a).getBytes(); } };
      });
    }
  };
}
/** Send from this account: { to, subject, plain, html, replyTo, attachments: [blob], inline: { cid: blob } }. Up to Gmail's 35 MB. */
function gmailSend_(o) {
  if (gmailLegacy_()) {
    var inl = o.inline && Object.keys(o.inline).length ? o.inline : undefined;
    return GmailApp.sendEmail(o.to, o.subject, o.plain || '', { htmlBody: o.html, replyTo: o.replyTo || undefined, attachments: o.attachments || [], inlineImages: inl });
  }
  var b64 = function (bytes) { return Utilities.base64Encode(bytes).replace(/(.{76})/g, '$1\r\n'); };
  var utf = function (x) { return Utilities.newBlob(String(x)).getBytes(); };
  var hdrWord = function (x) { x = String(x || ''); return /^[\x20-\x7e]*$/.test(x) ? x : '=?UTF-8?B?' + Utilities.base64Encode(utf(x)) + '?='; };
  var fileParams = function (n) { n = String(n || 'file').replace(/"/g, ''); return 'filename="' + hdrWord(n) + '"'; };
  var id = Utilities.getUuid().replace(/-/g, ''), M = 'mx' + id, R = 'rl' + id, A = 'al' + id, L = [];
  L.push('MIME-Version: 1.0', 'To: ' + o.to, 'Subject: ' + hdrWord(o.subject));
  if (o.replyTo) L.push('Reply-To: ' + o.replyTo);
  L.push('Content-Type: multipart/mixed; boundary="' + M + '"', '', '--' + M, 'Content-Type: multipart/related; boundary="' + R + '"', '', '--' + R,
    'Content-Type: multipart/alternative; boundary="' + A + '"', '',
    '--' + A, 'Content-Type: text/plain; charset=UTF-8', 'Content-Transfer-Encoding: base64', '', b64(utf(o.plain || '')),
    '--' + A, 'Content-Type: text/html; charset=UTF-8', 'Content-Transfer-Encoding: base64', '', b64(utf(o.html || '')), '--' + A + '--');
  Object.keys(o.inline || {}).forEach(function (cid) {
    var bl = o.inline[cid];
    L.push('--' + R, 'Content-Type: ' + (bl.getContentType() || 'image/png'), 'Content-Transfer-Encoding: base64', 'Content-ID: <' + cid + '>',
      'Content-Disposition: inline; ' + fileParams(bl.getName() || cid), '', b64(bl.getBytes()));
  });
  L.push('--' + R + '--');
  (o.attachments || []).forEach(function (bl) {
    L.push('--' + M, 'Content-Type: ' + (bl.getContentType() || 'application/octet-stream'), 'Content-Transfer-Encoding: base64',
      'Content-Disposition: attachment; ' + fileParams(bl.getName()), '', b64(bl.getBytes()));
  });
  L.push('--' + M + '--', '');
  var r = UrlFetchApp.fetch('https://gmail.googleapis.com/upload/gmail/v1/users/me/messages/send?uploadType=media', {
    method: 'post', contentType: 'message/rfc822', payload: L.join('\r\n'), headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (r.getResponseCode() >= 300) throw new Error('Could not send the email (' + r.getResponseCode() + '): ' + r.getContentText().slice(0, 200));
  return JSON.parse(r.getContentText());
}

/** Run once in the script editor to approve Gmail access. */
function authorizeMail() { gmailLabels_(); return mailAddress_(); }

function mailLabel_(name) { return gmailLabelId_(name, true); }

function processMail_(start, budget) {
  start = start || Date.now(); budget = budget || 60000;
  var addr = mailAddress_(), ok = {}, made = [];
  mailSenders_().forEach(function (s) { ok[s] = 1; });
  var inLabel = mailLabel_('ArNotes'), saved = mailLabel_('ArNotes/Saved');
  var old = addr.replace('+arnotes@', '+arnote@');               // the address from before the rename (ArNote) still works
  var threads = gmailSearch_('(to:' + addr + ' OR deliveredto:' + addr + ' OR to:' + old + ' OR deliveredto:' + old + ') -label:arnotes-saved', 15).concat(gmailSearch_('label:arnotes -label:arnotes-saved', 15));
  var seen = {}, pp = props_(), doneList = [], done = {}, had = {};
  try { doneList = JSON.parse(pp.getProperty('mailDone') || '[]'); } catch (e) {}
  doneList.forEach(function (x) { done[x] = 1; });
  if (threads.length) readTable_('Notes', true).forEach(function (n) {   // emails saved before this list existed: same conversation + same title
    var t = /#all\/([0-9a-f]+)/i.exec(String(n.sourceUrl || '')); if (n.source === 'email' && t) had[t[1] + '|' + n.title] = 1; });
  threads.forEach(function (tid) {
    if (seen[tid] || Date.now() - start > budget) return; seen[tid] = 1;
    var th = gmailThread_(tid), labelled = th.labelIds.indexOf(inLabel) >= 0;
    var msgs = th.messages.filter(function (m) {
      if (labelled) return true;
      var to = [m.getTo(), m.getCc(), m.getBcc(), m.getHeader('Delivered-To') || ''].join(',').toLowerCase();
      return (to.indexOf(addr.toLowerCase()) >= 0 || to.indexOf(old.toLowerCase()) >= 0) && ok[senderEmail_(m.getFrom())];
    });
    if (labelled) msgs = msgs.slice(-1);                          // a labelled conversation: keep its latest email
    msgs.forEach(function (m) {
      var mid = m.getId(), key = th.getId() + '|' + subjectTags_(m.getSubject()).title;
      if (done[mid] || had[key]) return;                          // already saved (e.g. its label was renamed): don't make it twice
      try { made.push(noteFromMail_(m, th)); done[mid] = 1; doneList.push(mid); had[key] = 1; } catch (e) { Logger.log('Mail note failed: ' + e); }
    });
    gmailModifyThread_(tid, [saved], ['INBOX'].concat(labelled ? [inLabel] : []));
  });
  if (made.length) { pp.setProperty('mailDone', JSON.stringify(doneList.slice(-300))); pp.setProperty('mailLast', JSON.stringify({ at: new Date().toISOString(), n: made.length })); }
  return { added: made.length, titles: made.map(function (n) { return n.title; }) };
}

function senderEmail_(from) { var m = String(from).match(/<([^>]+)>/); return (m ? m[1] : String(from)).trim().toLowerCase(); }

/** "Boiler quote #HVAC #MSBC Thomas" → title "Boiler quote", tags [HVAC, MSBC Thomas] (only tags that already exist). */
function subjectTags_(subject) {
  var s = String(subject || '').replace(/^\s*((fwd?|fw|re)\s*:\s*)+/i, '').trim(), tags = [];
  var names = readTable_('Tags').map(function (t) { return String(t.name); }).sort(function (a, b) { return b.length - a.length; });
  names.forEach(function (n) {
    var re = new RegExp('#' + n.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '(?=\\s|#|$)', 'i');
    if (re.test(s)) { tags.push(n); s = s.replace(re, ' '); }
  });
  return { title: s.replace(/\s+/g, ' ').trim() || 'Email', tags: tags };
}

function noteFromMail_(m, th) {
  var st = subjectTags_(m.getSubject()), esc = function (x) { return String(x || '').replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  var body = String(m.getBody() || '').replace(/<img[^>]+src=["']cid:[^"']*["'][^>]*>/gi, '');   // inline pictures are added below as real images
  var html = '<html><body><p>' + esc(headerLine_('Inbox', st.tags)) + '</p>' +
    '<p style="color:#666;font-size:10pt">From: ' + esc(m.getFrom()) + '<br>Date: ' + esc(Utilities.formatDate(m.getDate(), Session.getScriptTimeZone(), 'MMM d, yyyy h:mm a')) +
    (m.getTo() ? '<br>To: ' + esc(m.getTo()) : '') + '</p><hr>' + body + '</body></html>';
  var bnd = 'arnote' + Date.now();
  var payload = '--' + bnd + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' +
    JSON.stringify({ name: st.title, mimeType: 'application/vnd.google-apps.document', parents: [props_().getProperty('notesId')] }) +
    '\r\n--' + bnd + '\r\nContent-Type: text/html; charset=UTF-8\r\n\r\n' + html + '\r\n--' + bnd + '--';
  var res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id', {
    method: 'post', contentType: 'multipart/related; boundary=' + bnd, payload: Utilities.newBlob(payload).getBytes(),
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('Could not make the note (' + res.getResponseCode() + ')');
  var docId = JSON.parse(res.getContentText()).id;
  var atts = m.getAttachments({ includeInlineImages: true, includeAttachments: true }).filter(function (a) { return a.getSize() > 0; });
  var files = [];
  if (atts.length) {
    var doc = DocumentApp.openById(docId), b = doc.getBody(), attFolder = DriveApp.getFolderById(props_().getProperty('attId'));
    atts.forEach(function (a) { var f = attFolder.createFile(a.copyBlob().setName(a.getName() || 'attachment')); files.push(f); appendFileToBody_(b, f); });
    doc.saveAndClose();
  }
  try {                                                         // an email that is just a link: add the page's preview, and its title if the subject was empty
    var lu = soleUrl_(m.getPlainBody()); if (lu && !files.length) { var li = addLinkCard_(docId, lu); if (li && li.title && (st.title === 'Email' || soleUrl_(st.title))) { st.title = li.title.slice(0, 120); DriveApp.getFileById(docId).setName(st.title); } }
  } catch (e) { Logger.log('Mail link preview: ' + e); }
  var rc = null; try { rc = mailReceipt_(m, files, docId); } catch (e) { Logger.log('Mail receipt: ' + e); }
  if (rc && st.tags.indexOf('Receipt') < 0) st.tags.push('Receipt');
  if (st.tags.length) ensureTags_(st.tags);
  var now = new Date(), id = Utilities.getUuid();
  var n = { id: id, title: st.title, notebook: 'Inbox', tags: st.tags.join(TAG_SEP), created: now, updated: now, docId: docId, starred: false,
    source: 'email', sourceUrl: 'https://mail.google.com/mail/?authuser=' + encodeURIComponent(Session.getEffectiveUser().getEmail()) + '#all/' + th.getId(), author: senderEmail_(m.getFrom()), attachments: files.length };
  ss_().getSheetByName('Notes').appendRow(noteToRow_(n));
  var attSh = ss_().getSheetByName('Attachments');
  files.forEach(function (f) { attSh.appendRow([id, f.getId(), f.getName(), f.getMimeType(), f.getSize(), '']); });
  if (rc) receiptSheet_().appendRow(mailReceiptRow_(rc, id));
  return { id: id, title: st.title, receipt: !!rc };
}

/* ---------------- Backup ----------------
 * Every day (after 3 AM) and on demand: "ArNotes Backups/<date>" gets a copy of every tab of the index spreadsheet
 * (notes list + tags + filing, photo tags and places, receipts, attachments) and settings.json.
 * The notes and photos themselves are Drive files (Drive keeps their history and a 30-day trash); the index is what this protects.
 * Keeps the 30 newest daily backups and the 10 newest others. Restore puts a backup's tabs back (after a safety backup of now). */
var BACKUP_KEEP_PROPS_ = ['shares', 'receiptCfg', 'places', 'mailSenders', 'bookmarkOrder', 'scratch', 'pinnedNote', 'watchFolders', 'accountTags'];
function backupRoot_() {
  var p = props_(), root = DriveApp.getFolderById(p.getProperty('rootId'));
  var f = getOrCreateFolder_(p.getProperty('backupId'), 'ArNotes Backups', root);
  p.setProperty('backupId', f.getId()); return f;
}
function makeBackup_(label) {
  var tz = Session.getScriptTimeZone(), now = new Date(), ss = ss_();
  var name = Utilities.formatDate(now, tz, 'yyyy-MM-dd') + (label ? ' ' + Utilities.formatDate(now, tz, 'HH-mm') + ' (' + label + ')' : '');
  var folder = backupRoot_().createFolder(name);
  var copy = SpreadsheetApp.create('ArNotes index ' + name), first = copy.getSheets()[0];
  ss.getSheets().forEach(function (sh) { if (sh.getName() !== 'Receipt report') sh.copyTo(copy).setName(sh.getName()); });
  copy.deleteSheet(first);
  DriveApp.getFileById(copy.getId()).moveTo(folder);
  var all = props_().getProperties(), keep = {};
  BACKUP_KEEP_PROPS_.forEach(function (k) { if (all[k] !== undefined) keep[k] = all[k]; });
  folder.createFile('settings.json', JSON.stringify({ made: now.toISOString(), version: 1, settings: keep }, null, 1), 'application/json');
  props_().setProperty('backupLast', JSON.stringify({ at: now.toISOString(), name: name }));
  pruneBackups_();
  return { name: name, id: folder.getId(), url: folder.getUrl() };
}
function pruneBackups_() {
  var it = backupRoot_().getFolders(), daily = [], other = [];
  while (it.hasNext()) { var f = it.next(); (/^\d{4}-\d\d-\d\d$/.test(f.getName()) ? daily : other).push(f); }
  [[daily, 30], [other, 10]].forEach(function (x) {
    x[0].sort(function (a, b) { return b.getName().localeCompare(a.getName()); }).slice(x[1]).forEach(function (f) { f.setTrashed(true); });
  });
}
function backupDaily_() {
  var tz = Session.getScriptTimeZone(), now = new Date(), today = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  if (+Utilities.formatDate(now, tz, 'H') < 3) return false;
  var last = {}; try { last = JSON.parse(props_().getProperty('backupLast') || '{}'); } catch (e) {}
  var it = backupRoot_().getFoldersByName(today); if (it.hasNext()) return false;          // today's is done
  makeBackup_(''); return true;
}
function api_backupNow() { return makeBackup_('manual'); }
function api_backups() {
  var it = backupRoot_().getFolders(), out = [];
  while (it.hasNext()) { var f = it.next(); out.push({ id: f.getId(), name: f.getName(), url: f.getUrl() }); }
  out.sort(function (a, b) { return b.name.localeCompare(a.name); });
  var last = null; try { last = JSON.parse(props_().getProperty('backupLast') || 'null'); } catch (e) {}
  return { last: last, list: out, folderUrl: backupRoot_().getUrl() };
}
/** Put a backup back: every tab of its index copy replaces the same tab now, plus its settings. A safety backup of now is made first. */
function api_backupRestore(folderId) {
  var folder = DriveApp.getFolderById(folderId);
  if (folder.getParents().next().getId() !== backupRoot_().getId()) throw new Error('Not an ArNotes backup');
  var files = folder.getFilesByType(MimeType.GOOGLE_SHEETS); if (!files.hasNext()) throw new Error('This backup has no index copy');
  var src = SpreadsheetApp.openById(files.next().getId());
  var safety = makeBackup_('before restore');
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  var done = [];
  try {
    var ss = ss_();
    src.getSheets().forEach(function (s) {
      var name = s.getName(), dst = ss.getSheetByName(name); if (!dst || name === 'Receipt report') return;
      var v = s.getDataRange().getValues();
      dst.clearContents();
      if (v.length && v[0].length) dst.getRange(1, 1, v.length, v[0].length).setValues(v);
      done.push(name + ' (' + Math.max(0, v.length - 1) + ')');
    });
    var js = folder.getFilesByName('settings.json');
    if (js.hasNext()) {
      var st = (JSON.parse(js.next().getBlob().getDataAsString()) || {}).settings || {};
      BACKUP_KEEP_PROPS_.forEach(function (k) { if (st[k] !== undefined) props_().setProperty(k, st[k]); });
    }
    props_().deleteProperty('rcReportHash');
  } finally { lock.releaseLock(); }
  try { buildReceiptReport_(true); } catch (e) {}
  return { restored: done, safety: safety.name };
}

/* ---------------- Emailed receipts and invoices ----------------
 * A forwarded (or labelled) email that reads as a receipt/invoice gets the Receipt tag and a row in Receipts.
 * Text comes from the email body, then from an attached PDF (Drive reads it, scanned PDFs too).
 * Picture for reports: the PDF if there is one, otherwise the email note itself. */
function fwdHeader_(plain) {
  var i = plain.lastIndexOf('Forwarded message'); if (i < 0) return null;
  var blk = plain.slice(i, i + 2000), from = (blk.match(/\nFrom:\s*(.+)/) || [])[1] || '', date = (blk.match(/\nDate:\s*(.+)/) || [])[1] || '';
  var em = (from.match(/<([^>]+)>/) || from.match(/([\w.+-]+@[\w.-]+)/) || [])[1] || '';
  var name = from.replace(/<[^>]*>/g, '').replace(/["']/g, '').trim(); if (name.indexOf('@') >= 0) name = '';
  var d = date ? new Date(date.replace(/\s+at\s+/, ' ')) : null; if (d && isNaN(d.getTime())) d = null;
  var to = blk.search(/\nTo:[^\n]*\n/), start = to >= 0 ? i + to + blk.slice(to + 1).indexOf('\n') + 2 : i + 200;
  return { name: name, email: em.toLowerCase(), date: d, start: start };
}
function pdfText_(fileId) {
  var hdr = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
  var cp = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + fileId + '/copy?ocrLanguage=en&fields=id', { method: 'post', contentType: 'application/json',
    payload: JSON.stringify({ name: 'ArNotes read (temporary)', mimeType: 'application/vnd.google-apps.document' }), headers: hdr, muteHttpExceptions: true });
  if (cp.getResponseCode() !== 200) return '';
  var id = JSON.parse(cp.getContentText()).id;
  try {
    var t = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id + '/export?mimeType=text/plain', { headers: hdr, muteHttpExceptions: true });
    return t.getResponseCode() === 200 ? t.getContentText('UTF-8').replace(/^\uFEFF/, '') : '';
  } finally { UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id, { method: 'delete', headers: hdr, muteHttpExceptions: true }); }
}
function mailVendor_(fh, subj, fromHdr) {
  var generic = /^(no-?reply|noreply|do not reply|info|billing|accounting|accounts?( payable| receivable)?|sales|support|orders?|customer ?service|notifications?|receipts?|invoices?|service|team|hello|admin|office)$/i;
  var name = fh ? fh.name : String(fromHdr || '').replace(/<[^>]*>/g, '').replace(/["']/g, '').trim();
  if (name.indexOf('@') >= 0) name = '';
  if (name && !generic.test(name)) return name.slice(0, 40);
  var m = subj.match(/\b(?:receipt|invoice|order|payment)s? from (.+?)(?:\s*[#(\[].*)?$/i);
  if (m) return m[1].replace(/[.\s]+$/, '').slice(0, 40);
  m = subj.match(/^(?:your\s+)?(.+?)\s+(?:invoice|receipt|order confirmation|statement|bill)\b/i);
  if (m && !/^(your|thank|new|the|an?|order|payment)\b/i.test(m[1]) && m[1].split(' ').length <= 5) return m[1].slice(0, 40);
  var em = fh ? fh.email : senderEmail_(fromHdr), dom = (em.split('@')[1] || '').split('.'), stem = dom.length > 1 ? dom[dom.length - 2] : dom[0] || '';
  return stem ? stem.charAt(0).toUpperCase() + stem.slice(1) : '';
}
function mailReceipt_(m, files, docId) {
  var subj = String(m.getSubject() || '').replace(/^\s*((fwd?|fw|re)\s*:\s*)+/i, '').trim(), plain = String(m.getPlainBody() || ''), fh = fwdHeader_(plain);
  var body = fh ? plain.slice(fh.start) : plain, sig = body.lastIndexOf('\n--');
  if (sig >= 0 && body.length - sig < 600) body = body.slice(0, sig);                      // your own signature
  var pdfs = (files || []).filter(function (f) { return /pdf/i.test(f.getMimeType()) || /\.pdf$/i.test(f.getName()); });
  var hint = /\b(receipt|invoice|inv\b|order|purchase|payment|paid|bill|statement)/i.test(subj + ' ' + pdfs.map(function (f) { return f.getName(); }).join(' '));
  var r = classifyText_(body), text = body, pdfT = '';
  if ((r.kind !== 'receipt' || r.fields.total === null) && pdfs.length) {
    pdfT = pdfText_(pdfs[0].getId());
    var r2 = classifyText_(pdfT);
    if (r2.kind === 'receipt' && r2.fields.total !== null) { r = r2; text = pdfT; }
  }
  if (r.kind !== 'receipt') {
    if (!hint || !moneyIn_(body + '\n' + pdfT).length) return null;
    var both = (body + '\n' + pdfT).split(/\r?\n/).map(function (l) { return l.replace(/\s+/g, ' ').trim(); }).filter(String);
    r = { kind: 'receipt', fields: receiptFields_(both, both.join('\n')) };
  }
  var f = r.fields, sent = (fh && fh.date) || m.getDate(), tz = Session.getScriptTimeZone();
  var date = f.date, dd = date ? new Date(date + 'T12:00:00') : null;
  if (!dd || isNaN(dd.getTime()) || dd > new Date(sent.getTime() + 2 * 864e5) || dd < new Date(sent.getTime() - 400 * 864e5)) date = Utilities.formatDate(sent, tz, 'yyyy-MM-dd');
  var vendor = mailVendor_(fh, subj, m.getFrom()) || f.vendor;
  var pic = pdfs.length ? pdfs[0].getId() : docId;
  return { date: date, vendor: vendor, total: f.total, tax: f.tax, card: f.card || '', pay: f.pay || '', fileId: pic,
    kind: /invoice|\binv\b|statement|bill\b/i.test(subj + ' ' + pdfs.map(function (x) { return x.getName(); }).join(' ')) && !/receipt/i.test(subj) ? 'invoice' : 'receipt',
    check: (!vendor || f.total === null) ? 'check' : '' };
}
function mailReceiptRow_(rc, noteId) {
  return [rc.date, rc.vendor, rc.total === null ? '' : rc.total, rc.tax === null ? '' : rc.tax, rc.card, '', rc.check, noteId, rc.fileId,
    'https://drive.google.com/file/d/' + rc.fileId + '/view', new Date().toISOString(), rc.pay, '', '', rc.kind];
}
/** Read email notes already in ArNotes as receipts (also the "It's a receipt" button). Returns what was found for each. */
function api_mailReceiptFor(noteIds, force) {
  var want = {}; (noteIds || []).forEach(function (id) { want[id] = 1; });
  var have = {}, sh = receiptSheet_(), k = RECEIPT_COLS.indexOf('noteId');
  if (sh.getLastRow() > 1) sh.getRange(2, k + 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r) { have[String(r[0])] = 1; });
  var atts = {}; readTable_('Attachments').forEach(function (a) { var id = String(a.noteId); (atts[id] = atts[id] || []).push(a); });
  var out = [], start = Date.now();
  readTable_('Notes').forEach(function (n) {
    if (!want[n.id] || Date.now() - start > 200000) return;
    if (have[n.id]) { out.push({ id: n.id, title: String(n.title), already: true }); return; }
    var tid = (String(n.sourceUrl || '').match(/#all\/([\w-]+)/) || [])[1]; if (!tid) { out.push({ id: n.id, title: String(n.title), error: 'not an email' }); return; }
    try {
      var msgs = gmailThread_(tid).messages, m = msgs[msgs.length - 1];
      var files = (atts[n.id] || []).map(function (a) { try { return DriveApp.getFileById(String(a.fileId)); } catch (e) { return null; } }).filter(Boolean);
      var rc = mailReceipt_(m, files, String(n.docId));
      if (!rc && force) rc = { date: Utilities.formatDate(m.getDate(), Session.getScriptTimeZone(), 'yyyy-MM-dd'), vendor: mailVendor_(fwdHeader_(m.getPlainBody() || ''), String(m.getSubject()).replace(/^\s*((fwd?|fw|re)\s*:\s*)+/i, ''), m.getFrom()), total: null, tax: null, card: '', pay: '', fileId: files.length ? files[0].getId() : String(n.docId), kind: 'receipt', check: 'check' };
      if (!rc) { out.push({ id: n.id, title: String(n.title), receipt: false }); return; }
      sh.appendRow(mailReceiptRow_(rc, n.id)); have[n.id] = 1;
      api_batchUpdate([n.id], { addTags: ['Receipt'] });
      out.push({ id: n.id, title: String(n.title), receipt: true, fields: rc });
    } catch (e) { out.push({ id: n.id, title: String(n.title), error: String(e.message || e) }); }
  });
  try { buildReceiptReport_(); } catch (e) {}
  return out;
}

/* ---------------- Print ----------------
 * Google Docs (notes and linked Docs) are combined into one PDF; other files come back as their own PDF/file.
 */
/* ---------- Downloads: the app pulls original files in 6 MB pieces (works for big videos too) ---------- */
var DL_CHUNK_ = 6 * 1024 * 1024;
function driveGet_(path, headers) {
  return UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + path, { headers: Object.assign({ Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, headers || {}), muteHttpExceptions: true });
}
/** Name, type and size of each file (photos, videos, attachments). */
function api_dlMeta(ids) {
  return (ids || []).slice(0, 500).map(function (id) {
    var r = driveGet_(encodeURIComponent(id) + '?fields=id,name,mimeType,size&supportsAllDrives=true');
    if (r.getResponseCode() !== 200) return { id: id, error: 'not found' };
    var m = JSON.parse(r.getContentText());
    return { id: id, name: m.name, mime: m.mimeType, size: +m.size || 0, google: /^application\/vnd\.google-apps\./.test(m.mimeType) };
  });
}
/** One piece of a file: {b64, size, next} — next is null when this was the last piece. */
function api_dlChunk(id, offset) {
  offset = +offset || 0;
  var r = driveGet_(encodeURIComponent(id) + '?alt=media&supportsAllDrives=true', { Range: 'bytes=' + offset + '-' + (offset + DL_CHUNK_ - 1) });
  var c = r.getResponseCode(); if (c !== 200 && c !== 206) throw new Error('Could not read the file (' + c + ')');
  var bytes = r.getContent(), h = r.getAllHeaders(), cr = String(h['Content-Range'] || h['content-range'] || ''), m = cr.match(/\/(\d+)$/);
  var size = m ? +m[1] : offset + bytes.length, end = offset + bytes.length;
  return { b64: Utilities.base64Encode(bytes), size: size, next: end < size ? end : null };
}
/** A note as a PDF (same layout as Print), plus its attachments' file ids for the app to fetch. Linked non-Google files come back as their original file. */
function api_notePdf(id) {
  var r = api_printPdf([id]), f = (r.files || [])[0] || {};
  var atts = readTable_('Attachments').filter(function (a) { return a.noteId === id; }).map(function (a) { return { id: a.fileId, name: String(a.filename) }; });
  if (f.tooBig || f.error) { var n = readTable_('Notes').filter(function (x) { return x.id === id; })[0]; return { fileId: n && n.docId, name: f.name, atts: atts }; }
  return { name: f.name, mime: f.mime, b64: f.b64, atts: atts };
}
function exportPdf_(id) {
  var r = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id + '/export?mimeType=application/pdf',
    { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw new Error('PDF export failed (' + r.getResponseCode() + ')');
  return r.getContent();
}

function api_printPdf(ids) {
  var byId = {}; readTable_('Notes').forEach(function (n) { byId[n.id] = n; });
  var docs = [], others = [], out = { files: [] }, T = DocumentApp.ElementType;
  (ids || []).forEach(function (id) {
    var n = byId[id]; if (!n) return;
    var mt = ''; try { mt = DriveApp.getFileById(n.docId).getMimeType(); } catch (e) { return; }
    (mt === MimeType.GOOGLE_DOCS ? docs : others).push({ n: n, mt: mt });
  });
  if (docs.length) {
    var tmp = DocumentApp.create('ArNotes print'), body = tmp.getBody();
    docs.forEach(function (d, i) {
      if (i) body.appendPageBreak();
      body.appendParagraph(String(d.n.title)).setHeading(DocumentApp.ParagraphHeading.HEADING1);
      var src = DocumentApp.openById(d.n.docId).getBody();
      for (var k = 0; k < src.getNumChildren(); k++) {
        var el = src.getChild(k), ty = el.getType();
        if (k === 0 && ty === T.PARAGRAPH && /^Notebook:/.test(el.asParagraph().getText())) continue;
        try {
          if (ty === T.PARAGRAPH) body.appendParagraph(el.copy().asParagraph());
          else if (ty === T.LIST_ITEM) body.appendListItem(el.copy().asListItem());
          else if (ty === T.TABLE) body.appendTable(el.copy().asTable());
          else if (ty === T.PAGE_BREAK) body.appendPageBreak();
        } catch (e) {}
      }
    });
    try { var p0 = body.getChild(0); if (p0.getType() === T.PARAGRAPH && !p0.asParagraph().getText() && body.getNumChildren() > 1) body.removeChild(p0); } catch (e) {}
    tmp.saveAndClose();
    try {
      var pdf = exportPdf_(tmp.getId());
      out.files.push({ name: docs.length > 1 ? 'ArNotes - ' + docs.length + ' notes.pdf' : String(docs[0].n.title) + '.pdf', mime: 'application/pdf', count: docs.length, b64: Utilities.base64Encode(pdf) });
    } finally { DriveApp.getFileById(tmp.getId()).setTrashed(true); }
  }
  others.forEach(function (o) {
    var f = DriveApp.getFileById(o.n.docId), name = String(o.n.title), b, mt = o.mt;
    try {
      if (/^application\/vnd\.google-apps\./.test(mt)) { b = exportPdf_(o.n.docId); mt = 'application/pdf'; name += '.pdf'; }
      else { if (f.getSize() > 20 * 1024 * 1024) { out.files.push({ name: f.getName(), tooBig: true, url: f.getUrl() }); return; } b = f.getBlob().getBytes(); mt = f.getMimeType(); name = f.getName(); }
      out.files.push({ name: name, mime: mt, count: 1, b64: Utilities.base64Encode(b) });
    } catch (e) { out.files.push({ name: name, error: String(e.message || e), url: f.getUrl() }); }
  });
  return out;
}

/* ---- Drive browser for the "Link Drive files" dialog ----
 * where: 'root' (My Drive), 'shared' (Shared with me) or a folder id; q: search by name instead.
 */
function driveApi_(path) {
  var r = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/' + path, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw new Error('Drive error ' + r.getResponseCode());
  return JSON.parse(r.getContentText());
}

function api_driveList(where, q) {
  where = where || 'root';
  var FOLDER = 'application/vnd.google-apps.folder', p = props_();
  var arnoteRoot = p.getProperty('rootId');
  var myRoot = p.getProperty('myDriveRoot');
  if (!myRoot) { myRoot = driveApi_('files/root?fields=id').id; p.setProperty('myDriveRoot', myRoot); }
  var query;
  if (q) query = "name contains '" + String(q).replace(/\\/g, '\\\\').replace(/'/g, "\\'") + "' and trashed = false";
  else if (where === 'shared') query = 'sharedWithMe and trashed = false';
  else query = "'" + (where === 'root' ? myRoot : where) + "' in parents and trashed = false";
  var res = driveApi_('files?pageSize=300&orderBy=folder,name_natural&supportsAllDrives=true&includeItemsFromAllDrives=true' +
    '&fields=files(id,name,mimeType,modifiedTime,shortcutDetails,owners(emailAddress))&q=' + encodeURIComponent(query));
  var linked = {}; readTable_('Notes', true).forEach(function (n) { if (n.source === 'link') linked[n.docId] = 1; });
  var synced = {}; watchList_().forEach(function (id) { synced[id] = 1; });
  var items = (res.files || []).map(function (f) {
    var id = f.id, mt = f.mimeType;
    if (mt === 'application/vnd.google-apps.shortcut' && f.shortcutDetails) { id = f.shortcutDetails.targetId; mt = f.shortcutDetails.targetMimeType; }
    return { id: id, name: f.name, folder: mt === FOLDER, mime: mt, modified: f.modifiedTime, owner: f.owners && f.owners[0] && f.owners[0].emailAddress,
      linked: !!linked[id], synced: !!synced[id] };
  }).filter(function (x) { return x.id !== arnoteRoot; });   // don't offer ArNotes' own folder
  items.sort(function (a, b) { return (b.folder - a.folder) || a.name.localeCompare(b.name, undefined, { numeric: true }); });
  // breadcrumb for a folder: walk up to My Drive (or to the top of a shared folder)
  var path = [];
  if (!q && where !== 'root' && where !== 'shared') {
    var id = where, guard = 0;
    while (id && id !== myRoot && guard++ < 12) {
      var f = null; try { f = driveApi_('files/' + id + '?supportsAllDrives=true&fields=id,name,parents'); } catch (e) {}
      if (!f) break;   // parent not visible to this account (e.g. inside someone else's drive)
      path.unshift({ id: f.id, name: f.name });
      id = f.parents && f.parents[0];
    }
    if (id !== myRoot) path.unshift({ id: 'shared', name: 'Shared with me' });
  }
  return { where: where, q: q || '', path: path, items: items, synced: !!synced[where] };
}

/* ---------------- Account tags ----------------
 * Linked files get a tag for the Google account that owns them (under the parent tag "Accounts").
 * The tag is an ordinary tag: rename it on the Tags page and the account keeps using the new name.
 * Map lives in Script Property 'accountTags' {email: tagName}; '' means "don't tag this account".
 */
function accountMap_() { try { return JSON.parse(props_().getProperty('accountTags') || '{}'); } catch (e) { return {}; } }
function saveAccountMap_(m) { props_().setProperty('accountTags', JSON.stringify(m)); }

/** A plain, readable tag for a Google account: brewhouse@… → "Brewhouse", brian.arnett@gmail.com → "Brian Arnett"
 * (the business name is added only if that name is already taken). */
function defaultAccountTag_(email) {
  var parts = String(email).toLowerCase().split('@'), dom = (parts[1] || '').split('.')[0];
  var cap = function (x) { return x.split(/[._\-+]+/).filter(String).map(function (w) { return w.charAt(0).toUpperCase() + w.slice(1); }).join(' '); };
  var name = cap(parts[0]) || 'Account', taken = {};
  readTable_('Tags').forEach(function (t) { taken[String(t.name).toLowerCase()] = 1; });
  var m = accountMap_(); Object.keys(m).forEach(function (e) { if (e !== email && m[e]) taken[String(m[e]).toLowerCase()] = 1; });
  if (taken[name.toLowerCase()] && dom && dom !== 'gmail' && dom !== 'googlemail') name += ' ' + cap(dom);
  return name;
}

function accountTagFor_(email) {
  if (!email) return '';
  var m = accountMap_();
  if (!(email in m)) {
    m[email] = defaultAccountTag_(email);
    saveAccountMap_(m);
    var par = accountParent_(m); if (par) ensureTagParent_(par, ''); ensureTagParent_(m[email], par);
  }
  return m[email];
}

/** New account tags go wherever the existing ones live (so renaming or moving "Accounts" is respected). */
function accountParent_(m) {
  var parent = {}; readTable_('Tags').forEach(function (t) { parent[String(t.name)] = String(t.parent || ''); });
  for (var e in m) if (m[e] && parent.hasOwnProperty(m[e])) return parent[m[e]];
  return 'Google Drive Accounts';
}

function fileOwner_(f) { try { var o = f.getOwner(); return o ? o.getEmail() : ''; } catch (e) { return ''; } }

/** Settings → Accounts: tags any linked notes that don't have their account tag yet, then lists accounts. */
function api_accounts() {
  var t = notesTable_(), counts = {}, start = Date.now();
  t.rows.forEach(function (r, i) {
    if (r[col_('source')] !== 'link') return;
    var email = String(r[col_('author')] || '');
    if (!email && Date.now() - start < 60000) {
      try { email = fileOwner_(DriveApp.getFileById(r[col_('docId')])); } catch (e) {}
      if (email) t.sh.getRange(i + 2, col_('author') + 1).setValue(email);
    }
    if (!email) return;
    counts[email] = (counts[email] || 0) + 1;
    var tag = accountTagFor_(email), tags = splitTags_(r[col_('tags')]);
    if (tag && tags.indexOf(tag) < 0) { tags.push(tag); t.sh.getRange(i + 2, col_('tags') + 1).setValue(tags.join(TAG_SEP)); }
  });
  var m = accountMap_();
  return Object.keys(m).map(function (e) { return { email: e, tag: m[e], count: counts[e] || 0 }; })
    .sort(function (a, b) { return b.count - a.count; });
}

/** Keep account tags and share links pointing at the right tag after a rename / delete. */
function tagRenamed_(oldName, newName) {
  retagPhotos_(function (tg) { var out = []; tg.forEach(function (g) { g = g === oldName ? newName : g; if (out.indexOf(g) < 0) out.push(g); }); return out; });
  var m = accountMap_(), ch = false;
  Object.keys(m).forEach(function (e) { if (m[e] === oldName) { m[e] = newName; ch = true; } });
  if (ch) saveAccountMap_(m);
  var s = shares_(), ch2 = false;
  s.forEach(function (x) { if (x.tag === oldName) { x.tag = newName; ch2 = true; } });
  if (ch2) saveShares_(s);
  var rc = receiptCfg_(), ch3 = false;
  rc.cols.forEach(function (c) { if (c.parent === oldName) { c.parent = newName; ch3 = true; } });
  if (ch3) props_().setProperty('receiptCfg', JSON.stringify(rc));
}
function tagDeleted_(name) {
  retagPhotos_(function (tg) { return tg.filter(function (g) { return g !== name; }); });
  var m = accountMap_(), ch = false;
  Object.keys(m).forEach(function (e) { if (m[e] === name) { m[e] = ''; ch = true; } });   // stop tagging that account
  if (ch) saveAccountMap_(m);
  var s = shares_(), ch2 = false;
  s.forEach(function (x) { if (x.tag === name && x.active) { x.active = false; ch2 = true; } });
  if (ch2) saveShares_(s);
}

/* ---------------- Share links ----------------
 * A share link shows one tag's notes (including its sub-tags) read-only: list, preview, print, attachments.
 * Each link has its own secret token; the app sends {s: token, fn: 'share_x'} instead of the private key.
 * Script Property 'shares' = [{id, token, tag, label, created, active}]
 */
function shares_() { try { return JSON.parse(props_().getProperty('shares') || '[]'); } catch (e) { return []; } }
function saveShares_(s) { props_().setProperty('shares', JSON.stringify(s)); }

function shareScope_(tag) {
  var kids = {}; readTable_('Tags').forEach(function (t) { var p = String(t.parent || ''); (kids[p] = kids[p] || []).push(String(t.name)); });
  var set = {}; (function walk(x) { set[x] = 1; (kids[x] || []).forEach(walk); })(tag);
  var notes = readTable_('Notes').filter(function (n) { return splitTags_(n.tags).some(function (g) { return set[g]; }); });
  var ids = {}; notes.forEach(function (n) { ids[n.id] = n; });
  return { notes: notes, ids: ids, set: set };
}

function api_shares() {
  var counts = {};
  return shares_().map(function (s) {
    if (!(s.tag in counts)) counts[s.tag] = shareScope_(s.tag).notes.length;
    return { id: s.id, token: s.token, tag: s.tag, label: s.label, created: s.created, active: !!s.active, count: counts[s.tag] };
  });
}

function api_createShare(tag, label) {
  tag = String(tag || '').trim(); if (!tag) throw new Error('Pick a tag to share');
  var s = shares_();
  var token = Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid() + Date.now())).replace(/=+$/, '');
  var x = { id: Utilities.getUuid().slice(0, 8), token: token, tag: tag, label: String(label || '').trim() || 'Shared link', created: new Date().toISOString(), active: true };
  s.push(x); saveShares_(s);
  x.count = shareScope_(tag).notes.length;
  return x;
}

function api_updateShare(id, ch) {
  var s = shares_(), x = s.filter(function (y) { return y.id === id; })[0];
  if (!x) throw new Error('Link not found');
  if (ch.label !== undefined) x.label = String(ch.label).trim() || x.label;
  if (ch.active !== undefined) x.active = !!ch.active;
  saveShares_(s); return true;
}

function api_deleteShare(id) { saveShares_(shares_().filter(function (y) { return y.id !== id; })); return true; }

/** Everything a share link is allowed to do. Nothing outside the shared tag is reachable. */
function shareDispatch_(token, fn, a) {
  var sh = shares_().filter(function (x) { return x.token === token; })[0];
  if (!sh || !sh.active) throw new Error('This link has been switched off. Ask the person who shared it for a new one.');
  var sc = shareScope_(sh.tag);
  function inScope(id) { return !!sc.ids[id]; }
  if (fn === 'share_info') return { label: sh.label, tag: sh.tag, count: sc.notes.length };
  if (fn === 'share_list') return sc.notes.map(function (n) {
    return { id: n.id, title: String(n.title), updated: iso_(n.updated), created: iso_(n.created), link: n.source === 'link', att: +n.attachments || 0,
      tags: splitTags_(n.tags).filter(function (g) { return sc.set[g]; }) };
  });
  if (fn === 'share_view') {
    if (!inScope(a[0])) throw new Error('Not part of this shared list');
    var v = api_noteView(a[0], { embed: true });   // guests aren't signed in to Drive: send the picture itself
    return { html: v.html, atts: (v.atts || []).map(function (x) { return { fileId: x.fileId, filename: x.filename, bytes: x.bytes, mime: x.mime }; }) };
  }
  if (fn === 'share_print') return api_printPdf((a[0] || []).filter(inScope));
  if (fn === 'share_thumbs') return api_thumbs((a[0] || []).filter(inScope));
  if (fn === 'share_att') {
    if (!inScope(a[0])) throw new Error('Not part of this shared list');
    var att = readTable_('Attachments').filter(function (x) { return x.noteId === a[0] && x.fileId === a[1]; })[0];
    if (!att) throw new Error('Attachment not found');
    var f = DriveApp.getFileById(att.fileId);
    if (f.getSize() > 20 * 1024 * 1024) throw new Error('This file is too big to open here');
    return { name: f.getName(), mime: f.getMimeType(), b64: Utilities.base64Encode(f.getBlob().getBytes()) };
  }
  throw new Error('Not allowed');
}

/** Where a linked file lives: owning account and folder path (cached 6 hours). */
function linkLocation_(id) {
  var cache = CacheService.getScriptCache(), key = 'loc:' + id, hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  var out = null;
  try {
    var f = driveApi_('files/' + id + '?supportsAllDrives=true&fields=name,parents,driveId,owners(emailAddress,displayName,me)');
    var o = (f.owners || [])[0] || {};
    var path = [], pid = f.parents && f.parents[0], guard = 0, top = null;
    while (pid && guard++ < 15) {
      var p = null; try { p = driveApi_('files/' + pid + '?supportsAllDrives=true&fields=id,name,parents'); } catch (e) {}
      if (!p) break;
      path.unshift({ id: p.id, name: p.name }); top = p;
      pid = p.parents && p.parents[0];
    }
    // Reached the account's own My Drive only if the top folder has no parent and the file is ours; otherwise the
    // folders above are in someone else's Drive and not visible from here.
    var myRoot = props_().getProperty('myDriveRoot');
    var full = !!top && (top.id === myRoot || (!pid && !!o.me));
    out = { owner: o.emailAddress || '', ownerName: o.displayName || '', me: !!o.me, shared: !!f.driveId, path: path, partial: !full };
  } catch (e) { out = null; }
  if (out) cache.put(key, JSON.stringify(out), 21600);
  return out;
}

/** Cabinet → By Drive: for every linked note, the owning account and its folder chain (parallel Drive calls, cached 6 hours). */
function api_linkTree() {
  var notes = readTable_('Notes', true).filter(function (n) { return n.source === 'link'; });
  var cache = CacheService.getScriptCache(), hdr = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
  var base = 'https://www.googleapis.com/drive/v3/files/';
  function fetchMany(ids, fields) {
    var out = {};
    for (var i = 0; i < ids.length; i += 50) {
      var part = ids.slice(i, i + 50);
      var res = UrlFetchApp.fetchAll(part.map(function (id) {
        return { url: base + id + '?supportsAllDrives=true&fields=' + encodeURIComponent(fields), headers: hdr, muteHttpExceptions: true };
      }));
      res.forEach(function (r, k) { out[part[k]] = r.getResponseCode() === 200 ? JSON.parse(r.getContentText()) : null; });
    }
    return out;
  }
  function cachedMany(prefix, ids, fields, shape) {
    var out = {}, need = [], got = {};
    for (var i = 0; i < ids.length; i += 100) {
      var g = cache.getAll(ids.slice(i, i + 100).map(function (id) { return prefix + id; }));
      for (var key in g) got[key] = g[key];
    }
    ids.forEach(function (id) { var v = got[prefix + id]; if (v) out[id] = JSON.parse(v); else need.push(id); });
    if (need.length) {
      var f = fetchMany(need, fields), put = {};
      need.forEach(function (id) { out[id] = shape(f[id]); put[prefix + id] = JSON.stringify(out[id]); });
      try { cache.putAll(put, 21600); } catch (e) {}
    }
    return out;
  }
  var docIds = []; notes.forEach(function (n) { if (docIds.indexOf(n.docId) < 0) docIds.push(n.docId); });
  var files = cachedMany('lt:', docIds, 'parents,owners(emailAddress),driveId', function (f) {
    return f ? { owner: (f.owners && f.owners[0] && f.owners[0].emailAddress) || '', parent: (f.parents || [])[0] || '', drive: f.driveId || '' } : { owner: '', parent: '', drive: '' };
  });
  var folders = {}, level = [];
  docIds.forEach(function (d) { var p = files[d].parent; if (p && level.indexOf(p) < 0) level.push(p); });
  for (var depth = 0; depth < 15 && level.length; depth++) {
    var got = cachedMany('lf:', level, 'name,parents', function (f) { return f ? { name: f.name, parent: (f.parents || [])[0] || '' } : { name: null, parent: '' }; });
    var next = [];
    level.forEach(function (id) { folders[id] = got[id]; var p = got[id].parent; if (p && !folders[p] && next.indexOf(p) < 0) next.push(p); });
    level = next;
  }
  var p = props_(), root = p.getProperty('myDriveRoot');
  if (!root) { try { root = driveApi_('files/root?fields=id').id; p.setProperty('myDriveRoot', root); } catch (e) {} }
  var out = {};
  notes.forEach(function (n) { out[n.id] = files[n.docId]; });
  return { root: root || '', me: Session.getEffectiveUser().getEmail(), notes: out, folders: folders };
}

/* ---------------- Photos ----------------
 * Photos stay where they are in Drive (the "ArNotes Photos" folder and everything under it). ArNotes keeps only an index
 * in the Photos sheet: tags, inbox/filed, and when each photo was taken. Nothing is copied.
 */
var PHOTO_COLS = ['fileId', 'name', 'taken', 'mime', 'folder', 'tags', 'status', 'added', 'w', 'h', 'scan', 'lat', 'lng', 'town', 'region'];

function photoSheet_() {
  var sh = ensureSheet_('Photos', PHOTO_COLS);
  if (!props_().getProperty('photoFmt')) { sh.getRange('A:G').setNumberFormat('@'); props_().setProperty('photoFmt', '1'); }   // keep dates/ids as plain text
  if (sh.getLastColumn() < PHOTO_COLS.length || sh.getRange(1, PHOTO_COLS.length).getValue() !== PHOTO_COLS[PHOTO_COLS.length - 1]) sh.getRange(1, 1, 1, PHOTO_COLS.length).setValues([PHOTO_COLS]).setFontWeight('bold');
  return sh;
}

function photoRoot_() {
  var p = props_(), id = p.getProperty('photoRootId');
  if (id) { try { var f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  var it = DriveApp.getRootFolder().getFoldersByName('ArNotes Photos');
  var folder = it.hasNext() ? it.next() : DriveApp.getRootFolder().createFolder('ArNotes Photos');
  p.setProperty('photoRootId', folder.getId());
  return folder;
}

/** "2019:07:04 12:34:56" (camera) → ISO; otherwise a date in the file name (IMG_20190704_123456, PXL_…, 2019-07-04 …). */
function photoTaken_(f, path) {
  var t = f.imageMediaMetadata && f.imageMediaMetadata.time;
  var m = t && String(t).match(/^(\d{4}):(\d\d):(\d\d)[ T](\d\d):(\d\d):(\d\d)/);
  if (m && +m[1] > 1980) return m[1] + '-' + m[2] + '-' + m[3] + 'T' + m[4] + ':' + m[5] + ':' + m[6];
  m = String(f.name).match(/(19[89]\d|20\d\d)[-_.]?(0[1-9]|1[0-2])[-_.]?(0[1-9]|[12]\d|3[01])(?:[-_ T.]?([01]\d|2[0-3])[-_.:]?([0-5]\d)[-_.:]?([0-5]\d))?/);
  if (m) return m[1] + '-' + m[2] + '-' + m[3] + 'T' + (m[4] || '12') + ':' + (m[5] || '00') + ':' + (m[6] || '00');
  m = String(path || '').match(/Photos from ((?:19|20)\d\d)\b/);     // Google Takeout year folder: no camera date, no date in the name
  if (m) return m[1] + '-01-01T00:00:00';
  return String(f.createdTime || '').slice(0, 19);
}

/** Find new photos/videos under ArNotes Photos (all sub-folders) and add them to the index; drop ones that were deleted. */
function syncPhotos_(start) {
  start = start || Date.now();
  var root = photoRoot_().getId(), sh = photoSheet_();
  var vals = sh.getDataRange().getValues(); vals.shift();
  var known = {}; vals.forEach(function (r, i) { known[r[0]] = i; });
  var seen = {}, add = [], fix = [], queue = [{ id: root, path: '' }], complete = true, now = new Date().toISOString();
  while (queue.length) {
    if (Date.now() - start > 240000) { complete = false; break; }
    var dir = queue.shift(), token = '';
    do {
      var res = driveApi_('files?pageSize=1000&supportsAllDrives=true&includeItemsFromAllDrives=true&q=' +
        encodeURIComponent("'" + dir.id + "' in parents and trashed = false") +
        '&fields=' + encodeURIComponent('nextPageToken,files(id,name,mimeType,createdTime,imageMediaMetadata(time,width,height,location),videoMediaMetadata(width,height))') +
        (token ? '&pageToken=' + token : ''));
      (res.files || []).forEach(function (f) {
        if (f.mimeType === 'application/vnd.google-apps.folder') { queue.push({ id: f.id, path: dir.path ? dir.path + '/' + f.name : f.name }); return; }
        if (!/^(image|video)\//.test(f.mimeType)) return;          // skip Takeout .json sidecars and anything else
        seen[f.id] = 1;
        if (known[f.id] !== undefined) {                         // already indexed: re-date undated photos from their Takeout year folder
          var ki = known[f.id], t2 = ki >= 0 && /Photos from/.test(dir.path) ? photoTaken_(f, dir.path) : '';
          if (t2 && /-01-01T00:00:00$/.test(t2) && t2 !== String(vals[ki][2])) fix.push([ki + 2, t2]);
          return;
        }
        var md = f.imageMediaMetadata || f.videoMediaMetadata || {};
        var tk = photoTaken_(f, dir.path), recent = tk && (Date.now() - new Date(tk).getTime()) < 60 * 864e5;   // only new photos get read for receipts/cards
        var gl = (f.imageMediaMetadata || {}).location, hasL = gl && (gl.latitude || gl.longitude);
        add.push([f.id, f.name, tk, f.mimeType, dir.path, /^video\//.test(f.mimeType) ? VIDEO_TAG : '', '', now, md.width || '', md.height || '', recent && /^image\//.test(f.mimeType) ? 'q' : '',
          hasL ? Math.round(gl.latitude * 1e5) / 1e5 : (/^image\//.test(f.mimeType) ? '-' : ''), hasL ? Math.round(gl.longitude * 1e5) / 1e5 : '', '', '']);
        known[f.id] = -1;
      });
      token = res.nextPageToken || '';
    } while (token && Date.now() - start < 240000);
    if (token) { complete = false; break; }
  }
  if (add.length <= 25) add.forEach(function (a) {      // a few photos added by hand get read whatever their date; bulk imports and Takeout year folders don't
    if (!a[10] && /^image\//.test(a[3]) && !/^Photos from /.test(a[4])) a[10] = 'q';
  });
  if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, PHOTO_COLS.length).setValues(add);
  fix.forEach(function (x) { sh.getRange(x[0], 3).setValue(x[1]); });
  var removed = 0;
  if (complete) {                                                  // whole tree read: forget photos that are gone
    for (var i = vals.length - 1; i >= 0; i--) if (!seen[vals[i][0]]) { sh.deleteRow(i + 2); removed++; }
  }
  props_().setProperty('photoSync', JSON.stringify({ at: now, complete: complete, added: add.length, removed: removed }));
  return { added: add.length, removed: removed, complete: complete };
}

/**
 * Google Takeout saves every edit as its own file: x.jpg, x-edited.jpg, x-edited(1).jpg …
 * One per shot is kept (the "-edited" version when there is one, as seen in Google Photos);
 * the rest go to Drive trash (recoverable for 30 days) and leave the index. Same shot = same
 * folder, base name, time taken and size, so different photos that share a name are left alone.
 */
function photoDedupe_(budget, dry) {
  var start = Date.now(), rows = photoRows_(), groups = {};
  var byName = {};
  rows.forEach(function (p) {
    var m = p.name.match(/^(.*)(\.[^.]+)$/); if (!m || !p.taken) return;
    var stem = m[1], ed = /-edited/i.test(stem), copies = (stem.match(/\(\d+\)/g) || []).length;
    var base = stem.replace(/-edited/ig, '').replace(/\(\d+\)/g, '').toLowerCase();      // x(0)-edited(1)(1) → x
    var k = [p.folder, base, m[2].toLowerCase()].join('|');
    (byName[k] = byName[k] || []).push({ p: p, ed: ed, rank: (ed ? 0 : 2) * 10 + copies });
  });
  Object.keys(byName).forEach(function (k) {
    var g = byName[k];
    if (g.some(function (x) { return x.ed; })) { groups[k] = g; return; }       // "-edited" means an edit of this shot, even if rotated or cropped
    g.forEach(function (x) {                                                 // plain copies: only when time taken and shape also match
      var k2 = k + '|' + x.p.taken + '|' + [x.p.w, x.p.h].sort().join('x');
      (groups[k2] = groups[k2] || []).push(x);
    });
  });
  var drop = [], keepTags = {}, nGroups = 0;
  Object.keys(groups).forEach(function (k) {
    var g = groups[k]; if (g.length < 2) return;
    nGroups++;
    g.sort(function (a, b) { return a.rank - b.rank || a.p.name.length - b.p.name.length || (a.p.name < b.p.name ? -1 : 1); });
    var keep = g[0].p, tags = keep.tags.slice(), status = keep.status;
    g.slice(1).forEach(function (x) {
      x.p.tags.forEach(function (t) { if (tags.indexOf(t) < 0) tags.push(t); });   // keep any tagging done on a copy
      if (!status && x.p.status) status = x.p.status;
      drop.push(x.p.id);
    });
    if (tags.length !== keep.tags.length || status !== keep.status) keepTags[keep.id] = { tags: tags, status: status };
  });
  // the same shot in two folders (a Takeout copy and a phone upload): same file name, time taken and shape → keep the first one
  var gone1 = {}; drop.forEach(function (id) { gone1[id] = 1; });
  var cross = {};
  rows.forEach(function (p) { if (gone1[p.id] || !p.taken || !p.w) return;
    var k = [p.name.toLowerCase(), p.taken, [p.w, p.h].sort().join('x')].join('|'); (cross[k] = cross[k] || []).push(p); });
  Object.keys(cross).forEach(function (k) {
    var g = cross[k]; if (g.length < 2) return; nGroups++;
    var keep = g[0], kt = keepTags[keep.id] || { tags: keep.tags.slice(), status: keep.status }, ch = !!keepTags[keep.id];
    g.slice(1).forEach(function (p) {
      p.tags.forEach(function (t) { if (kt.tags.indexOf(t) < 0) { kt.tags.push(t); ch = true; } });
      if (!kt.status && p.status) { kt.status = p.status; ch = true; }
      drop.push(p.id);
    });
    if (ch) keepTags[keep.id] = kt;
  });
  if (dry || !drop.length) return { groups: nGroups, extra: drop.length, trashed: 0, left: drop.length };
  var gone = trashFiles_(drop, budget - (Date.now() - start)), n = Object.keys(gone).length;
  dropPhotoRows_(gone, keepTags);
  return { groups: nGroups, extra: drop.length, trashed: n, left: drop.length - n };
}

/** Move Drive files to the trash (restorable for 30 days), 20 at a time. Returns {id:1} for the ones done (or already gone). */
function trashFiles_(ids, budget) {
  var start = Date.now(), gone = {}, tok = ScriptApp.getOAuthToken();
  for (var i = 0; i < ids.length && Date.now() - start < budget; i += 20) {
    var part = ids.slice(i, i + 20);
    UrlFetchApp.fetchAll(part.map(function (id) {
      return { url: 'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(id) + '?supportsAllDrives=true', method: 'patch', contentType: 'application/json',
        payload: JSON.stringify({ trashed: true }), headers: { Authorization: 'Bearer ' + tok }, muteHttpExceptions: true };
    })).forEach(function (r, j) { var c = r.getResponseCode(); if (c === 200 || c === 404) gone[part[j]] = 1; });
  }
  return gone;
}

/** Rewrite the Photos sheet without the given photos (and with any merged tags on the ones kept). */
function dropPhotoRows_(gone, keepTags) {
  keepTags = keepTags || {};
  if (!Object.keys(gone).length && !Object.keys(keepTags).length) return;
  var sh = photoSheet_(), v = sh.getDataRange().getValues(), head = v.shift(); if (!v.length) return;
  var out = v.filter(function (r) { return !gone[r[0]]; }).map(function (r) {
    var kt = keepTags[r[0]]; if (kt) { r[5] = kt.tags.join(TAG_SEP); r[6] = kt.status; }
    return r;
  });
  sh.getRange(2, 1, v.length, head.length).clearContent();
  if (out.length) sh.getRange(2, 1, out.length, head.length).setValues(out);
}

/** Delete photos from the app: files go to Drive trash, rows leave the index. Only files in the Photos index can be deleted. */
function api_photoDelete(ids) {
  var known = {}; photoRows_().forEach(function (p) { known[p.id] = 1; });
  ids = (ids || []).map(String).filter(function (id) { return known[id]; });
  if (!ids.length) return { deleted: 0 };
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { var gone = trashFiles_(ids, 240000); dropPhotoRows_(gone); return { deleted: Object.keys(gone).length, failed: ids.length - Object.keys(gone).length }; }
  finally { lock.releaseLock(); }
}

/** Videos get the "Videos" tag (new ones on sync; this catches up the ones already indexed). */
var VIDEO_TAG = 'Videos';
/** Still needs tagging: no tags except the automatic Videos tag. */
function untagged_(p) { return !p.tags.some(function (t) { return t !== VIDEO_TAG; }); }
function api_photoTagVideos() {
  ensureTags_([VIDEO_TAG]);
  var sh = photoSheet_(); if (sh.getLastRow() < 2) return 0;
  var rng = sh.getRange(2, 1, sh.getLastRow() - 1, 6), v = rng.getValues(), n = 0;
  v.forEach(function (r) { var t = splitTags_(r[5]); if (/^video\//.test(r[3]) && t.indexOf(VIDEO_TAG) < 0) { t.push(VIDEO_TAG); r[5] = t.join(TAG_SEP); n++; } });
  if (n) sh.getRange(2, 6, v.length, 1).setValues(v.map(function (r) { return [r[5]]; }));
  return n;
}

function api_photoDedupe(dry) {          // the 15-minute sync holds the same lock while it rewrites the Photos sheet
  var lock = LockService.getScriptLock(); if (!lock.tryLock(30000)) throw new Error('Photos are syncing; try again in a minute');
  try { return photoDedupe_(200000, dry); } finally { lock.releaseLock(); }
}

/* ---------- Adding photos from the app (photo picker or the phone's Share menu) ---------- */
function photoPhoneFolder_() {
  var p = props_(), id = p.getProperty('photoPhoneId');
  if (id) { try { var f0 = DriveApp.getFolderById(id); if (!f0.isTrashed()) return f0; } catch (e) {} }
  var root = photoRoot_(), it = root.getFoldersByName('Phone');
  var f = it.hasNext() ? it.next() : root.createFolder('Phone');
  p.setProperty('photoPhoneId', f.getId()); return f;
}

/**
 * files: [{name, size, type, modified}]. For each: {skip: true} when the same name and size is already in ArNotes,
 * otherwise {url} — a Drive upload address the app sends the file to directly (no size limit, nothing passes through here).
 */
function api_photoUploadStart(files, origin) {
  files = (files || []).slice(0, 30);
  var known = {}; photoRows_().forEach(function (p) { known[p.id] = 1; });
  var tok = ScriptApp.getOAuthToken(), folder = photoPhoneFolder_().getId();
  var look = UrlFetchApp.fetchAll(files.map(function (f) {
    var q = "name = '" + String(f.name).replace(/\\/g, '\\\\').replace(/'/g, "\\'") + "' and trashed = false";
    return { url: 'https://www.googleapis.com/drive/v3/files?pageSize=50&fields=files(id,size)&q=' + encodeURIComponent(q), headers: { Authorization: 'Bearer ' + tok }, muteHttpExceptions: true };
  }));
  var need = [], out = files.map(function (f, i) {
    var r = {}; try { r = JSON.parse(look[i].getContentText()); } catch (e) {}
    if ((r.files || []).some(function (x) { return known[x.id] && +x.size === +f.size; })) return { skip: true };
    need.push(i); return null;
  });
  var starts = UrlFetchApp.fetchAll(need.map(function (i) {
    var f = files[i], meta = { name: String(f.name), parents: [folder] };
    if (f.type) meta.mimeType = f.type;
    if (+f.modified) meta.modifiedTime = new Date(+f.modified).toISOString();
    var h = { Authorization: 'Bearer ' + tok, 'X-Upload-Content-Type': f.type || 'application/octet-stream', 'X-Upload-Content-Length': String(+f.size) };
    if (origin) h.Origin = String(origin);
    return { url: 'https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&supportsAllDrives=true&fields=id', method: 'post',
      contentType: 'application/json; charset=UTF-8', payload: JSON.stringify(meta), headers: h, muteHttpExceptions: true };
  }));
  need.forEach(function (i, j) {
    var hd = starts[j].getAllHeaders ? starts[j].getAllHeaders() : starts[j].getHeaders(), loc = hd.Location || hd.location;
    out[i] = loc ? { url: String(loc) } : { error: 'Drive refused the upload (' + starts[j].getResponseCode() + ')' };
  });
  return out;
}

/** Fallback when the browser can't send to Drive directly: the file comes through here (fine for photos, not big videos). */
function api_photoUploadSmall(name, mime, b64) {
  var f = photoPhoneFolder_().createFile(Utilities.newBlob(Utilities.base64Decode(b64), mime || 'application/octet-stream', name));
  return f.getId();
}

/** Add just-uploaded files to the Photos index right away. items: [{id, modified}] */
function api_photoUploadDone(items) {
  items = (items || []).filter(function (x) { return x && x.id; });
  if (!items.length) return 0;
  var tok = ScriptApp.getOAuthToken(), tz = Session.getScriptTimeZone(), now = new Date().toISOString();
  var res = UrlFetchApp.fetchAll(items.map(function (x) {
    return { url: 'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(x.id) + '?supportsAllDrives=true&fields=' +
      encodeURIComponent('id,name,mimeType,createdTime,imageMediaMetadata(time,width,height,location),videoMediaMetadata(width,height)'), headers: { Authorization: 'Bearer ' + tok }, muteHttpExceptions: true };
  }));
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sh = photoSheet_(), known = {}; photoRows_().forEach(function (p) { known[p.id] = 1; });
    var add = [];
    res.forEach(function (r, i) {
      if (r.getResponseCode() !== 200) return;
      var f = JSON.parse(r.getContentText()); if (known[f.id] || !/^(image|video)\//.test(f.mimeType)) return;
      var tk = photoTaken_(f, 'Phone');
      if (tk === String(f.createdTime || '').slice(0, 19) && +items[i].modified)      // no camera date and no date in the name: use the phone's file date
        tk = Utilities.formatDate(new Date(+items[i].modified), tz, "yyyy-MM-dd'T'HH:mm:ss");
      var md = f.imageMediaMetadata || f.videoMediaMetadata || {}, recent = tk && (Date.now() - new Date(tk).getTime()) < 60 * 864e5;
      var gl = (f.imageMediaMetadata || {}).location, hasL = gl && (gl.latitude || gl.longitude);
      add.push([f.id, f.name, tk, f.mimeType, 'Phone', /^video\//.test(f.mimeType) ? VIDEO_TAG : '', '', now, md.width || '', md.height || '', /^image\//.test(f.mimeType) ? 'q' : '',
        hasL ? Math.round(gl.latitude * 1e5) / 1e5 : (/^image\//.test(f.mimeType) ? '-' : ''), hasL ? Math.round(gl.longitude * 1e5) / 1e5 : '', '', '']);   // you picked these: read them whatever their date
      known[f.id] = 1;
    });
    if (add.length) { if (add.some(function (a) { return a[5]; })) ensureTags_([VIDEO_TAG]); sh.getRange(sh.getLastRow() + 1, 1, add.length, PHOTO_COLS.length).setValues(add); }
    return add.length;
  } finally { lock.releaseLock(); }
}

/* ---------------- Photo locations ----------------
 * Each photo keeps its GPS spot (from the photo itself) and a town name looked up once per ~2 km square.
 * Columns: lat, lng ('-' = checked, no location), town, region (US state like "WV", or the country abroad).
 * Your own named places (Script Property 'places': [{name, lat, lng, r (metres)}]) are matched when read, never stored per photo.
 */
function geoKey_(lat, lng) { return (Math.round(lat * 50) / 50).toFixed(2) + ',' + (Math.round(lng * 50) / 50).toFixed(2); }
function geoCache_() {
  var sh = ensureSheet_('GeoCache', ['key', 'town', 'region']), map = {}, add = [];
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(function (r) { map[String(r[0])] = { town: String(r[1]), region: String(r[2]) }; });
  return { map: map, add: function (k, c) { map[k] = c; add.push([k, c.town, c.region]); },
    save: function () { if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 3).setValues(add); add = []; } };
}
function reverseGeo_(lat, lng) {
  var r = Maps.newGeocoder().reverseGeocode(lat, lng);
  if (r.status === 'OVER_QUERY_LIMIT' || r.status === 'REQUEST_DENIED') throw new Error(r.status);
  var res = r.results || [];
  function find(type, short) { for (var i = 0; i < res.length; i++) { var cs = res[i].address_components || []; for (var j = 0; j < cs.length; j++) if (cs[j].types.indexOf(type) >= 0) return short ? cs[j].short_name : cs[j].long_name; } return ''; }
  var country = find('country', true);
  var town = find('locality') || find('postal_town') || find('administrative_area_level_3') || find('administrative_area_level_2') || '(no town)';
  var region = country === 'US' ? (find('administrative_area_level_1', true) || 'US') : (find('country') || '(at sea)');
  return { town: town, region: region };
}
function placesList_() { try { return JSON.parse(props_().getProperty('places') || '[]'); } catch (e) { return []; } }
function metres_(a, b, c, d) { var R = 6371000, r = Math.PI / 180, x = (d - b) * r * Math.cos((a + c) / 2 * r), y = (c - a) * r; return Math.sqrt(x * x + y * y) * R; }
/** The named place a spot falls in (the closest one whose circle it is inside), or ''. */
function namedAt_(lat, lng, places) {
  var best = '', bd = 1e12;
  (places || []).forEach(function (p) { var m = metres_(lat, lng, +p.lat, +p.lng); if (m <= +p.r && m < bd) { bd = m; best = p.name; } });
  return best;
}
function api_places(list) {
  if (list) {
    var clean = (list || []).map(function (p) { return { name: String(p.name || '').trim().slice(0, 40), lat: Math.round(+p.lat * 1e5) / 1e5, lng: Math.round(+p.lng * 1e5) / 1e5, r: Math.max(50, Math.min(50000, Math.round(+p.r || 1000))) }; })
      .filter(function (p) { return p.name && isFinite(p.lat) && isFinite(p.lng); });
    props_().setProperty('places', JSON.stringify(clean));
  }
  return placesList_();
}
/** Filters shared by the gallery calls: o.region, o.town, o.named, o.nolocation, o.q (search words). */
function placeOk_(p, o, places) {
  if (o.region && p.region !== o.region) return false;
  if (o.town && p.town !== o.town) return false;
  if (o.nolocation && typeof p.lat === 'number') return false;
  if (o.box) { var b = o.box; if (typeof p.lat !== 'number' || p.lat < b[0] || p.lat > b[2] || p.lng < b[1] || p.lng > b[3]) return false; }   // map area [south, west, north, east]
  if (o.named) { if (typeof p.lat !== 'number' || namedAt_(p.lat, p.lng, places) !== o.named) return false; }
  if (o.q) {
    var hay = [p.name, p.tags.join(' '), p.town, p.region, p.folder, typeof p.lat === 'number' ? namedAt_(p.lat, p.lng, places) : ''].join(' ').toLowerCase();
    if (!String(o.q).toLowerCase().split(/\s+/).filter(String).every(function (w) { return hay.indexOf(w) >= 0; })) return false;
  }
  return true;
}
/** Counts for Photos → By place. */
function api_photoPlaces() {
  var rows = photoRows_(), places = placesList_(), regions = {}, named = {}, withLoc = 0, pending = 0, none = 0;
  rows.forEach(function (p) {
    if (p.lat === '') { pending++; return; }
    if (typeof p.lat !== 'number') { none++; return; }
    withLoc++;
    if (p.town) { var g = regions[p.region] = regions[p.region] || {}; g[p.town] = (g[p.town] || 0) + 1; }
    var n = namedAt_(p.lat, p.lng, places); if (n) named[n] = (named[n] || 0) + 1;
  });
  return { regions: regions, named: named, places: places, withLoc: withLoc, none: none, pending: pending };
}
/** Every photo with a location, for the map: [id, lat, lng, 1 if video]. */
function api_photoPoints() {
  var out = [];
  photoRows_().forEach(function (p) { if (typeof p.lat === 'number') out.push([p.id, p.lat, p.lng, /^video\//.test(p.mime) ? 1 : 0]); });
  return out;
}

/* ---------- Video locations: phones write the spot inside the video file (MP4/MOV 'moov' box, e.g. "+39.1234-079.5678/").
 * Only the box headers and the small udta/meta boxes are read with ranged downloads, never the whole video. ---------- */
function rangeBytes_(id, a, b, tok) {
  var r = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(id) + '?alt=media&supportsAllDrives=true',
    { headers: { Authorization: 'Bearer ' + tok, Range: 'bytes=' + a + '-' + b }, muteHttpExceptions: true });
  var c = r.getResponseCode(); if (c !== 206 && c !== 200) throw new Error('read ' + c);
  return r.getContent();
}
/** Where a phone video was taken: look for the location tag ("©xyz", or Apple's ISO6709 key) in the last, then first, 256 KB. Two small reads at most. */
function videoLoc_(id, size, tok) {
  var W = 262144, tries = size > W ? [[size - W, size - 1], [0, W - 1]] : [[0, Math.max(0, size - 1)]];
  for (var t = 0; t < tries.length; t++) {
    var b = rangeBytes_(id, tries[t][0], tries[t][1], tok), s = '';
    for (var i = 0; i < b.length; i += 8192) s += String.fromCharCode.apply(null, b.slice(i, i + 8192).map(function (x) { return x & 255; }));
    var k = s.indexOf('©xyz'), seg = k >= 0 ? s.slice(k, k + 60) : '';
    if (!seg) { k = s.indexOf('ISO6709'); seg = k >= 0 ? s.slice(k, k + 400) : ''; }
    var m = seg.match(/([+-]\d{1,2}\.\d{2,})([+-]\d{1,3}\.\d{2,})/);
    if (m && (+m[1] || +m[2]) && Math.abs(+m[1]) <= 90 && Math.abs(+m[2]) <= 180) return { lat: Math.round(+m[1] * 1e5) / 1e5, lng: Math.round(+m[2] * 1e5) / 1e5 };
  }
  return null;
}

/**
 * Background work: find GPS for photos and videos not checked yet, then name the towns. Safe to run repeatedly.
 * Photos: Drive is listed 1,000 files per call with their locations (one outside call per 1,000, not one per photo).
 * Videos: two small reads each. Towns: one lookup per ~2 km square, cached.
 */
function geoWork_(start, budget) {
  start = start || Date.now(); budget = budget || 60000;
  var sh = photoSheet_(), n = sh.getLastRow() - 1; if (n < 1) return { coords: 0, named: 0, left: 0 };
  var C = PHOTO_COLS.indexOf('lat'), v = sh.getRange(2, 1, n, PHOTO_COLS.length).getValues(), tok = ScriptApp.getOAuthToken(), dirty = false, coords = 0, named = 0, pr = props_();
  if (!pr.getProperty('vidGeo1')) {           // once: videos were skipped before; check them now
    v.forEach(function (r) { if (/^video\//.test(r[3]) && r[C] === '-') { r[C] = ''; dirty = true; } });
    pr.setProperty('vidGeo1', '1');
  }
  var want = {}, nWant = 0, vids = [];
  v.forEach(function (r, i) { if (r[C] === '') { if (/^(image|video)\//.test(r[3])) { want[r[0]] = i; nWant++; } else { r[C] = '-'; dirty = true; } } });
  if (nWant) {
    var pt = pr.getProperty('geoPage') || '', fromStart = !pt, q = "(mimeType contains 'image/' or mimeType contains 'video/') and trashed = false";
    do {
      var res = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files?pageSize=1000&supportsAllDrives=true&includeItemsFromAllDrives=true&q=' + encodeURIComponent(q) +
        '&fields=' + encodeURIComponent('nextPageToken,files(id,mimeType,size,imageMediaMetadata(location))') + (pt ? '&pageToken=' + encodeURIComponent(pt) : ''),
        { headers: { Authorization: 'Bearer ' + tok }, muteHttpExceptions: true });
      if (res.getResponseCode() !== 200) { pt = ''; fromStart = false; break; }
      var js = JSON.parse(res.getContentText());
      (js.files || []).forEach(function (f) {
        var i = want[f.id]; if (i === undefined) return;
        delete want[f.id]; nWant--;
        if (/^video\//.test(f.mimeType)) { vids.push([i, +f.size || 0]); return; }
        var loc = (f.imageMediaMetadata || {}).location;
        if (loc && (loc.latitude || loc.longitude)) { v[i][C] = Math.round(loc.latitude * 1e5) / 1e5; v[i][C + 1] = Math.round(loc.longitude * 1e5) / 1e5; coords++; }
        else v[i][C] = '-';
        dirty = true;
      });
      pt = js.nextPageToken || '';
    } while (pt && nWant > 0 && Date.now() - start < budget * 0.4);
    pr.setProperty('geoPage', pt);                                         // carry on from here next time ('' = from the start)
    if (!pt && fromStart) Object.keys(want).forEach(function (id) {        // a full pass didn't find it (deleted or not readable)
      var i = want[id]; if (!/^video\//.test(v[i][3])) { v[i][C] = '-'; dirty = true; } });
  }
  for (var q2 = 0; q2 < vids.length && Date.now() - start < budget * 0.75; q2++) {
    var vi = vids[q2][0], loc2 = null;
    try { loc2 = vids[q2][1] ? videoLoc_(v[vi][0], vids[q2][1], tok) : null; } catch (e) { if (/invoked too many times/i.test(String(e))) break; continue; }
    if (loc2) { v[vi][C] = loc2.lat; v[vi][C + 1] = loc2.lng; coords++; } else v[vi][C] = '-';
    dirty = true;
  }
  var cache = geoCache_(), miss = {}, stop = false;
  v.forEach(function (r, i) {
    if (typeof r[C] !== 'number' || r[C + 2]) return;
    var key = geoKey_(r[C], r[C + 1]), c = cache.map[key];
    if (c) { r[C + 2] = c.town; r[C + 3] = c.region; dirty = true; named++; } else (miss[key] = miss[key] || []).push(i);
  });
  Object.keys(miss).forEach(function (key) {
    if (stop || Date.now() - start > budget) return;
    var first = v[miss[key][0]], c;
    try { c = reverseGeo_(first[C], first[C + 1]); } catch (e) { stop = true; return; }   // Google's daily limit: carry on tomorrow
    cache.add(key, c);
    miss[key].forEach(function (i) { v[i][C + 2] = c.town; v[i][C + 3] = c.region; named++; });
    dirty = true;
  });
  cache.save();
  if (dirty) sh.getRange(2, C + 1, n, 4).setValues(v.map(function (r) { return [r[C], r[C + 1], r[C + 2], r[C + 3]]; }));
  var left = v.filter(function (r) { return r[C] === ''; }).length + v.filter(function (r) { return typeof r[C] === 'number' && !r[C + 2]; }).length;
  return { coords: coords, named: named, left: left };
}
function api_geoRun() {
  var lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) throw new Error('ArNotes is busy; try again in a minute');
  try { return geoWork_(Date.now(), 200000); } finally { lock.releaseLock(); }
}

function api_photoSyncNow() {          // same lock as uploads and the 15-minute sync, so a photo can't be indexed twice
  var lock = LockService.getScriptLock(); if (!lock.tryLock(30000)) return { added: 0, complete: false };
  try { var r = syncPhotos_(Date.now() - 180000); try { photoIdDedupe_(); } catch (e) {} return r; } finally { lock.releaseLock(); }
}
/** The same Drive file indexed twice (two rows, one photo): keep the first row, with both rows' tags. */
function photoIdDedupe_() {
  var sh = photoSheet_(), v = sh.getDataRange().getValues(), tg = PHOTO_COLS.indexOf('tags'), first = {}, drop = [];
  for (var i = 1; i < v.length; i++) {
    var id = String(v[i][0]); if (!id) continue;
    if (first[id] === undefined) { first[id] = i; continue; }
    var keep = v[first[id]], a = splitTags_(keep[tg]);
    splitTags_(v[i][tg]).forEach(function (t) { if (a.indexOf(t) < 0) a.push(t); });
    if (a.join(TAG_SEP) !== String(keep[tg])) sh.getRange(first[id] + 1, tg + 1).setValue(a.join(TAG_SEP));
    drop.push(i + 1);
  }
  drop.reverse().forEach(function (r) { sh.deleteRow(r); });
  return drop.length;
}   // ~60 seconds from the app

function photoRows_() {
  var sh = photoSheet_(), v = sh.getDataRange().getValues(); v.shift();
  return v.map(function (r, i) {
    return { id: String(r[0]), name: String(r[1]), taken: r[2] instanceof Date ? r[2].toISOString() : String(r[2]), mime: String(r[3]),
      folder: String(r[4]), tags: splitTags_(r[5]), status: String(r[6]), w: +r[8] || 0, h: +r[9] || 0, scan: String(r[10] || ''),
      lat: typeof r[11] === 'number' ? r[11] : String(r[11] === undefined ? '' : r[11]), lng: typeof r[12] === 'number' ? r[12] : '', town: String(r[13] || ''), region: String(r[14] || ''), row: i + 2 };
  });
}

function tagSet_(tag, exact) {
  if (exact) { var one = {}; one[tag] = 1; return one; }          // just this tag, not its sub-tags
  var kids = {}; readTable_('Tags').forEach(function (t) { var p = String(t.parent || ''); (kids[p] = kids[p] || []).push(String(t.name)); });
  var set = {}; (function walk(x) { set[x] = 1; (kids[x] || []).forEach(walk); })(tag);
  return set;
}

/** One page of photos. o: {view: 'inbox'|'filed'|'all', tag, year, month, folder, offset, limit} */
function api_photos(o) {
  o = o || {};
  var rows = photoRows_(), set = o.tag ? tagSet_(o.tag, o.exact) : null, places = placesList_();
  var list = rows.filter(function (p) {
    if (!placeOk_(p, o, places)) return false;
    if (o.view === 'inbox' && p.status) return false;
    if (o.view === 'filed' && p.status !== 'filed') return false;
    if (o.view === 'untagged' && !untagged_(p)) return false;
    if (set && !p.tags.some(function (g) { return set[g]; })) return false;
    if (o.year && p.taken.slice(0, 4) !== String(o.year)) return false;
    if (o.month && p.taken.slice(5, 7) !== String(o.month)) return false;
    if (o.undated && /^\d{4}-\d\d/.test(p.taken)) return false;
    if (o.folder && p.folder !== o.folder && p.folder.indexOf(o.folder + '/') !== 0) return false;
    return true;
  });
  list.sort(function (a, b) { return a.taken < b.taken ? 1 : a.taken > b.taken ? -1 : 0; });
  var off = +o.offset || 0, lim = Math.min(+o.limit || 120, 1500);
  var once = {}; list = list.filter(function (p) { if (once[p.id]) return false; once[p.id] = 1; return true; });
  return { total: list.length, offset: off, items: list.slice(off, off + lim).map(function (p) { delete p.row; return p; }) };
}

/** Counts for the Photos screen: inbox/filed, by year → month, and by tag. */
function api_photoStats() {
  var rows = photoRows_(), years = {}, tags = {}, ftags = {}, folders = {}, inbox = 0, filed = 0;
  rows.forEach(function (p) {
    if (p.status === 'filed') filed++; else if (!p.status) inbox++;
    var y = p.taken.slice(0, 4) || '?', m = p.taken.slice(5, 7) || '?';
    years[y] = years[y] || {}; years[y][m] = (years[y][m] || 0) + 1;
    p.tags.forEach(function (t) { tags[t] = (tags[t] || 0) + 1; if (p.status === 'filed') ftags[t] = (ftags[t] || 0) + 1; });
    folders[p.folder] = (folders[p.folder] || 0) + 1;
  });
  var sync = {}; try { sync = JSON.parse(props_().getProperty('photoSync') || '{}'); } catch (e) {}
  var root = photoRoot_();
  return { total: rows.length, inbox: inbox, filed: filed, untagged: rows.filter(untagged_).length, years: years, tags: tags, ftags: ftags, folders: folders, sync: sync, rootUrl: root.getUrl() };
}

/** Small square thumbnails (cached 6 hours). */
function api_photoThumbs(ids) {
  ids = (ids || []).slice(0, 40);
  var cache = CacheService.getScriptCache(), got = cache.getAll(ids.map(function (id) { return 'pt:' + id; })), out = {}, need = [];
  ids.forEach(function (id) { if (got['pt:' + id]) out[id] = got['pt:' + id]; else need.push(id); });
  if (need.length) {
    var hdr = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
    var meta = UrlFetchApp.fetchAll(need.map(function (id) {
      return { url: 'https://www.googleapis.com/drive/v3/files/' + id + '?supportsAllDrives=true&fields=thumbnailLink', headers: hdr, muteHttpExceptions: true };
    }));
    var reqs = [], which = [];
    meta.forEach(function (r, i) {
      if (r.getResponseCode() !== 200) return;
      var l = JSON.parse(r.getContentText()).thumbnailLink; if (!l) return;
      reqs.push({ url: l.replace(/=s\d+(-c)?$/, '') + '=s320', headers: hdr, muteHttpExceptions: true }); which.push(need[i]);
    });
    var imgs = reqs.length ? UrlFetchApp.fetchAll(reqs) : [], put = {};
    imgs.forEach(function (r, i) {
      if (r.getResponseCode() !== 200) return;
      var d = 'data:' + (r.getHeaders()['Content-Type'] || 'image/jpeg') + ';base64,' + Utilities.base64Encode(r.getContent());
      out[which[i]] = d; if (d.length < 95000) put['pt:' + which[i]] = d;
    });
    try { cache.putAll(put, 21600); } catch (e) {}
  }
  return out;
}

/** A big preview for the photo viewer, plus details. */
function api_photoView(id, metaOnly) {
  var f = driveApi_('files/' + id + '?supportsAllDrives=true&fields=' + encodeURIComponent('name,mimeType,size,webViewLink,thumbnailLink,imageMediaMetadata(time,width,height,cameraMake,cameraModel,location),videoMediaMetadata(durationMillis)'));
  var src = '';
  if (!metaOnly) try {
    var hdr = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
    if (!f.thumbnailLink && /^image\/(jpeg|png|gif|webp)$/.test(f.mimeType) && +f.size < 2 * 1024 * 1024) {
      var r0 = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id + '?alt=media&supportsAllDrives=true', { headers: hdr, muteHttpExceptions: true });
      if (r0.getResponseCode() === 200) src = 'data:' + f.mimeType + ';base64,' + Utilities.base64Encode(r0.getContent());
    }
    if (!src && f.thumbnailLink) {
      var r = UrlFetchApp.fetch(f.thumbnailLink.replace(/=s\d+(-c)?$/, '') + '=s1600', { headers: hdr, muteHttpExceptions: true });
      if (r.getResponseCode() === 200) src = 'data:' + (r.getHeaders()['Content-Type'] || 'image/jpeg') + ';base64,' + Utilities.base64Encode(r.getContent());
    }
  } catch (e) {}
  var im = f.imageMediaMetadata || {};
  return { src: src, name: f.name, mime: f.mimeType, url: f.webViewLink, video: /^video\//.test(f.mimeType),
    camera: [im.cameraMake, im.cameraModel].filter(String).join(' '), location: im.location || null };
}

/** Tag / file / unfile photos. ch: {addTags, removeTags, status: 'filed' | ''} */
function api_photoUpdate(ids, ch) {
  ch = ch || {};
  if ((ch.addTags || []).length) ensureTags_(ch.addTags);
  var want = {}; ids.forEach(function (id) { want[id] = 1; });
  var sh = photoSheet_(), v = sh.getDataRange().getValues(), changed = 0;
  for (var i = 1; i < v.length; i++) {
    if (!want[v[i][0]]) continue;
    var tags = splitTags_(v[i][5]);
    (ch.removeTags || []).forEach(function (t) { tags = tags.filter(function (g) { return g !== t; }); });
    (ch.addTags || []).forEach(function (t) { if (tags.indexOf(t) < 0) tags.push(t); });
    v[i][5] = tags.join(TAG_SEP);
    if (ch.status !== undefined) v[i][6] = ch.status;
    changed++;
  }
  if (changed) sh.getRange(1, 6, v.length, 2).setValues(v.map(function (r) { return [r[5], r[6]]; }));
  return changed;
}

/** Tag renamed or deleted: apply the same change to photos. */
function retagPhotos_(fn) {
  var sh = ss_().getSheetByName('Photos'); if (!sh || sh.getLastRow() < 2) return;
  var rng = sh.getRange(2, 6, sh.getLastRow() - 1, 1), v = rng.getValues(), ch = false;
  v.forEach(function (r) { var b = splitTags_(r[0]), a = fn(b.slice()).join(TAG_SEP); if (a !== b.join(TAG_SEP)) { r[0] = a; ch = true; } });
  if (ch) rng.setValues(v);
}

/** Timeline for the Photos grid: how many photos per month (newest first) for the same filters as api_photos. */
function api_photoMonths(o) {
  o = o || {};
  var rows = photoRows_(), set = o.tag ? tagSet_(o.tag, o.exact) : null, m = {}, places = placesList_();
  rows.forEach(function (p) {
    if (!placeOk_(p, o, places)) return;
    if (o.view === 'inbox' && p.status) return;
    if (o.view === 'filed' && p.status !== 'filed') return;
    if (o.view === 'untagged' && !untagged_(p)) return;
    if (set && !p.tags.some(function (g) { return set[g]; })) return;
    if (o.folder && p.folder !== o.folder && p.folder.indexOf(o.folder + '/') !== 0) return;
    var k = /^\d{4}-\d\d/.test(p.taken) ? p.taken.slice(0, 7) : '';
    m[k] = (m[k] || 0) + 1;
  });
  var months = Object.keys(m).sort().reverse().map(function (k) { return [k, m[k]]; });
  return { months: months, total: rows.length };
}

/* ---------------- Receipts, business cards, documents ----------------
 * New photos are read once with Google Drive's free OCR (a temporary Google Doc, deleted right away).
 *  - Receipt: vendor, date, total, tax → a note in the Inbox tagged "Receipt" + a row in the Receipts sheet.
 *  - Business card: person + business → note titled "Name — Business", tagged "Business Card".
 *  - Document: note tagged "Document" (nothing else is kept).
 *  - Anything else stays a normal photo.
 * The note is a linked note pointing at the photo itself, so nothing is copied.
 */
var RECEIPT_COLS = ['date', 'vendor', 'total', 'tax', 'card', 'category', 'check', 'noteId', 'fileId', 'photo', 'added', 'pay', 'checkNo', 'billed', 'kind'];

function receiptSheet_() {
  var sh = ensureSheet_('Receipts', RECEIPT_COLS);
  if (sh.getLastColumn() < RECEIPT_COLS.length) sh.getRange(1, 1, 1, RECEIPT_COLS.length).setValues([RECEIPT_COLS]).setFontWeight('bold');   // newer columns: pay, checkNo
  if (!props_().getProperty('receiptFmt')) { sh.getRange('C:D').setNumberFormat('$#,##0.00'); props_().setProperty('receiptFmt', '1'); }
  return sh;
}

/** Text in a photo, via Drive OCR on a 2000px copy (keeps big phone photos fast and within OCR limits). */
function ocrText_(fileId) {
  var hdr = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
  var meta = driveApi_('files/' + fileId + '?supportsAllDrives=true&fields=thumbnailLink,mimeType,size');
  var blob = null;
  if (meta.thumbnailLink) {
    var r = UrlFetchApp.fetch(meta.thumbnailLink.replace(/=s\d+(-c)?$/, '') + '=s2000', { headers: hdr, muteHttpExceptions: true });
    if (r.getResponseCode() === 200) blob = r.getBlob();
  }
  if (!blob) { if (+meta.size > 4 * 1024 * 1024 || !/^image\//.test(meta.mimeType)) return ''; blob = DriveApp.getFileById(fileId).getBlob(); }
  return ocrBlob_(blob);
}
/** Text in a picture we already hold (a photo, or a picture inside a note). */
function ocrBlob_(blob) {
  var hdr = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
  var b = 'arnote' + Date.now(), head = '--' + b + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' +
    JSON.stringify({ name: 'ArNotes OCR (temporary)', mimeType: 'application/vnd.google-apps.document' }) +
    '\r\n--' + b + '\r\nContent-Type: ' + (blob.getContentType() || 'image/jpeg') + '\r\n\r\n';
  var payload = Utilities.newBlob(head).getBytes().concat(blob.getBytes()).concat(Utilities.newBlob('\r\n--' + b + '--').getBytes());
  var up = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&ocrLanguage=en&fields=id',
    { method: 'post', contentType: 'multipart/related; boundary=' + b, payload: payload, headers: hdr, muteHttpExceptions: true });
  if (up.getResponseCode() !== 200) throw new Error('OCR failed (' + up.getResponseCode() + ')');
  var docId = JSON.parse(up.getContentText()).id;
  try {
    var t = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + docId + '/export?mimeType=text/plain', { headers: hdr, muteHttpExceptions: true });
    return t.getResponseCode() === 200 ? t.getContentText('UTF-8').replace(/^﻿/, '') : '';
  } finally {
    UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + docId, { method: 'delete', headers: hdr, muteHttpExceptions: true });
  }
}

var MONEY_RE_ = /(?:\$\s?)?(\d{1,3}(?:,\d{3})*|\d+)\.(\d{2})(?!\d)/g;
function moneyIn_(s) { var out = [], m; MONEY_RE_.lastIndex = 0; while ((m = MONEY_RE_.exec(s))) out.push(+(m[1].replace(/,/g, '') + '.' + m[2])); return out; }

/** Decide what a photo is from its text. */
function classifyText_(text) {
  var lines = String(text || '').split(/\r?\n/).map(function (l) { return l.replace(/\s+/g, ' ').trim(); }).filter(String);
  var all = lines.join('\n'), words = (all.match(/[A-Za-z]{2,}/g) || []).length, prices = moneyIn_(all).length;
  var rcptWords = (all.match(/\b(sub\s*-?total|total|tax|change|cash|visa|mastercard|master card|amex|discover|debit|credit|balance due|amount due|tender|qty|item)\b/gi) || []).length;
  var phone = all.match(/\(?\b\d{3}\)?[-.\s]\d{3}[-.\s]\d{4}\b/), email = all.match(/[\w.+-]+@[\w-]+\.[\w.]+/), web = all.match(/\b(?:www\.)?[\w-]+\.(?:com|net|org|biz|co|us|io)\b/i);
  if (/\btotal\b/i.test(all) && prices >= 2 && rcptWords >= 2) return { kind: 'receipt', fields: receiptFields_(lines, all) };
  if (rcptWords >= 4 && prices >= 3) return { kind: 'receipt', fields: receiptFields_(lines, all) };
  if (prices >= 1 && /\b(total|amount)\b/i.test(all) && (/(x{4,}|\*{4,})\s?\d{2,4}\b/i.test(all) || /\b(visa|mastercard|master card|amex|american express|discover|debit)\b/i.test(all)))
    return { kind: 'receipt', fields: receiptFields_(lines, all) };          // a card machine slip: one amount, a card, "Total"/"Amount"
  if (lines.length <= 16 && words <= 70 && (phone || email) && prices <= 1) {     // a card has a phone or email AND a person's name (or both phone and email); a website alone is a sign, not a card
    var cf = cardFields_(lines, email, phone, web);
    if (cf.name || (phone && email)) return { kind: 'card', fields: cf };
  }
  if (looksRecipe_(lines)) return { kind: 'recipe', fields: { title: recipeTitle_(lines) } };   // a recipe card, a cookbook page or a screenshot of one
  var inSentences = lines.reduce(function (n, l) { var w = (l.match(/[A-Za-z]{2,}/g) || []).length; return n + (w >= 5 ? w : 0); }, 0);   // pages are full lines/paragraphs; screenshots are scattered words
  // A document is a page of reading: 80+ words with at least half in full lines (a letter, a manual page), or 150+ words of any kind.
  // Signs, screenshots, labels, shirts and the odd phone number stay plain photos ("Just a photo" undoes any miss).
  if (words >= 80 && inSentences >= words * 0.5) return { kind: 'document', fields: {} };
  if (words >= 150) return { kind: 'document', fields: {} };
  return { kind: 'photo', fields: {} };
}

function receiptFields_(lines, all) {
  var skip = /^(welcome|receipt|sales receipt|customer copy|merchant copy|thank|you|store|order|invoice|tel|phone|server|table|guests?|cashier|date|time|expect|visit|www|bank|merchant|term|terminal|sale)\b/i;
  var vendor = '';
  for (var i = 0; i < Math.min(lines.length, 6) && !vendor; i++) {
    var l = lines[i];
    if (skip.test(l) || /^\(?\d{3}\)?[-.\s]\d{3}/.test(l) || /^\d/.test(l) || (l.match(/[A-Za-z]/g) || []).length < 3) continue;
    vendor = l.replace(/[^\w&'.,\- ]/g, '').replace(/\s+#?\d{2,}\b.*$/, '').trim().slice(0, 40);   // "Sheetz 147 5 N 3rd St" → "Sheetz"
  }
  var date = '', m;
  if ((m = all.match(/\b(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})\b/))) {
    var y = +m[3]; if (y < 100) y += 2000; if (+m[1] <= 12 && +m[2] <= 31) date = y + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2);
  } else if ((m = all.match(/\b(20\d\d)[\/\-.](\d{1,2})[\/\-.](\d{1,2})\b/))) {
    date = m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  } else if ((m = all.match(/\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.? (\d{1,2}),? (20\d\d)\b/i))) {
    var mo = 'janfebmaraprmayjunjulaugsepoctnovdec'.indexOf(m[1].toLowerCase().slice(0, 3)) / 3 + 1;
    date = m[3] + '-' + ('0' + mo).slice(-2) + '-' + ('0' + m[2]).slice(-2);
  }
  var isTax = function (low) { return /\btax\b/.test(low) && !/before tax|pre-?tax|tax ?id|taxable|tax ?exempt/.test(low); };
  var isTotal = function (low) { return /(grand total|\btotal\b|amount due|balance due|amount paid)/.test(low) && !/sub\s*-?total|total (tax|savings|discount|items?)|items/.test(low); };
  var total = null, tax = null;
  // labels and amounts on the same line (or the amount on the next line)
  lines.forEach(function (l, i) {
    var low = l.toLowerCase().replace(/\bon \$?\d[\d,]*\.\d{2}/, ''), next = lines[i + 1] || '';   // "TAX 6% on $41.94" — that's the base, not the tax
    var amt = moneyIn_(low); if (!amt.length && (isTax(low) || isTotal(low)) && !/[a-z]{3}/i.test(next)) amt = moneyIn_(next).slice(0, 1);
    if (!amt.length) return;
    if (isTax(low)) tax = amt[amt.length - 1];
    else if (isTotal(low)) { var v = amt[amt.length - 1]; if (total === null || v > total) total = v; }
  });
  // labels in one column and amounts in another (restaurant slips): match them up from the bottom
  if (total === null || tax === null) {
    for (var s = 0; s < lines.length; s++) {
      var labels = [];
      while (s < lines.length && !moneyIn_(lines[s]).length && /(total|tax|due|tip|gratuity|discount|change|cash|balance)/i.test(lines[s])) labels.push(lines[s++].toLowerCase());
      if (labels.length < 2) continue;
      var amts = [];
      for (var j = s; j < lines.length && /^\$?\s?[\d,]+\.\d{2}$/.test(lines[j].replace(/\s/g, '')); j++) amts.push(moneyIn_(lines[j])[0]);
      if (amts.length < labels.length) continue;
      var off = amts.length - labels.length;
      labels.forEach(function (lab, k) { var v = amts[off + k];
        if (tax === null && isTax(lab)) tax = v;
        if (isTotal(lab) && (total === null || v > total)) total = v; });
      break;
    }
  }
  if (total === null) { var allAmt = moneyIn_(all); if (allAmt.length) total = Math.max.apply(null, allAmt); }
  var card = (all.match(/(?:x{2,}|\*+|#{2,}|ending in|acct:?)\s*(\d{4})\b/i) || all.match(/\b(\d{4})\s+(?:visa|mc|mastercard|amex|discover|debit)\b/i) || [])[1] || '';
  var pay = card || /\b(visa|mastercard|master card|amex|american express|discover|debit|credit card)\b/i.test(all) ? 'card' : /\bcash\b/i.test(all) ? 'cash' : '';
  return { vendor: vendor, date: date, total: total, tax: tax, card: card, pay: pay, check: (!vendor || !date || total === null) ? 'check' : '' };
}

function cardFields_(lines, email, phone, web) {
  var biz = /\b(llc|l\.l\.c|inc|co\.?|company|corp|corporation|group|services|service|brewing|brewery|distillery|winery|supply|construction|restaurant|bank|insurance|realty|farms?|equipment|solutions|associates|partners|studio|shop|store|systems|technologies|industries|international|office|department|division|development|university|college|school|county|agency|association|council|foundation|church|hospital|clinic|center|centre|distributing|distributors?|manufacturing|engineering|enterprises|ltd)\b/i;
  var role = /\b(owner|president|manager|director|sales|ceo|cfo|coo|cto|founder|engineer|representative|rep|account|vp|vice|agent|broker|consultant|technician|partner|chef|brewer|officer|inspector|specialist|coordinator|executive|assistant|supervisor|administrator|analyst|general|head|lead|senior|chief)\b/i;
  var stop = /^(cell|mobile|phone|tel|fax|email|e-mail|office|direct|www|web)\b/i;
  var local = email ? email[0].split('@')[0].toLowerCase().replace(/[^a-z]/g, ' ') : '', ltoks = local.split(' ').filter(function (t) { return t.length >= 3; }), lflat = local.replace(/ /g, '');
  function tidy(s) { return s === s.toUpperCase() || s === s.toLowerCase() ? s.toLowerCase().replace(/(^|[\s\-&\/])(\w)/g, function (m, a, c) { return a + c.toUpperCase(); }).replace(/\b(Of|And|The|For)\b/g, function (w) { return w.toLowerCase(); }).replace(/^\w/, function (c) { return c.toUpperCase(); }) : s; }
  // the leading run of name-like words in a line ("DANA WHITE Compliance Officer" → "DANA WHITE")
  function leadName(l) {
    var w = l.replace(/,.*$/, '').split(' '), out = [];
    for (var i = 0; i < w.length && out.length < 4; i++) {
      var x = w[i];
      if (!/^[A-Z][A-Za-z'.\-]*$/.test(x) || role.test(x) || biz.test(x) || stop.test(x)) break;
      if (out.length && (out[0] === out[0].toUpperCase()) !== (x === x.toUpperCase()) && x.length > 2) break;   // "DANA WHITE Compliance…": the name ends where the lettering changes
      out.push(x);
    }
    while (out.length && /^[A-Z]\.?$/.test(out[out.length - 1]) && out.length > 2) out.pop();   // stray trailing initial
    return out.length >= 2 ? out.join(' ') : '';
  }
  var name = '';
  if (lflat.length >= 3) {        // best clue: the line that matches the email (kevin.klaum@ → "Kevin Klaum", shall@ → "Steven Hall")
    lines.some(function (l) {
      var n = leadName(l); if (!n) return false;
      var ws = n.toLowerCase().replace(/[^a-z ]/g, '').split(' ').filter(function (x) { return x.length >= 3; });
      var hit = ws.some(function (x) { return lflat.indexOf(x) >= 0 || ltoks.indexOf(x) >= 0; });
      if (hit) name = n; return hit;
    });
  }
  if (!name) lines.some(function (l) { if (/[@]|www\./i.test(l) || biz.test(l.split(' ').slice(0, 3).join(' '))) return false; var n = leadName(l); if (n && n.split(' ').length <= 4) name = n; return !!name; });
  var business = '';
  var dom = (email && email[0].split('@')[1]) || (web && web[0].replace(/^www\./i, '')) || '';
  var stem = /gmail|yahoo|hotmail|outlook|aol|icloud|comcast|verizon|126\.com|163\.com/i.test(dom) ? '' : dom.split('.')[0].toLowerCase().replace(/[^a-z]/g, '');
  if (stem.length >= 4) {         // a line that spells the email/website domain ("georgfischer" → "Georg Fischer LLC")
    var best = '';
    lines.forEach(function (l) {
      if (/@|www\.|https?:|\d/i.test(l)) return;
      var flat = l.toLowerCase().replace(/[^a-z]/g, '');
      if (flat.length >= 4 && (flat.indexOf(stem) >= 0 || stem.indexOf(flat) >= 0 || flat.indexOf(stem.slice(0, 4)) >= 0) && flat.length > best.replace(/[^a-z]/gi, '').length) best = l;
    });
    business = best;
  }
  if (!business) lines.some(function (l) { if (/@|www\.|\d/.test(l) || (name && l.indexOf(name) >= 0)) return false; if (biz.test(l)) business = l; return !!business; });
  if (!business && stem) business = stem.replace(/\b\w/g, function (c) { return c.toUpperCase(); });
  business = tidy(business.replace(/[^\x20-\x7E]+.*$/, '').replace(/\s+/g, ' ').trim());
  if (business.length > 50) business = business.slice(0, 50).replace(/\s+\S*$/, '');
  return { name: tidy(name), business: business, email: email ? email[0] : '', phone: phone ? phone[0] : '' };
}

/** "Just a photo": a note made from a scanned photo goes away; the photo returns to the gallery and is never scanned into a note again. */
function api_justPhoto(noteIds) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var want = {}; (noteIds || []).forEach(function (id) { want[id] = 1; });
    var nsh = ss_().getSheetByName('Notes'), nv = nsh.getDataRange().getValues(), head = nv[0];
    var cId = head.indexOf('id'), cDoc = head.indexOf('docId'), cSrc = head.indexOf('source'), files = {}, rows = [];
    var cTags = head.indexOf('tags'), noteTags = {}, scanTags = { 'Document': 1, 'Receipt': 1, 'Business Card': 1 };
    for (var i = 1; i < nv.length; i++) if (want[nv[i][cId]] && nv[i][cSrc] === 'link') { files[String(nv[i][cDoc])] = nv[i][cId]; noteTags[nv[i][cId]] = splitTags_(nv[i][cTags]); rows.push(i + 1); }
    var psh = photoSheet_(), pv = psh.getDataRange().getValues(), sc = PHOTO_COLS.indexOf('scan'), st = PHOTO_COLS.indexOf('status'), tg = PHOTO_COLS.indexOf('tags'), photos = 0, keep = {};
    for (var j = 1; j < pv.length; j++) if (files[pv[j][0]] !== undefined) {
      var nid = files[pv[j][0]], have = splitTags_(pv[j][tg]);
      (noteTags[nid] || []).forEach(function (t) { if (!scanTags[t] && have.indexOf(t) < 0) have.push(t); });   // tags given to the note stay with the photo
      pv[j][tg] = have.join(TAG_SEP); pv[j][sc] = 'photo'; pv[j][st] = ''; photos++; keep[nid] = 1;
    }
    if (photos) psh.getRange(1, 1, pv.length, pv[0].length).setValues(pv);
    rows = rows.filter(function (r) { return keep[nv[r - 1][cId]]; });     // only notes that really were made from a photo
    rows.sort(function (a, b) { return b - a; }).forEach(function (r) { nsh.deleteRow(r); });
    var rsh = receiptSheet_(), rv = rsh.getDataRange().getValues(), rn = RECEIPT_COLS.indexOf('noteId');
    for (var k = rv.length - 1; k >= 1; k--) if (keep[rv[k][rn]]) rsh.deleteRow(k + 1);
    return { done: rows.length, asked: (noteIds || []).length };
  } finally { lock.releaseLock(); }
}
/** "Note with this photo" / "Note with these photos": a new Inbox note with the pictures in it (1600 px copies), a link to each original,
 * the photos' tags (plus extraTags, minus Document), and room to write. fileIds: one id or a list (up to 20).
 * Built in one pass (all Drive lookups and pictures fetched together, the Doc opened once) and returned ready for the app to show. */
function api_photoToNote(fileIds, extraTags) {
  var ids = (Array.isArray(fileIds) ? fileIds : [fileIds]).filter(String).slice(0, 20); if (!ids.length) throw new Error('No photos');
  var want = {}; ids.forEach(function (id) { want[id] = 1; });
  var rows = {}; photoRows_().forEach(function (x) { if (want[x.id]) rows[x.id] = x; });
  var ps = ids.map(function (id) { return rows[id]; }).filter(Boolean);
  var dates = ps.map(function (p) { return /^\d{4}-\d\d-\d\d/.test(p.taken) ? p.taken.slice(0, 10) : ''; }).filter(String).sort();
  var town = (ps.filter(function (p) { return p.town; })[0] || {}).town || '';
  var d = dates.length ? (dates[0] === dates[dates.length - 1] ? dates[0] : dates[0] + ' to ' + dates[dates.length - 1]) : '';
  var title = (ids.length > 1 ? ids.length + ' photos' : 'Photo') + (d ? ' — ' + d : '') + (town ? ' — ' + town : '');
  var tags = [];
  ps.forEach(function (p) { p.tags.forEach(function (t) { if (tags.indexOf(t) < 0) tags.push(t); }); });
  (extraTags || []).forEach(function (t) { if (t && tags.indexOf(t) < 0) tags.push(t); });
  tags = tags.filter(function (t) { return t !== 'Document' && t !== VIDEO_TAG; });
  var tok = ScriptApp.getOAuthToken(), h = { Authorization: 'Bearer ' + tok };
  var metas = UrlFetchApp.fetchAll(ids.map(function (id) { return { url: 'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(id) + '?fields=name,thumbnailLink,webViewLink&supportsAllDrives=true', headers: h, muteHttpExceptions: true }; }))
    .map(function (r) { try { return r.getResponseCode() === 200 ? JSON.parse(r.getContentText()) : {}; } catch (e) { return {}; } });
  var want2 = metas.map(function (m, i) { return m.thumbnailLink ? i : -1; }).filter(function (i) { return i >= 0; });
  var imgs = {}, got = want2.length ? UrlFetchApp.fetchAll(want2.map(function (i) { return { url: String(metas[i].thumbnailLink).replace(/=s\d+$/, '=s1600'), headers: h, muteHttpExceptions: true }; })) : [];
  got.forEach(function (r, k) { if (r.getResponseCode() === 200) imgs[want2[k]] = r.getBlob(); });
  var doc = DocumentApp.create(title), body = doc.getBody();
  body.getChild(0).asParagraph().setText(headerLine_('Inbox', tags));
  ids.forEach(function (id, k) {
    var m = metas[k] || {};
    if (imgs[k]) { try { inlineImg_(body.appendParagraph(''), imgs[k]); } catch (e) {} }
    body.appendParagraph(ids.length > 1 ? 'Photo ' + (k + 1) + ': ' : 'Original photo: ').appendText(m.name || 'open').setLinkUrl(m.webViewLink || ('https://drive.google.com/file/d/' + id + '/view'));
  });
  body.appendParagraph('');
  doc.saveAndClose();
  DriveApp.getFileById(doc.getId()).moveTo(DriveApp.getFolderById(props_().getProperty('notesId')));
  var now = new Date(), nid = Utilities.getUuid();
  ss_().getSheetByName('Notes').appendRow(noteToRow_({ id: nid, title: title, notebook: 'Inbox', tags: tags.join(TAG_SEP), created: now, updated: now, docId: doc.getId(), starred: false, source: 'arenote', sourceUrl: '', author: '', attachments: 0 }));
  return { id: nid, note: { id: nid, title: title, notebook: 'Inbox', tags: tags, created: now.toISOString(), updated: now.toISOString(), docId: doc.getId(), starred: false, att: 0, sourceUrl: '', link: false } };
}
/** A note in the Inbox that points at the photo (no copy). */
function photoNote_(fileId, title, tags) {
  var now = new Date(), id = Utilities.getUuid();
  ensureTags_(tags);
  var n = { id: id, title: title, notebook: 'Inbox', tags: tags.join(TAG_SEP), created: now, updated: now, docId: fileId, starred: false,
    source: 'link', sourceUrl: 'https://drive.google.com/file/d/' + fileId + '/view', author: Session.getEffectiveUser().getEmail(), attachments: 0 };
  ss_().getSheetByName('Notes').appendRow(noteToRow_(n));
  return id;
}

function money_(v) { return v === null || v === undefined || v === '' ? '' : '$' + (+v).toFixed(2); }

/** Read one photo, make the note / receipt row, and mark the photo. Returns what happened. */
function scanPhoto_(p) {
  var t0 = Date.now(), text = '', r;
  try { text = ocrText_(p.id); } catch (e) { return { id: p.id, kind: 'error', error: String(e.message || e), ms: Date.now() - t0 }; }
  r = classifyText_(text);
  var out = { id: p.id, name: p.name, kind: r.kind, fields: r.fields, ms: Date.now() - t0, chars: text.length };
  if (r.kind === 'receipt') {
    var f = r.fields, d = f.date || String(p.taken).slice(0, 10);
    out.title = 'Receipt — ' + (f.vendor || 'Unknown vendor') + (f.total !== null ? ' — ' + money_(f.total) : '') + (d ? ' — ' + d : '');
    out.noteId = photoNote_(p.id, out.title, ['Receipt']);
    receiptSheet_().appendRow([d, f.vendor, f.total === null ? '' : f.total, f.tax === null ? '' : f.tax, f.card, '', f.check, out.noteId, p.id,
      'https://drive.google.com/file/d/' + p.id + '/view', new Date().toISOString(), f.pay || '', '']);
  } else if (r.kind === 'card') {
    var c = r.fields;
    out.title = [c.name, c.business].filter(String).join(' — ') || 'Business card';
    out.noteId = photoNote_(p.id, out.title, ['Business Card']);
  } else if (r.kind === 'recipe') {
    out.title = r.fields.title || ('Recipe — ' + String(p.taken).slice(0, 10));
    out.noteId = photoNote_(p.id, out.title, [RECIPE_TAG]);
    recipeRawSave_(out.noteId, text);
  } else if (r.kind === 'document') {
    out.title = 'Document — ' + String(p.taken).slice(0, 10);
    out.noteId = photoNote_(p.id, out.title, ['Document']);
  }
  return out;
}

function setPhotoScan_(results) {
  var sh = photoSheet_(), v = sh.getDataRange().getValues(), by = {};
  results.forEach(function (r) { by[r.id] = r; });
  var col = PHOTO_COLS.indexOf('scan'), st = PHOTO_COLS.indexOf('status');
  for (var i = 1; i < v.length; i++) {
    var r = by[v[i][0]]; if (!r) continue;
    v[i][col] = r.kind === 'error' ? 'q' : r.kind;
    if (r.noteId) v[i][st] = 'note';                      // now lives in the note Inbox, so it leaves the photo inbox
  }
  sh.getRange(1, st + 1, v.length, 1).setValues(v.map(function (x) { return [x[st]]; }));
  sh.getRange(1, col + 1, v.length, 1).setValues(v.map(function (x) { return [x[col]]; }));
}

/** From the app: scan the selected photos now (a few per call; the app sends the rest in further calls). */
function api_scanPhotos(ids) {
  var start = Date.now(), want = {}, out = [];
  (ids || []).forEach(function (id) { want[id] = 1; });
  var rows = photoRows_().filter(function (p) { return want[p.id]; });
  for (var i = 0; i < rows.length && Date.now() - start < 45000; i++) out.push(scanPhoto_(rows[i]));
  setPhotoScan_(out);
  return { results: out, left: rows.length - out.length };
}

/* ---------- "It's a business card": you say so, and ArNotes reads it as one ----------
 * For the cards the automatic reader misses (odd layouts, no phone number, a photo taken long ago) and for notes that
 * arrived another way (an emailed picture, a note with a photo in it, typed-in contact details). */
/** Card details from any text: a card photo's OCR, or a note's own words. */
function cardFromText_(text) {
  var lines = String(text || '').split(/\r?\n/).map(function (l) { return l.replace(/\s+/g, ' ').trim(); }).filter(String).slice(0, 60);
  var all = lines.join('\n');
  var phone = all.match(/\(?\b\d{3}\)?[-.\s]\d{3}[-.\s]\d{4}\b/), email = all.match(/[\w.+-]+@[\w-]+\.[\w.]+/), web = all.match(/\b(?:www\.)?[\w-]+\.(?:com|net|org|biz|co|us|io)\b/i);
  return cardFields_(lines, email, phone, web);
}
function cardRead_(f) { return !!(f && (f.name || f.business)); }
function cardTitle_(f) { return [f.name, f.business].filter(String).join(' — '); }

/** Make one note a business-card note. Reads the linked photo, else the note's picture attachments, else a picture inside the note,
 *  else the note's own text. Named "Name — Business" when one was read (otherwise the title stays), tagged Business Card
 *  (Receipt / Document come off), and for a regular note the details read from the picture are added as text.
 *  Returns {id, title, tags, updated, fields, read, photoId?, wasReceipt?} or {id, error}. */
function cardNote_(n, atts) {
  var src = String(n.source || ''), out = { id: n.id, title: String(n.title) }, f = null, doc = null, docText = '';
  if (src === 'shared') { out.error = 'It belongs to a friend'; return out; }
  if (src === 'sheet') { out.error = 'It is a spreadsheet'; return out; }
  try {
    if (src === 'link') { try { f = cardFromText_(ocrText_(String(n.docId))); } catch (e) { Logger.log('Card OCR: ' + e); } out.photoId = String(n.docId); }
    else {
      var pics = (atts || []).filter(function (a) { return a.fileId && /^image\/|pdf$/i.test(String(a.mime)); });
      for (var i = 0; i < pics.length && i < 2 && !cardRead_(f); i++) { try { f = cardFromText_(ocrText_(String(pics[i].fileId))); } catch (e) { Logger.log('Card OCR: ' + e); } }
      doc = DocumentApp.openById(String(n.docId));
      var body = doc.getBody();
      docText = body.getText().replace(/^Notebook:[^\n]*\n?/, '');
      if (!cardRead_(f)) {                      // a picture inside the note (the biggest one)
        var imgs = body.getImages().sort(function (a, b) { return b.getWidth() * b.getHeight() - a.getWidth() * a.getHeight(); });
        if (imgs.length) { try { f = cardFromText_(ocrBlob_(imgs[0].getBlob())); } catch (e) { Logger.log('Card OCR: ' + e); } }
      }
      if (!cardRead_(f)) f = cardFromText_(docText);          // no picture (or nothing read from it): the note's own words
      var low = docText.toLowerCase(), add = [];
      [['', f.name], ['', f.business], ['Phone: ', f.phone], ['Email: ', f.email]].forEach(function (p) { if (p[1] && low.indexOf(String(p[1]).toLowerCase()) < 0) add.push(p[0] + p[1]); });
      if (cardRead_(f) && add.length) { add.forEach(function (l) { body.appendParagraph(l); }); doc.saveAndClose(); }
    }
    f = f || {};
    var had = splitTags_(n.tags), tags = had.filter(function (t) { return t !== 'Receipt' && t !== 'Document' && t !== 'Business Card'; });
    tags.push('Business Card');
    var ch = { tags: tags }; if (cardRead_(f)) ch.title = cardTitle_(f).slice(0, 120);
    var up = api_updateNote(n.id, ch);
    if (had.indexOf('Receipt') >= 0) {            // it was filed as a receipt: take it out of Receipts
      out.wasReceipt = true;
      var sh = receiptSheet_(), rows = sh.getLastRow() - 1, k = RECEIPT_COLS.indexOf('noteId');
      if (rows > 0) { var ids = sh.getRange(2, k + 1, rows, 1).getValues(); for (var j = ids.length - 1; j >= 0; j--) if (String(ids[j][0]) === String(n.id)) sh.deleteRow(j + 2); }
    }
    out.title = ch.title || out.title; out.tags = tags; out.updated = up.updated; out.fields = f; out.read = cardRead_(f);
  } catch (e) { out.error = String(e.message || e); }
  return out;
}

/** From the app: these notes are business cards. A few per call; the ones not reached come back in `left`. */
function api_markCard(noteIds) {
  var start = Date.now(), ids = (noteIds || []).map(String), want = {}, notes = {}, atts = {}, out = [], left = [], scans = [], rc = false;
  ids.forEach(function (id) { want[id] = 1; });
  readTable_('Notes').forEach(function (n) { if (want[n.id]) notes[n.id] = n; });
  readTable_('Attachments').forEach(function (a) { var id = String(a.noteId); if (want[id]) (atts[id] = atts[id] || []).push(a); });
  ids.forEach(function (id) {
    if (out.length && Date.now() - start > 40000) { left.push(id); return; }
    if (!notes[id]) { out.push({ id: id, error: 'Note not found' }); return; }
    var r = cardNote_(notes[id], atts[id]); out.push(r);
    if (!r.error && r.photoId) scans.push({ id: r.photoId, kind: 'card', noteId: id });
    if (r.wasReceipt) rc = true;
  });
  if (scans.length) { try { setPhotoScan_(scans); } catch (e) { Logger.log('Card photo mark: ' + e); } }   // a photo from Photos: it now lives in the note Inbox
  if (rc) { try { buildReceiptReport_(); } catch (e) {} }
  return { results: out, left: left };
}

/** From the app: these photos are business cards. Each becomes a Business Card note in the Inbox (pointing at the photo, no copy),
 *  whatever the automatic reader made of it. Same shape as api_scanPhotos. */
function api_cardPhotos(ids) {
  var start = Date.now(), want = {}, out = [], byFile = {}, seen = {};
  (ids || []).forEach(function (id) { want[String(id)] = 1; });
  var rows = photoRows_().filter(function (p) { return want[p.id]; });
  readTable_('Notes').forEach(function (n) { if (n.source === 'link' && want[String(n.docId)]) byFile[String(n.docId)] = n; });
  for (var i = 0; i < rows.length && (!i || Date.now() - start < 40000); i++) {
    var p = rows[i], t0 = Date.now(), r = { id: p.id, name: p.name, kind: 'card' };
    seen[p.id] = 1;
    if (/^video\//.test(p.mime)) { r.kind = 'error'; r.error = 'A video can\'t be read as a card'; }
    else if (byFile[p.id]) {                      // already a note (say, read as a receipt or document): fix that note
      var c = cardNote_(byFile[p.id], null);
      if (c.error) { r.kind = 'error'; r.error = c.error; } else { r.fields = c.fields; r.title = c.title; r.noteId = c.id; }
    } else {
      var f = {}; try { f = cardFromText_(ocrText_(p.id)); } catch (e) { Logger.log('Card OCR: ' + e); }
      var day = /^\d{4}-\d\d-\d\d/.test(p.taken) ? p.taken.slice(0, 10) : '';
      r.fields = f; r.title = cardTitle_(f) || ('Business card' + (day ? ' — ' + day : ''));
      r.noteId = photoNote_(p.id, r.title, ['Business Card'].concat(p.tags.filter(function (t) { return t !== 'Business Card' && t !== 'Receipt' && t !== 'Document' && t !== VIDEO_TAG; })));
    }
    r.ms = Date.now() - t0; out.push(r);
  }
  var stopped = rows.length - out.length;
  Object.keys(want).forEach(function (id) { if (!seen[id] && !rows.some(function (p) { return p.id === id; })) out.push({ id: id, name: '', kind: 'error', error: 'Not in ArNotes Photos', ms: 0 }); });
  var made = out.filter(function (r) { return r.kind === 'card' && r.noteId; });
  if (made.length) setPhotoScan_(made);
  return { results: out, left: stopped };
}

/** Every 15 minutes: scan photos queued by the photo sync (new photos taken in the last 60 days). */
function scanQueue_(budgetMs) {
  var start = Date.now(), q = photoRows_().filter(function (p) { return p.scan === 'q'; }), out = [];
  for (var i = 0; i < q.length && Date.now() - start < budgetMs; i++) out.push(scanPhoto_(q[i]));
  if (out.length) setPhotoScan_(out);
  refreshReceiptCategories_();
  return out.length;
}

/** Receipts sheet "category" = the note's tags (other than Receipt), so tagging the note in the Inbox fills it in. */
function refreshReceiptCategories_() {
  var sh = ss_().getSheetByName('Receipts'); if (!sh || sh.getLastRow() < 2) return;
  var acct = acctTags_(), tags = {}; readTable_('Notes').forEach(function (n) { tags[n.id] = splitTags_(n.tags).filter(function (t) { return t !== 'Receipt' && !acct[t]; }).join(', '); });
  var c = RECEIPT_COLS.indexOf('category'), k = RECEIPT_COLS.indexOf('noteId');
  var rng = sh.getRange(2, 1, sh.getLastRow() - 1, RECEIPT_COLS.length), v = rng.getValues(), out = [], ch = false;
  v.forEach(function (r) { var t = tags[r[k]]; if (t === undefined) t = r[c]; if (t !== r[c]) ch = true; out.push([t]); });
  if (ch) sh.getRange(2, c + 1, out.length, 1).setValues(out);
}

function api_receiptsInfo() {
  var sh = receiptSheet_(), n = Math.max(0, sh.getLastRow() - 1), y = String(new Date().getFullYear()), thisYear = 0, total = 0;
  if (n) sh.getRange(2, 1, n, 3).getValues().forEach(function (r) { var d = r[0] instanceof Date ? r[0].toISOString() : String(r[0]); if (d.slice(0, 4) === y) { thisYear++; total += +r[2] || 0; } });
  return { url: ss_().getUrl() + '#gid=' + sh.getSheetId(), count: n, thisYear: thisYear, totalThisYear: Math.round(total * 100) / 100 };
}

/* ---------- Receipts tab: report columns from your tags, paid-with, fixable details ---------- */
/** Settings: cols = up to 3 report columns [{name, parent}] (any parent tag); cards = {'4013': 'MSBC Visa'}. */
function receiptCfg_() {
  var c = {}; try { c = JSON.parse(props_().getProperty('receiptCfg') || '{}'); } catch (e) {}
  return { cols: (c.cols || []).filter(function (x) { return x && x.name && x.parent; }).slice(0, 3), cards: c.cards || {} };
}
function api_receiptCfg(cfg) {
  if (cfg) {
    var cols = (cfg.cols || []).map(function (x) { return { name: String(x.name || '').trim().slice(0, 30), parent: String(x.parent || '') }; })
      .filter(function (x) { return x.name && x.parent; }).slice(0, 3);
    var cards = {}; Object.keys(cfg.cards || {}).forEach(function (k) { var n = String(cfg.cards[k] || '').trim(); if (/^\d{4}$/.test(k) && n) cards[k] = n.slice(0, 30); });
    props_().setProperty('receiptCfg', JSON.stringify({ cols: cols, cards: cards }));
    try { buildReceiptReport_(true); } catch (e) {}
  }
  return receiptCfg_();
}
function last4_(v) { var s = String(v === null || v === undefined ? '' : v).replace(/\D/g, ''); return s ? ('0000' + s).slice(-4) : ''; }

/* ---------- "Receipt report" tab: one fact per cell, for tax and billing work in the spreadsheet ----------
 * Date | Vendor | <report columns, e.g. Job, Category> | Paid with | Tax | Total | Billed? | Billed on | Other tags | Check | Receipt | Note
 * Rebuilt from ArNotes (every 15 minutes and after any receipt change); edits belong in the app. */
function reportSheet_() {
  var ss = ss_(), sh = ss.getSheetByName('Receipt report');
  if (!sh) {
    sh = ss.insertSheet('Receipt report', 0);
    var data = ss.getSheetByName('Receipts');
    if (data) { try { data.protect().setDescription('ArNotes data: change receipts in the app').setWarningOnly(true); data.setTabColor('#999999'); } catch (e) {} }
  }
  return sh;
}
function buildReceiptReport_(force) {
  var d = api_receipts(), sh = reportSheet_(), cols = d.cols;
  var head = ['Date', 'Vendor', 'Type'].concat(cols.map(function (c) { return c.name; }), ['Paid with', 'Tax', 'Total', 'Billed?', 'Billed on', 'Other tags', 'Check', 'Receipt', 'Note']);
  var rows = d.rows.slice().sort(function (a, b) { return String(b.date).localeCompare(String(a.date)); });
  var key = JSON.stringify([head, rows.map(function (r) { return [r.date, r.vendor, r.kind, r.cols, r.paid, r.tax, r.total, r.billed, r.other, r.title, r.fileId]; })]);
  var h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, key));
  if (!force && props_().getProperty('rcReportHash') === h && sh.getLastRow() === rows.length + 1) return false;   // nothing changed
  var day = function (s) { return s ? new Date(+s.slice(0, 4), +s.slice(5, 7) - 1, +s.slice(8, 10)) : ''; };
  var txt = function (s) { s = String(s || ''); return /^[=+\-@]/.test(s) ? "'" + s : s; };
  var data = rows.map(function (r) {
    var chk = [];
    if (!r.vendor) chk.push('no vendor'); if (!r.date) chk.push('no date'); if (r.total === null) chk.push('no total');
    cols.forEach(function (c, i) { if (r.cols[i].length > 1) chk.push(r.cols[i].length + ' ' + c.name + ' tags: ' + r.cols[i].join(', ')); });
    return [day(r.date), txt(r.vendor), r.kind === 'invoice' ? 'Invoice' : 'Receipt'].concat(r.cols.map(function (x) { return txt(x[0]); }),
      [txt(r.paid), r.tax === null ? '' : r.tax, r.total === null ? '' : r.total, r.billed ? 'Yes' : 'No', day(r.billed), txt(r.other.join(', ')), chk.join('; '),
       r.fileId ? '=HYPERLINK("https://drive.google.com/file/d/' + r.fileId + '/view","Picture")' : '', txt(r.title)]);
  });
  sh.clear();
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#eeeeee');
  sh.setFrozenRows(1);
  sh.getRange('A1').setNote('Built by ArNotes. Change receipts, tags and "billed" in the app; this tab is rewritten to match.');
  if (data.length) {
    sh.getRange(2, 1, data.length, head.length).setValues(data);
    var at = function (name) { return head.indexOf(name) + 1; };
    sh.getRange(2, 1, data.length, 1).setNumberFormat('yyyy-mm-dd');
    sh.getRange(2, at('Billed on'), data.length, 1).setNumberFormat('yyyy-mm-dd');
    sh.getRange(2, at('Tax'), data.length, 2).setNumberFormat('$#,##0.00');
  }
  try { sh.autoResizeColumns(1, head.length); } catch (e) {}
  props_().setProperty('rcReportHash', h);
  return true;
}

/** Every receipt with its tags sorted into the report columns. */
function api_receipts() {
  var cfg = receiptCfg_(), kids = {}, tz = Session.getScriptTimeZone(), sh = receiptSheet_(), acct = acctTags_();
  readTable_('Tags').forEach(function (t) { var p = String(t.parent || ''); (kids[p] = kids[p] || []).push(String(t.name)); });
  var sets = cfg.cols.map(function (c) { var s = {}; (function walk(x) { (kids[x] || []).forEach(function (k) { s[k] = 1; walk(k); }); })(c.parent); return s; });
  var notes = {}; readTable_('Notes').forEach(function (n) { notes[n.id] = n; });
  var n = sh.getLastRow() - 1, rows = [], seenCards = {};
  if (n > 0) sh.getRange(2, 1, n, RECEIPT_COLS.length).getValues().forEach(function (r, i) {
    var o = {}; RECEIPT_COLS.forEach(function (c, j) { o[c] = r[j]; });
    var note = notes[o.noteId]; if (!note) return;                     // note deleted: receipt drops out of the report
    var tags = splitTags_(note.tags), card = last4_(o.card); if (card) seenCards[card] = 1;
    var date = o.date instanceof Date ? Utilities.formatDate(o.date, tz, 'yyyy-MM-dd') : String(o.date || '').slice(0, 10);
    var pay = String(o.pay || '') || (card ? 'card' : '');
    var paid = pay === 'cash' ? 'Cash' : pay === 'check' ? 'Check' + (o.checkNo ? ' #' + o.checkNo : '') : card ? (cfg.cards[card] || '…' + card) : pay === 'card' ? 'Card' : '';
    var total = o.total === '' || o.total === null ? null : +o.total, tax = o.tax === '' || o.tax === null ? null : +o.tax;
    rows.push({ noteId: String(o.noteId), fileId: String(o.fileId), title: String(note.title), date: date, vendor: String(o.vendor || ''), total: total, tax: tax,
      card: card, pay: pay, checkNo: String(o.checkNo || ''), paid: paid,
      cols: sets.map(function (s) { return tags.filter(function (t) { return s[t]; }); }),
      other: tags.filter(function (t) { return t !== 'Receipt' && !acct[t] && !sets.some(function (s) { return s[t]; }); }),
      kind: String(o.kind || 'receipt'),
      billed: o.billed instanceof Date ? Utilities.formatDate(o.billed, tz, 'yyyy-MM-dd') : String(o.billed || '').slice(0, 10),
      check: !o.vendor || !date || total === null });
  });
  return { cols: cfg.cols, cards: cfg.cards, seenCards: Object.keys(seenCards).sort(), rows: rows, url: ss_().getUrl() + '#gid=' + reportSheet_().getSheetId() };
}

/** Not a receipt after all: drop its row from Receipts and take the Receipt tag off the note (the note stays). */
function api_receiptRemove(noteIds) {
  var want = {}; (noteIds || []).forEach(function (id) { want[String(id)] = 1; });
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = receiptSheet_(), n = sh.getLastRow() - 1, k = RECEIPT_COLS.indexOf('noteId'), gone = 0;
    if (n > 0) { var ids = sh.getRange(2, k + 1, n, 1).getValues(); for (var i = ids.length - 1; i >= 0; i--) if (want[String(ids[i][0])]) { sh.deleteRow(i + 2); gone++; } }
  } finally { lock.releaseLock(); }
  api_batchUpdate(Object.keys(want), { removeTags: ['Receipt'] });
  try { buildReceiptReport_(); } catch (e) {}
  return gone;
}

/** Mark receipts billed to the customer (date = today) or not billed (on = false). */
function api_receiptBilled(noteIds, on) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = receiptSheet_(), n = sh.getLastRow() - 1; if (n < 1) return 0;
    var k = RECEIPT_COLS.indexOf('noteId'), b = RECEIPT_COLS.indexOf('billed'), want = {}, cnt = 0;
    (noteIds || []).forEach(function (id) { want[String(id)] = 1; });
    var rng = sh.getRange(2, b + 1, n, 1), ids = sh.getRange(2, k + 1, n, 1).getValues(), v = rng.getValues();
    var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    ids.forEach(function (r, i) { if (want[String(r[0])]) { v[i][0] = on ? (typeof on === 'string' ? on.slice(0, 10) : today) : ''; cnt++; } });
    rng.setNumberFormat('@').setValues(v);
    try { buildReceiptReport_(); } catch (e) {}
    return cnt;
  } finally { lock.releaseLock(); }
}

/** Fix a receipt's details. f: {date, vendor, total, tax, pay: 'card'|'cash'|'check'|'', card, checkNo} */
function api_receiptUpdate(noteId, f) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = receiptSheet_(), n = sh.getLastRow() - 1; if (n < 1) throw new Error('Receipt not found');
    var k = RECEIPT_COLS.indexOf('noteId'), v = sh.getRange(2, 1, n, RECEIPT_COLS.length).getValues();
    for (var i = 0; i < v.length; i++) if (String(v[i][k]) === String(noteId)) {
      var r = v[i], C = function (c) { return RECEIPT_COLS.indexOf(c); }, num = function (x) { x = String(x === null || x === undefined ? '' : x).replace(/[$,\s]/g, ''); return x === '' || isNaN(+x) ? '' : Math.round(+x * 100) / 100; };
      if (f.date !== undefined) r[C('date')] = String(f.date || '').slice(0, 10);
      if (f.vendor !== undefined) r[C('vendor')] = String(f.vendor || '').slice(0, 60);
      if (f.total !== undefined) r[C('total')] = num(f.total);
      if (f.tax !== undefined) r[C('tax')] = num(f.tax);
      if (f.pay !== undefined) r[C('pay')] = /^(card|cash|check)$/.test(f.pay) ? f.pay : '';
      if (f.card !== undefined) r[C('card')] = last4_(f.card);
      if (f.checkNo !== undefined) r[C('checkNo')] = String(f.checkNo || '').replace(/[^\w-]/g, '').slice(0, 12);
      r[C('check')] = (!r[C('vendor')] || !r[C('date')] || r[C('total')] === '') ? 'check' : '';
      sh.getRange(i + 2, 1, 1, RECEIPT_COLS.length).setValues([r]);
      try { buildReceiptReport_(); } catch (e) {}
      return true;
    }
    throw new Error('Receipt not found');
  } finally { lock.releaseLock(); }
}

/** Test only: read a photo and say what it would be, without changing anything. */
function api_ocrTest(id) { var t0 = Date.now(), text = ocrText_(id), r = classifyText_(text); return { ms: Date.now() - t0, chars: text.length, kind: r.kind, fields: r.fields, sample: text.slice(0, 5000) }; }

/* ---- Send notes by email ----
 * From the user's own Gmail (shows in Sent; replies come back to them). Each note goes in the email body
 * (text + pictures, pictures as inline images so they always show), plus a PDF of each note unless turned off.
 * Linked Drive files are attached as the file itself when they fit; Gmail's limit is 25 MB per email.
 */
var SEND_MAX_BYTES_ = 22 * 1024 * 1024;
function api_sendNotes(ids, to, message, opt) {
  opt = opt || {};
  var list = String(to || '').split(/[,;\s]+/).map(function (s) { return s.trim(); }).filter(String);
  if (!list.length) throw new Error('Who should it go to? Add an email address.');
  var bad = list.filter(function (s) { return !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(s); });
  if (bad.length) throw new Error('Not an email address: ' + bad.join(', '));
  ids = (ids || []).slice(0, 25); if (!ids.length) throw new Error('No notes picked');
  var byId = {}; readTable_('Notes').forEach(function (n) { byId[n.id] = n; });
  var notes = ids.map(function (id) { return byId[id]; }).filter(Boolean);
  if (!notes.length) throw new Error('Those notes were not found');
  var h = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
  var atts = [], inline = {}, used = 0, tooBig = [], sections = [], imgN = 0;
  function addAtt(blob) { var b = blob.getBytes().length; if (used + b > SEND_MAX_BYTES_) return false; used += b; atts.push(blob); return true; }
  notes.forEach(function (n) {
    var title = String(n.title || 'Note'), head = '<h2 style="font:600 18px sans-serif;margin:24px 0 8px;border-top:1px solid #ddd;padding-top:14px">' + esc_(title) + '</h2>';
    var mime = ''; try { mime = DriveApp.getFileById(n.docId).getMimeType(); } catch (e) { sections.push(head + '<p><i>(This note\'s file is missing.)</i></p>'); return; }
    if (mime !== MimeType.GOOGLE_DOCS) {          // a linked Drive file: send the file itself
      var f = DriveApp.getFileById(n.docId), ok = f.getSize() <= SEND_MAX_BYTES_ && addAtt(f.getBlob().setName(f.getName()));
      if (!ok) tooBig.push(f.getName());
      sections.push(head + '<p>📎 ' + esc_(f.getName()) + (ok ? ' (attached)' : ' <i>(too big to attach)</i>') + '</p>');
      return;
    }
    var v = api_noteView(n.id), html = String(v.html || '');
    var css = (html.match(/<style[^>]*>([\s\S]*?)<\/style>/i) || [, ''])[1];
    var body = (html.match(/<body[^>]*>([\s\S]*)<\/body>/i) || [, html])[1];
    // pictures: fetch each one and send it inside the email, so it shows without anyone signing in
    body = body.replace(/<img\b([^>]*?)src="([^"]+)"([^>]*)>/gi, function (m, a, src, b) {
      try {
        var blob, d = src.match(/^data:([^;,]+);base64,([\s\S]+)$/);
        if (d) blob = Utilities.newBlob(Utilities.base64Decode(d[2].replace(/\s+/g, '')), d[1], 'picture');   // Docs exports pictures inside the page
        else {
          var r = UrlFetchApp.fetch(src.replace(/&amp;/g, '&'), { headers: /googleapis|googleusercontent/.test(src) ? h : {}, muteHttpExceptions: true });
          if (r.getResponseCode() !== 200) return '<p><i>(picture could not be included)</i></p>';
          blob = r.getBlob();
        }
        var cid = 'img' + (++imgN);
        if (used + blob.getBytes().length > SEND_MAX_BYTES_) return '<p><i>(picture left out: email too big)</i></p>';
        used += blob.getBytes().length; inline[cid] = blob;
        return '<img' + a + 'src="cid:' + cid + '"' + b.replace(/style="[^"]*"/i, '') + ' style="max-width:100%;height:auto">';
      } catch (e) { return '<p><i>(picture could not be included)</i></p>'; }
    });
    var scoped = css ? '<style>' + css.replace(/(^|})\s*([^{}@]+)\{/g, function (m, close, sel) { return close + sel.split(',').map(function (s) { s = s.trim(); return /^(body|html)$/i.test(s) ? '.arn' + n.id.slice(0, 8) : '.arn' + n.id.slice(0, 8) + ' ' + s; }).join(',') + '{'; }) + '</style>' : '';
    sections.push(head + scoped + '<div class="arn' + n.id.slice(0, 8) + '" style="max-width:none;padding:0">' + body + '</div>');
    (v.atts || []).forEach(function (a) {
      try { var af = DriveApp.getFileById(a.fileId); if (!(af.getSize() <= SEND_MAX_BYTES_ && addAtt(af.getBlob().setName(String(a.filename))))) tooBig.push(String(a.filename)); } catch (e) {}
    });
    if (opt.pdf !== false) {
      try { var pdf = Utilities.newBlob(exportPdf_(n.docId), 'application/pdf', safeFile_(title) + '.pdf'); if (!addAtt(pdf)) tooBig.push(title + '.pdf'); } catch (e) {}
    }
  });
  var subject = notes.length === 1 ? String(notes[0].title) : notes.length + ' notes: ' + notes.map(function (n) { return n.title; }).join(', ').slice(0, 120);
  var msg = String(message || '').trim();
  var htmlBody = '<div style="font:15px/1.5 sans-serif;max-width:720px">' + (msg ? '<p>' + esc_(msg).replace(/\n/g, '<br>') + '</p>' : '') + sections.join('') +
    (tooBig.length ? '<p style="color:#a33">Too big to attach: ' + esc_(tooBig.join(', ')) + '</p>' : '') +
    '<p style="color:#888;font-size:12px;margin-top:24px">Sent from ArNotes</p></div>';
  var plain = (msg ? msg + '\n\n' : '') + notes.map(function (n) { return '• ' + n.title; }).join('\n') + '\n\n(The notes are in this email; open it in a mail app that shows formatting.)';
  if (opt.dry) return { dry: true, to: list, subject: subject, htmlBytes: htmlBody.length, pictures: imgN, attached: atts.map(function (b) { return b.getName(); }), bytes: used, tooBig: tooBig };
  gmailSend_({ to: list.join(', '), subject: subject, plain: plain, html: htmlBody, attachments: atts, inline: inline });
  try { remember_(list); } catch (e) {}
  return { ok: true, to: list, notes: notes.length, attached: atts.length, tooBig: tooBig };
}
function safeFile_(s) { return String(s || 'note').replace(/[\\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 80) || 'note'; }
/** Addresses this user has sent ArNotes notes to, most recent first (kept so they come up first next time). */
function remember_(list) {
  var p = props_(), prev = []; try { prev = JSON.parse(p.getProperty('sentTo') || '[]'); } catch (e) {}
  list.forEach(function (e) { e = e.toLowerCase(); prev = prev.filter(function (x) { return x !== e; }); prev.unshift(e); });
  p.setProperty('sentTo', JSON.stringify(prev.slice(0, 40)));
  try { CacheService.getUserCache().remove('arnote_contacts'); } catch (e) {}
}
/** People to suggest in the To box: who you've sent notes to, who you email (Sent mail, last year), and ArNotes Users. */
function api_contacts() {
  var cache = CacheService.getUserCache(), hit = cache.get('arnote_contacts'); if (hit) return JSON.parse(hit);
  var me = Session.getEffectiveUser().getEmail().toLowerCase(), seen = {}, out = [];
  function add(name, email, w) {
    email = String(email || '').trim().toLowerCase(); if (!email || email === me || !/@/.test(email) || /no-?reply|notifications?@|mailer-daemon/.test(email)) return;
    var c = seen[email]; if (!c) { c = seen[email] = { email: email, name: '', n: 0 }; out.push(c); }
    c.n += w; if (name && !c.name) c.name = String(name).replace(/^"|"$/g, '').trim();
  }
  try { JSON.parse(props_().getProperty('sentTo') || '[]').forEach(function (e, i) { add('', e, 100 - i); }); } catch (e) {}
  try {
    if (gmailLegacy_()) {
      GmailApp.getMessagesForThreads(GmailApp.search('in:sent newer_than:1y', 0, 150)).forEach(function (ms) { ms.forEach(function (m) {
        if (String(m.getFrom()).toLowerCase().indexOf(me) < 0) return;
        [m.getTo(), m.getCc()].join(',').split(/,(?=(?:[^"]*"[^"]*")*[^"]*$)/).forEach(function (s) { var mm = s.match(/^\s*(.*?)\s*<([^>]+)>\s*$/); if (mm) add(mm[1], mm[2], 1); else add('', s, 1); });
      }); });
    }
    var sent = gmailLegacy_() ? [] : gmail_('messages?maxResults=300&q=' + encodeURIComponent('in:sent newer_than:1y')).messages || [];
    for (var i = 0; i < sent.length; i += 50) {
      UrlFetchApp.fetchAll(sent.slice(i, i + 50).map(function (x) {
        return { url: GM_ + 'messages/' + x.id + '?format=metadata&metadataHeaders=From&metadataHeaders=To&metadataHeaders=Cc', headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true };
      })).forEach(function (r) {
        if (r.getResponseCode() !== 200) return;
        var h = {}; ((JSON.parse(r.getContentText()).payload || {}).headers || []).forEach(function (x) { h[x.name.toLowerCase()] = x.value; });
        if (String(h.from || '').toLowerCase().indexOf(me) < 0) return;
        [h.to || '', h.cc || ''].join(',').split(/,(?=(?:[^"]*"[^"]*")*[^"]*$)/).forEach(function (s) {
          var mm = s.match(/^\s*(.*?)\s*<([^>]+)>\s*$/); if (mm) add(mm[1], mm[2], 1); else add('', s, 1);
        });
      });
    }
  } catch (e) {}
  try { if (isLicenceServer_()) userRows_().rows.forEach(function (u) { add(u.name, u.contact || u.email, 2); }); } catch (e) {}
  out.sort(function (a, b) { return b.n - a.n; });
  out = out.slice(0, 300).map(function (c) { return { email: c.email, name: c.name }; });
  try { cache.put('arnote_contacts', JSON.stringify(out), 21600); } catch (e) {}
  return out;
}


/* ---- Link notes: a note that is just a web link gets the page's title, description and preview picture ----
 * Works for links shared from a phone, links emailed in, notes typed with only a link, and older such notes
 * (they get their preview the first time they're opened). The link itself always stays in the note. */
var URL_RE_ = /https?:\/\/[^\s<>"']+[^\s<>"'.,;:!?)\]]/g;
/** The single link in a short bit of text (a shared page, an email that is just a link), else ''. */
function soleUrl_(text) {
  text = String(text || ''); var m = text.match(URL_RE_) || [];
  var uniq = m.filter(function (u, i) { return m.indexOf(u) === i; });
  if (uniq.length !== 1) return '';
  return text.replace(URL_RE_, '').replace(/\s+/g, ' ').trim().length <= 300 ? cleanUrl_(uniq[0]) : '';
}
/** A video played inside Google's search results shares the search page (…/search?q=…#…vid:p_8qG98AtgY,st:252).
 *  Turn that into the video's own YouTube link, keeping where it was paused. Any other link comes back unchanged. */
function cleanUrl_(u) {
  u = String(u || '');
  if (!/^https?:\/\/(www\.)?google\.[a-z.]+\/search\?/i.test(u)) return u;
  var h = u.indexOf('#') >= 0 ? decodeURIComponentSafe_(u.slice(u.indexOf('#'))) : '';
  var v = (h.match(/[,:#&]vid:([\w-]{11})(?![\w-])/) || [])[1]; if (!v) return u;
  var st = +((h.match(/[,:]st:(\d+)/) || [])[1] || 0);
  return 'https://www.youtube.com/watch?v=' + v + (st ? '&t=' + st + 's' : '');
}
function decodeURIComponentSafe_(s) { try { return decodeURIComponent(s); } catch (e) { return s; } }
/** Every link in a piece of text, cleaned (see cleanUrl_). */
function cleanLinks_(text) { return String(text || '').replace(URL_RE_, function (u) { return cleanUrl_(u); }); }
/** Title, description, site name and picture of a web page (from its og:/twitter: tags or its <title>). */
function linkInfo_(url) {
  if (/^https?:\/\/(www\.|m\.)?(youtube\.com|youtu\.be)\//i.test(url)) {      // YouTube shows robots a cookie page: ask its oEmbed instead
    try {
      var y = UrlFetchApp.fetch('https://www.youtube.com/oembed?format=json&url=' + encodeURIComponent(url), { muteHttpExceptions: true });
      if (y.getResponseCode() === 200) { var j = JSON.parse(y.getContentText()); return { url: url, title: String(j.title || '').slice(0, 200), desc: j.author_name ? 'Video by ' + j.author_name : '', site: 'YouTube', image: j.thumbnail_url || '' }; }
    } catch (e) {}
  }
  var r = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true,
    headers: { 'User-Agent': 'Mozilla/5.0 (compatible; ArNotes link preview)', 'Accept': 'text/html,*/*;q=0.5' } });
  if (r.getResponseCode() >= 400) return null;
  var hd = r.getHeaders() || {}, ct = String(hd['Content-Type'] || hd['content-type'] || '');
  if (ct && !/html/i.test(ct)) return null;
  var html = r.getContentText().slice(0, 400000), head = (html.match(/<head[\s\S]*?<\/head>/i) || [html.slice(0, 120000)])[0];
  function meta(k) {
    var re = new RegExp('<meta[^>]+(?:property|name)=["\']' + k + '["\'][^>]*>', 'i'), t = head.match(re); if (!t) return '';
    var c = t[0].match(/content=["']([^"']*)["']/i); return c ? decode_(c[1]) : '';
  }
  var title = meta('og:title') || meta('twitter:title') || decode_(((head.match(/<title[^>]*>([\s\S]*?)<\/title>/i) || [, ''])[1]));
  var img = meta('og:image') || meta('og:image:url') || meta('twitter:image');
  if (img && !/^https?:/i.test(img)) img = img.indexOf('//') === 0 ? 'https:' + img : url.replace(/^(https?:\/\/[^\/]+).*$/, '$1') + (img[0] === '/' ? '' : '/') + img;
  return { url: url, title: title.replace(/\s+/g, ' ').trim().slice(0, 200), desc: (meta('og:description') || meta('description') || meta('twitter:description')).replace(/\s+/g, ' ').trim().slice(0, 500),
    site: meta('og:site_name') || url.replace(/^https?:\/\/(www\.)?([^\/]+).*$/, '$2'), image: img };
}
function decode_(s) {
  return String(s || '').replace(/&amp;/g, '&').replace(/&quot;/g, '"').replace(/&#39;|&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>')
    .replace(/&#(\d+);/g, function (m, n) { return String.fromCharCode(+n); }).replace(/&#x([0-9a-f]+);/gi, function (m, n) { return String.fromCharCode(parseInt(n, 16)); });
}
/** Put the page's preview at the top of a note's Doc (under the Notebook line). Returns the page info, or null. */
function addLinkCard_(docId, url) {
  if (typeof isMapUrl_ === 'function' && isMapUrl_(url)) { try { return addPlaceCard_(docId, url, ''); } catch (e) { Logger.log('Place card: ' + e); } }   // map pins get a place card
  var info = null; try { info = linkInfo_(url); } catch (e) { Logger.log('Link preview ' + url + ': ' + e); }
  if (!info || (!info.title && !info.desc && !info.image)) return null;
  var doc = DocumentApp.openById(docId), b = doc.getBody(), at = 1;
  var first = b.getChild(0); if (!(first.getType() === DocumentApp.ElementType.PARAGRAPH && /^Notebook:/.test(first.asParagraph().getText()))) at = 0;
  if (info.image) {
    try {
      var ir = UrlFetchApp.fetch(info.image, { muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0 (compatible; ArNotes link preview)' } });
      var blob = ir.getResponseCode() === 200 ? ir.getBlob() : null;
      if (blob && /^image\/(jpeg|png|gif)/i.test(blob.getContentType() || '') && blob.getBytes().length < 4 * 1024 * 1024) { inlineImg_(b.insertParagraph(at, ''), blob, 420, 260); at++; }
    } catch (e) {}
  }
  if (info.title) { var tp = b.insertParagraph(at++, info.title); tp.editAsText().setBold(true).setFontSize(13).setLinkUrl(info.url); }
  if (info.desc) b.insertParagraph(at++, info.desc).editAsText().setBold(false).setFontSize(11).setLinkUrl(null);
  var sp = b.insertParagraph(at++, '🔗 ' + info.site); sp.editAsText().setBold(false).setFontSize(10).setForegroundColor('#666666').setLinkUrl(null);
  sp.editAsText().setLinkUrl(sp.getText().length - info.site.length, sp.getText().length - 1, info.url);
  b.insertParagraph(at, '').editAsText().setBold(false).setFontSize(11).setForegroundColor('#000000').setLinkUrl(null);
  doc.saveAndClose();
  return info;
}
/** Older notes that are only a link: add the page preview once (the app asks when such a note is opened). */
function api_linkCard(noteId) {
  var p = props_(), done = []; try { done = JSON.parse(p.getProperty('linkCards') || '[]'); } catch (e) {}
  if (done.indexOf(noteId) >= 0) return 0;
  var n = readTable_('Notes').filter(function (x) { return x.id === noteId; })[0];
  if (!n || n.source === 'link') return 0;
  var doc; try { doc = DocumentApp.openById(n.docId); } catch (e) { return 0; }
  var b = doc.getBody(), txt = b.getText().replace(/^Notebook:[^\n]*\n?/, ''), hasImg = b.getImages().length > 0; doc.saveAndClose();
  done.push(noteId); p.setProperty('linkCards', JSON.stringify(done.slice(-400)));
  var url = soleUrl_(txt); if (!url || hasImg) return 0;
  var info = addLinkCard_(n.docId, url); if (!info) return 0;
  var t = (info.title && (soleUrl_(n.title) || /^(Untitled Note|Shared|Email)$/i.test(String(n.title)))) ? info.title.slice(0, 120) : '';
  api_updateNote(noteId, t ? { title: t } : {});
  return { n: 1, title: t };
}

/* ---- Storage check: how much Drive space ArNotes uses, and how much older photo notes could give back ----
 * Notes made before Nov 2026 could hold a full-size copy of a photo inside the note's Doc as well as the original
 * attachment. This only measures (read-only); it changes nothing. */
function api_storageReport() {
  var p = props_(), h = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
  function list(folderId) {
    var out = [], tok = '';
    do {
      var u = 'https://www.googleapis.com/drive/v3/files?pageSize=1000&fields=nextPageToken,files(id,name,mimeType,quotaBytesUsed,createdTime)&q=' +
        encodeURIComponent("'" + folderId + "' in parents and trashed = false") + (tok ? '&pageToken=' + tok : '');
      var j = JSON.parse(UrlFetchApp.fetch(u, { headers: h }).getContentText()); out = out.concat(j.files || []); tok = j.nextPageToken || '';
    } while (tok);
    return out;
  }
  var docs = list(p.getProperty('notesId')), atts = list(p.getProperty('attId'));
  var about = JSON.parse(UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/about?fields=storageQuota', { headers: h }).getContentText()).storageQuota || {};
  var byDoc = {}; readTable_('Notes').forEach(function (n) { byDoc[n.docId] = n; });
  var imgAtts = {}; readTable_('Attachments').forEach(function (a) { if (/^image\//.test(String(a.mime))) (imgAtts[a.noteId] = imgAtts[a.noteId] || []).push(+a.bytes || 0); });
  var sum = function (a, k) { return a.reduce(function (s, x) { return s + (+x[k] || 0); }, 0); };
  var cands = [];
  docs.forEach(function (d) {
    var n = byDoc[d.id], size = +d.quotaBytesUsed || 0; if (!n || size < 1024 * 1024) return;
    var imgs = imgAtts[n.id] || [];
    var keep = Math.max(imgs.length, 1) * 350 * 1024;                  // what small previews would take
    cands.push({ title: String(n.title), created: d.createdTime, docMB: +(size / 1048576).toFixed(1), photos: imgs.length, saveMB: +(Math.max(0, size - keep) / 1048576).toFixed(1) });
  });
  cands.sort(function (a, b) { return b.saveMB - a.saveMB; });
  var MB = function (b) { return +(b / 1048576).toFixed(0); };
  return {
    driveUsedMB: MB(+about.usage || 0), driveLimitMB: MB(+about.limit || 0),
    notes: { count: docs.length, MB: MB(sum(docs, 'quotaBytesUsed')) },
    attachments: { count: atts.length, MB: MB(sum(atts, 'quotaBytesUsed')) },
    bigNotes: { count: cands.length, MB: +cands.reduce(function (s, c) { return s + c.docMB; }, 0).toFixed(0),
      withPhotoAttachments: cands.filter(function (c) { return c.photos; }).length,
      couldSaveMB: +cands.filter(function (c) { return c.photos; }).reduce(function (s, c) { return s + c.saveMB; }, 0).toFixed(0) },
    top: cands.slice(0, 15)
  };
}


/** Tags ArNotes ships that older set-ups don't have yet (When › Now › Tasks, Cash under the receipt category tag).
 *  Runs once per set-up, from the app's first load after an update; never renames or moves anything. */
function ensureShipTags_() {
  var p = props_(); if (p.getProperty('shipTags') === '4') return false;
  var lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) return false;   // two app windows opening at once must not both add the tags
  try {
  if (p.getProperty('shipTags') === '4') return false;
  var sh = ss_().getSheetByName('Tags'), have = {}, added = [];
  // remove any tag listed twice (keeps the first)
  var rows = sh.getDataRange().getValues(), seen = {};
  for (var i = 1; i < rows.length; i++) { var k = String(rows[i][0]).toLowerCase(); if (k && seen[k]) seen[k].push(i + 1); else seen[k] = []; }
  var dup = []; Object.keys(seen).forEach(function (k) { dup = dup.concat(seen[k]); });
  dup.sort(function (a, b) { return b - a; }).forEach(function (r) { sh.deleteRow(r); });
  readTable_('Tags').forEach(function (t) { have[String(t.name).toLowerCase()] = String(t.parent || ''); });
  function add(name, parent) { if (have.hasOwnProperty(name.toLowerCase())) return; sh.appendRow([name, parent]); have[name.toLowerCase()] = parent; added.push(name); }
  if (!have.hasOwnProperty('when')) add('When', '');
  if (!have.hasOwnProperty('now')) add('Now', 'When');
  if (!have.hasOwnProperty('completed')) add('Completed', 'When');
  add('Tasks', 'Now');
  var cat = 'Expense Categories';
  try { (receiptCfg_().cols || []).forEach(function (c) { if (/categor/i.test(c.name || '') && c.parent) cat = c.parent; }); } catch (e) {}
  if (!have.hasOwnProperty(cat.toLowerCase())) add(cat, '');
  add('Cash', cat);
  add(FRIENDS_ROOT_, '');
  p.setProperty('shipTags', '4');
  return added;
  } finally { lock.releaseLock(); }
}

/* ---- Starter notes that come with ArNotes: three how-to notes tagged Tasks, so they show in the Tasks box on Home ----
 * Made once per set-up (new ones at setup, existing ones on their first load after the update). Links in them open parts
 * of the person's own ArNotes (APP_URL?open=…). Each release also arrives as a "What's new" note tagged Tasks. */
function appLink_(where, text) { return '<a href="' + APP_URL + '?open=' + encodeURIComponent(where) + '">' + text + '</a>'; }
var STARTER_INSTALL_HTML_ = function () { return '' +
  '<p>ArNotes works on any phone, tablet or computer. Each device needs your private <b>pairing link</b> once; after that ArNotes opens like any other app. When you\'re done, tick this task on Home and press <b>✓ Completed</b>.</p>' +
  '<h2>Get your pairing link</h2><ul>' +
  '<li>On a device that already has ArNotes, go to ' + appLink_('settings:dev', 'Settings → Devices') + ' and press <b>Copy pairing link</b> (or <b>Share…</b> on a phone). Email or text it to yourself.</li>' +
  '<li>Setting up for the first time? It\'s the link you emailed yourself at the end of setup.</li>' +
  '<li>Keep it private: it is the key to your notes. Don\'t paste it into a note you might share.</li></ul>' +
  '<h2>Android phone or tablet</h2><ol>' +
  '<li>Open the pairing link in <b>Chrome</b>.</li>' +
  '<li>Tap the <b>⋮</b> menu → <b>Install app</b> (or <b>Add to Home screen</b>). ArNotes is now an app on your phone.</li>' +
  '<li>To send things in: in your gallery, Chrome or a text, tap <b>Share → ArNotes</b>.</li></ol>' +
  '<h2>iPhone or iPad</h2><ol>' +
  '<li>Open the pairing link in <b>Safari</b>.</li>' +
  '<li>Tap <b>Share</b> (the square with the arrow) → <b>Add to Home Screen</b>.</li>' +
  '<li>To send photos, texts and web pages in, tap <b>Share → Mail</b> and send them to your ArNotes email address (' + appLink_('settings:in', 'Settings → Getting things in → Email to ArNotes') + '). iPhone doesn\'t let web apps appear in the Share menu.</li></ol>' +
  '<h2>Computer (Windows, Mac or Chromebook)</h2><ol>' +
  '<li>Open the pairing link in <b>Chrome</b> (Edge works too).</li>' +
  '<li>To make it an app with its own window: click the install icon at the right end of the address bar, or <b>⋮</b> → <b>Cast, save and share → Install page as app</b>.</li>' +
  '<li>Add the <b>📌 Save to ArNotes</b> button: ' + appLink_('settings:in', 'Settings → Getting things in → Save to ArNotes button') + ', then drag it to your bookmarks bar (<b>Ctrl+Shift+B</b> shows the bar). One click saves the page you\'re on.</li>' +
  '<li>Use several Chrome profiles or Google accounts? Open the pairing link once in each profile.</li></ol>' +
  '<p>Your ArNotes address is <a href="' + APP_URL + '">' + APP_URL + '</a>. It opens your notes on any device you have paired.</p>' +
  '<h2>What ArNotes does</h2><ul>' +
  '<li><b>Inbox:</b> photos, web pages, emails, files and notes land here to be tagged.</li>' +
  '<li><b>Tags:</b> file anything under as many tags as you like (Who, What, When, Where), then drill down to find it.</li>' +
  '<li><b>Photos:</b> one gallery for all your pictures, by tag or on a map.</li>' +
  '<li><b>Receipts:</b> photos of receipts are read for you, then reported by job and category.</li>' +
  '<li><b>Search, Shortcuts and Tasks:</b> find anything fast; keep to-dos on Home.</li>' +
  '<li><b>Send and Export for AI:</b> email or text notes, or hand them to Claude, ChatGPT or Gemini.</li></ul>' +
  '<p>Next: {note2}.</p>'; };
var STARTER_START_HTML_ = function () { return '' +
  '<p>ArNotes keeps <b>everything in one place, filed the same way</b>: notes you write, photos, web pages and bookmarks, emails, receipts, business cards, PDFs, and files you already keep in Google Drive. Each one becomes a note, and every note is filed with tags.</p>' +
  '<h2>Why tags beat folders</h2><ul>' +
  '<li>A file lives in one folder. A note can have <b>as many tags as you like</b>, so it shows up everywhere you would look for it.</li>' +
  '<li>Example: one photo of a tire receipt can be tagged <b>Receipt</b>, <b>Vehicles › Truck</b>, a job, and <b>Expense Categories › Vehicle</b>. It\'s in all four places at once, with no copies.</li>' +
  '<li>Tags nest, so you can drill down: <b>What › Vehicles › Truck</b>. Tap a tag to see everything under it, including the tags inside it.</li>' +
  '<li>ArNotes starts you with four big groups: ' + appLink_('tag:Who', 'Who') + ' (people), ' + appLink_('tag:What', 'What') + ' (things and projects), ' + appLink_('tag:When', 'When') + ' (timing: Now, Next, Someday… and Completed) and ' + appLink_('tag:Where', 'Where') + ' (places). Add your own tags under any of them.</li>' +
  '<li>Tags you make while tagging go right where you want them in the tree; they are kept in A–Z order.</li></ul>' +
  '<h2>How things flow</h2><ol>' +
  '<li><b>Get it in:</b> share from your phone, use the Save to ArNotes button, forward an email, add files, or write a note. It lands in your ' + appLink_('inbox', 'Inbox') + '.</li>' +
  '<li><b>Tag it:</b> give it a tag or two. Receipts and business cards are read and tagged for you to check.</li>' +
  '<li><b>File it:</b> it moves to your ' + appLink_('cabinet', 'Cabinet') + ', where tags and search find it in seconds.</li></ol>' +
  '<h2>Things to try first</h2><ul>' +
  '<li>Share a photo or a web page from your phone, then tag it in the Inbox.</li>' +
  '<li>Tag a note <b>Tasks</b> (When › Now › Tasks): it shows in the Tasks box on ' + appLink_('home', 'Home') + '. These starter notes are tasks too.</li>' +
  '<li>Link the Google Drive files you already have (Inbox → <b>🔗 Link Drive files</b>) and wrangle them with tags, without moving them.</li></ul>' +
  '<p>Your notes are Google Docs in the <b>ArNotes</b> folder of your own Google Drive, backed up every day. Nobody else can see them unless you send or share them.</p>' +
  '<p>Next: {note3}.</p>'; };
var STARTER_HOWTO_HTML_ = function () { return '' +
  '<p>A map of ArNotes. Each link opens that part of your own ArNotes.</p>' +
  '<h2>Every day</h2><ul>' +
  '<li>' + appLink_('home', '<b>Home</b>') + ': your newest notes, Inbox, Tasks, Shortcuts, a scratch pad and your top tags.</li>' +
  '<li>' + appLink_('inbox', '<b>Inbox</b>') + ': new things waiting for tags. Open one, add tags, then file it to the Cabinet. Tick several to tag them together. <b>Check for new</b> brings in emails and Drive files right away.</li>' +
  '<li>' + appLink_('tag:Tasks', '<b>Tasks</b>') + ': notes tagged Tasks. On Home, tap a task\'s tag to move it to another When tag, tick it and press <b>✓ Completed</b>, or <b>🗑 Delete task</b>.</li>' +
  '<li><b>Search</b> (top left): titles and text. Click or tap it to see recent searches and notes you opened lately.</li></ul>' +
  '<h2>Finding what you filed</h2><ul>' +
  '<li>' + appLink_('tags', '<b>Tags</b>') + ': your whole tag tree. Tap a tag, then a tag inside it, to drill down.</li>' +
  '<li>' + appLink_('cabinet', '<b>Cabinet</b>') + ': everything you have filed, by tag.</li>' +
  '<li>' + appLink_('shortcuts', '<b>Shortcuts</b>') + ': notes you bookmarked with ★.</li>' +
  '<li>' + appLink_('all', '<b>All notes</b>') + ': every note, newest first.</li></ul>' +
  '<h2>Pictures and money</h2><ul>' +
  '<li>' + appLink_('photos', '<b>Photos</b>') + ': all your pictures and videos, by tag or on a map. Start a note from a photo with <b>📝 Note with this photo</b>.</li>' +
  '<li>' + appLink_('receipts', '<b>Receipts</b>') + ': receipts by job and expense category, billed or not, with a printable report.</li></ul>' +
  '<h2>Working with a note</h2><ul>' +
  '<li><b>✏️ Edit</b> right in ArNotes, or <b>＋ Add text</b> to add a few lines at the end.</li>' +
  '<li><b>✉ Send</b> emails notes from your Gmail; <b>Share as PDF</b> texts them from your phone.</li>' +
  '<li><b>🖨 Print</b>, <b>⇩ Download</b> and <b>Export for AI</b>.</li></ul>' +
  '<h2>Settings and help</h2><ul>' +
  '<li>' + appLink_('settings', '<b>Settings</b>') + ': getting things in (email address, Save to ArNotes button, linked Drive folders), receipts, devices, sharing and backup.</li>' +
  '<li>The full guide is under ' + appLink_('settings:help', 'Settings → Help & backup → Getting started') + '.</li>' +
  '<li>Install on another device: {note1}. The big picture: {note2}. The overview: <b>Welcome to ArNotes</b>.</li>' +
  '<li>When ArNotes gets an update, a <b>What\'s new</b> note shows up in your Tasks.</li></ul>'; };
var STARTER_NOTES_ = [
  { key: 'n1', title: '1. Install ArNotes on your phone and computer', html: STARTER_INSTALL_HTML_ },
  { key: 'n2', title: '2. Getting started: everything in one place', html: STARTER_START_HTML_ },
  { key: 'n3', title: '3. How to use ArNotes', html: STARTER_HOWTO_HTML_ }];
/** A formatted note, filed in the Cabinet and tagged Tasks. */
function taskNote_(title, html) {
  var n = createHtmlNote_(title, html);
  try { api_updateNote(n.id, { tags: ['Tasks'], notebook: 'Cabinet' }); } catch (e) { Logger.log('Task note ' + title + ': ' + e); }
  return n;
}
function ensureStarterNotes_() {
  var p = props_(); if (p.getProperty('starterNotes') === '1') return false;
  var lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) return false;
  try {
    if (p.getProperty('starterNotes') === '1') return false;
    if (!p.getProperty('notesId')) return false;               // not set up yet
    var ids = {}, links = {}, fresh = readTable_('Notes').length < 5;
    // made in order 3, 2, 1 so each can link to the next one; the list shows them newest first, so 1 is on top
    for (var i = STARTER_NOTES_.length - 1; i >= 0; i--) {
      var s = STARTER_NOTES_[i], h = s.html();
      h = h.replace(/\{note(\d)\}/g, function (m, k) { return links['n' + k] || ('"' + STARTER_NOTES_[+k - 1].title + '"'); });
      var n = taskNote_(s.title, h); ids[s.key] = n.id;
      links[s.key] = '<a href="' + APP_URL + '?open=' + encodeURIComponent('note:' + n.id) + '">' + s.title + '</a>';
      Utilities.sleep(1100);                                   // distinct created times, so the order holds
    }
    // notes made before the one they mention name it in quotes: turn those into links now that all three exist
    Object.keys(ids).forEach(function (k) { try { var d = DocumentApp.openById(noteDoc_(ids[k])), b = d.getBody();
      STARTER_NOTES_.forEach(function (s2) { fixStarterRef_(b, s2.title, APP_URL + '?open=' + encodeURIComponent('note:' + ids[s2.key])); }); d.saveAndClose(); } catch (e) { Logger.log('Starter links: ' + e); } });
    if (fresh && !isLicenceServer_()) p.setProperty('releaseTaskN', p.getProperty('releaseInstalled') || '0');   // a new set-up doesn't need a What's new note
    p.setProperty('starterNotes', '1'); p.setProperty('starterNoteIds', JSON.stringify(ids));
    return ids;
  } finally { lock.releaseLock(); }
}
function noteDoc_(id) { return ss_().getSheetByName('Notes').getRange(findNoteRow_(id), NOTE_COLS.indexOf('docId') + 1).getValue(); }
/** Turn the quoted title of a starter note (made before it existed) into a link to it. */
function fixStarterRef_(body, title, url) {
  var q = '"' + title + '"', f = body.findText(q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'));
  while (f) {
    var t = f.getElement().asText(), a = f.getStartOffset(), z = f.getEndOffsetInclusive();
    t.deleteText(z, z); t.deleteText(a, a);                      // drop the quote marks
    t.setLinkUrl(a, z - 2, url);
    f = body.findText(q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'));
  }
}
/** A "What's new" note, tagged Tasks, for each release this ArNotes gets. */
function releaseTaskHtml_(text) {
  var lines = String(text || '').split('\n').map(function (l) { return l.replace(/^\s*[-•]\s*/, '').trim(); }).filter(String);
  var e = function (s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
  return '<p>ArNotes was updated. Here\'s what changed:</p>' + (lines.length ? '<ul>' + lines.map(function (l) { return '<li>' + e(l) + '</li>'; }).join('') + '</ul>' : '<p>Small fixes and improvements.</p>') +
    '<p>Refresh ArNotes (or close and reopen the app) to get the new version. When you\'ve read this, tick it on Home and press <b>✓ Completed</b>. Earlier releases: ' + appLink_('settings:help', 'Settings → Help & backup') + '.</p>';
}
function releaseTask_(n, text) {
  n = +n || 0; var p = props_(); if (!n || n <= (+p.getProperty('releaseTaskN') || 0)) return false;
  p.setProperty('releaseTaskN', String(n));
  taskNote_('What\'s new in ArNotes: Release ' + n, releaseTaskHtml_(text));
  return true;
}
/** A friend's copy, on load: a note for the release it now runs, if it hasn't had one. */
function ensureReleaseTask_() {
  if (isLicenceServer_()) return false;
  var p = props_(), n = +p.getProperty('releaseInstalled') || 0; if (!n || n <= (+p.getProperty('releaseTaskN') || 0)) return false;
  var lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) return false;
  try {
    var notes = []; try { notes = JSON.parse(p.getProperty('releaseNotes') || '[]'); } catch (e) {}
    var r = notes.filter(function (x) { return +x.n === n; })[0] || {};
    return releaseTask_(n, r.text || '');
  } finally { lock.releaseLock(); }
}
/** The app calls this after it has loaded: makes the starter notes and the What's new note if they're due.
 * Returns true when it added something, so the app reloads the list. */
function api_ensureTasks() {
  var a = false, b = false;
  try { a = !!ensureStarterNotes_(); } catch (e) { Logger.log('Starter notes: ' + e); }
  var w = false; try { Utilities.sleep(a ? 1100 : 0); w = !!ensureWelcomeNote_(); } catch (e) { Logger.log('Welcome note: ' + e); }
  try { b = !!ensureReleaseTask_(); } catch (e) { Logger.log('Release task: ' + e); }
  var g = 0; try { g = purgeOldTrash_(); } catch (e) { Logger.log('Trash sweep: ' + e); }
  return a || b || w || g > 0;
}
/* ---- "Welcome to ArNotes": the overview note, first in the starter Tasks (made after the other three, so it sits on top) ---- */
var STARTER_WELCOME_HTML_ = function (links) { links = links || {}; var L = function (k, t) { return links[k] ? '<a href="' + links[k] + '">' + t + '</a>' : '"' + t + '"'; };
  return '' +
  '<p><b>Tag — you\'re it.</b> ArNotes keeps your notes, photos, receipts and business cards in one simple app, and every bit of it lives in <b>your own Google Drive</b>. Nothing is locked inside someone else\'s service: notes are Google Docs, photos stay as normal files, and the index is a Google Sheet you can open any time.</p>' +
  '<p>Take a picture of a receipt and ArNotes puts it in your Inbox to tag with an expense category and/or a job name, making tax time or billing by job a breeze.</p>' +
  '<p>It replaces Evernote for people who want one place to drop everything, tag it once, and find it again in seconds, on a phone or a computer.</p>' +
  '<h2>What you can do</h2><ul>' +
  '<li>' + appLink_('home', '<b>Home</b>') + ': your Tasks, newest notes, Inbox and more. Type a task in the Tasks box and press Enter; drag a box by its title to arrange Home your way.</li>' +
  '<li><b>Get things in:</b> share photos and web pages from your phone, click the Save to ArNotes button on a computer, forward emails, link files you already keep in Google Drive, or write a note. It all lands in your ' + appLink_('inbox', 'Inbox') + '.</li>' +
  '<li><b>Tag and file:</b> give each note a tag or two (Who, What, When, Where, or your own) and file it to the ' + appLink_('cabinet', 'Cabinet') + '. One note can sit under many tags at once.</li>' +
  '<li><b>Find it:</b> search, drill down by ' + appLink_('tags', 'Tags') + ', or star a note for ' + appLink_('shortcuts', 'Shortcuts') + '.</li>' +
  '<li>' + appLink_('photos', '<b>Photos</b>') + ': one gallery for all your pictures and videos, by tag, by place or on a map.</li>' +
  '<li>' + appLink_('receipts', '<b>Receipts</b>') + ': receipts are read for you (vendor, date, total, tax, card), then reported by job and category, billed or not.</li>' +
  '<li><b>Share and send:</b> email or text notes, print or download them, share a whole tag as a read-only link, or export notes for an AI.</li></ul>' +
  '<h2>Start here</h2><ol>' +
  '<li>' + L('n1', '1. Install ArNotes on your phone and computer') + '</li>' +
  '<li>' + L('n2', '2. Getting started: everything in one place') + '</li>' +
  '<li>' + L('n3', '3. How to use ArNotes') + '</li></ol>' +
  '<p>Tick each one on Home and press <b>✓ Completed</b> when you\'re done. When ArNotes gets an update, a <b>What\'s new</b> note shows up in your Tasks.</p>' +
  '<p>Your data stays yours: everything runs under your own Google account and is backed up every day. Nobody else sees your notes unless you send or share them.</p>'; };
function ensureWelcomeNote_() {
  var p = props_(); if (p.getProperty('welcomeNote') === '1' || p.getProperty('starterNotes') !== '1') return false;
  var lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) return false;
  try {
    if (p.getProperty('welcomeNote') === '1') return false;
    var ids = {}; try { ids = JSON.parse(p.getProperty('starterNoteIds') || '{}'); } catch (e) {}
    var links = {}; Object.keys(ids).forEach(function (k) { links[k] = APP_URL + '?open=' + encodeURIComponent('note:' + ids[k]); });
    var n = taskNote_('Welcome to ArNotes', STARTER_WELCOME_HTML_(links));
    p.setProperty('welcomeNote', '1'); ids.n0 = n.id; p.setProperty('starterNoteIds', JSON.stringify(ids));
    return true;
  } finally { lock.releaseLock(); }
}

/* ---- Spreadsheet notes: a Google Sheet that is a note (tags, Inbox, Cabinet, search, Tasks, Trash all the same) ---- */
function api_createSheetNote(title, tags) {
  title = String(title || '').replace(/\s+/g, ' ').trim().slice(0, 200) || 'Untitled spreadsheet';
  tags = (tags || []).filter(String);
  var ss = SpreadsheetApp.create(title), f = DriveApp.getFileById(ss.getId());
  f.moveTo(DriveApp.getFolderById(props_().getProperty('notesId')));
  if (tags.length) { var known = {}; readTable_('Tags').forEach(function (t) { known[t.name] = 1; }); tags.forEach(function (t) { if (!known[t]) ss_().getSheetByName('Tags').appendRow([t, '']); }); }
  var now = new Date(), id = Utilities.getUuid(), url = ss.getUrl();
  ss_().getSheetByName('Notes').appendRow(noteToRow_({ id: id, title: title, notebook: 'Inbox', tags: tags.join(TAG_SEP), created: now, updated: now, docId: ss.getId(),
    starred: false, source: 'sheet', sourceUrl: url, author: '', attachments: 0 }));
  return { id: id, title: title, notebook: 'Inbox', tags: tags, created: now.toISOString(), updated: now.toISOString(), docId: ss.getId(), starred: false, att: 0, sourceUrl: url, link: false, sheet: true };
}
/** The filled part of each tab (as shown in Sheets: numbers formatted, formulas worked out). */
function sheetGrids_(ssId) {
  var ss = SpreadsheetApp.openById(ssId), out = [];
  ss.getSheets().slice(0, 6).forEach(function (sh) {
    var r = sh.getLastRow(), c = sh.getLastColumn(), v = [];
    if (r && c) v = sh.getRange(1, 1, Math.min(r, 300), Math.min(c, 30)).getDisplayValues();
    out.push({ name: sh.getName(), rows: v, more: r > 300 || c > 30 });
  });
  return out;
}
function sheetHtml_(ssId) {
  var e = function (x) { return String(x).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
  var gs; try { gs = sheetGrids_(ssId); } catch (err) { return '<p style="font:14px sans-serif">Could not open this spreadsheet.</p>'; }
  var any = gs.some(function (g) { return g.rows.length; });
  var css = '<style>body{font:14px/1.4 sans-serif;color:#222}table{border-collapse:collapse;margin:4px 0 18px}td{border:1px solid #ccc;padding:4px 8px;min-width:40px;white-space:nowrap}' +
    'td.n{text-align:right;font-variant-numeric:tabular-nums}th{background:#f1f3f4;color:#666;font-weight:normal;font-size:11px;padding:2px 6px;border:1px solid #ccc}h3{font-size:13px;color:#666;margin:10px 0 4px}</style>';
  if (!any) return '<html><head>' + css + '</head><body><p style="color:#888">Empty spreadsheet. Press <b>✏️ Edit here</b> (or <b>Open in Google Sheets</b>) to start.</p></body></html>';
  var letters = function (k) { var s = ''; k++; while (k) { var m = (k - 1) % 26; s = String.fromCharCode(65 + m) + s; k = Math.floor((k - 1) / 26); } return s; };
  var html = gs.map(function (g) {
    if (!g.rows.length) return '';
    var w = g.rows[0].length;
    return (gs.length > 1 ? '<h3>' + e(g.name) + '</h3>' : '') + '<table><tr><th></th>' + g.rows[0].map(function (x, k) { return '<th>' + letters(k) + '</th>'; }).join('') + '</tr>' +
      g.rows.map(function (row, i) { return '<tr><th>' + (i + 1) + '</th>' + row.map(function (x) { return '<td' + (/^[-+$(]?[\d,.]+%?\)?$/.test(String(x).trim()) && String(x).trim() ? ' class="n"' : '') + '>' + e(x) + '</td>'; }).join('') + '</tr>'; }).join('') +
      '</table>' + (g.more ? '<p style="color:#888;font-size:12px">Only the first 300 rows and 30 columns show here; open the spreadsheet to see it all.</p>' : '');
  }).join('');
  return '<html><head>' + css + '</head><body>' + html + '</body></html>';
}
/** The spreadsheet as Markdown tables (for Export for AI). */
function sheetMarkdown_(ssId) {
  return sheetGrids_(ssId).filter(function (g) { return g.rows.length; }).map(function (g) {
    var c = function (x) { return String(x).replace(/\|/g, '\\|').replace(/\n/g, ' '); };
    var w = g.rows[0].length, head = g.rows[0], rest = g.rows.slice(1);
    return '### ' + g.name + '\n\n| ' + head.map(c).join(' | ') + ' |\n|' + head.map(function () { return ' --- '; }).join('|') + '|\n' +
      rest.map(function (r) { return '| ' + r.map(c).join(' | ') + ' |'; }).join('\n');
  }).join('\n\n') || '(Empty spreadsheet)';
}
/** Put a Google Sheet back as a spreadsheet note (e.g. one deleted by mistake): takes it out of Drive's trash, files it with
 *  the notes and adds it to the Inbox. Returns the note, or the existing one if it is already a note. */
function api_adoptSheet(fileId) {
  var had = readTable_('Notes', true).filter(function (n) { return n.docId === fileId; })[0];
  if (had) return { id: had.id, title: had.title, already: true };
  var f = DriveApp.getFileById(fileId);
  if (f.getMimeType() !== MimeType.GOOGLE_SHEETS) throw new Error('Not a Google Sheet');
  if (f.isTrashed()) f.setTrashed(false);
  f.moveTo(DriveApp.getFolderById(props_().getProperty('notesId')));
  var id = Utilities.getUuid(), made = f.getDateCreated(), now = new Date();
  ss_().getSheetByName('Notes').appendRow(noteToRow_({ id: id, title: f.getName(), notebook: 'Inbox', tags: '', created: made, updated: now, docId: fileId,
    starred: false, source: 'sheet', sourceUrl: f.getUrl(), author: '', attachments: 0 }));
  return { id: id, title: f.getName(), created: made.toISOString() };
}

/* ---- Quick edit (phones): the note's text, edited inside ArNotes. Pictures, tables and anything that isn't plain text
 * stay exactly as they are; the text between them is shown as editable sections. Only sections that changed are rewritten. */
function qeSegments_(body) {
  var segs = [], cur = null, n = body.getNumChildren(), T = DocumentApp.ElementType;
  for (var i = 0; i < n; i++) {
    var el = body.getChild(i), t = el.getType();
    if (i === 0 && t === T.PARAGRAPH && /^Notebook:/.test(el.asParagraph().getText())) continue;   // the ArNotes header line
    var textOnly = (t === T.PARAGRAPH || t === T.LIST_ITEM) && qeTextOnly_(el);
    if (textOnly) { if (!cur) { cur = { type: 'text', from: i, to: i, items: [] }; segs.push(cur); } cur.to = i; cur.items.push(qeItem_(el)); }
    else { cur = null; segs.push({ type: 'fixed', at: i, label: qeLabel_(el) }); }
  }
  return segs;
}
function qeTextOnly_(el) {
  var T = DocumentApp.ElementType, k = el.getNumChildren();
  if (el.getType() === T.PARAGRAPH && el.asParagraph().getPositionedImages().length) return false;
  for (var j = 0; j < k; j++) if (el.getChild(j).getType() !== T.TEXT) return false;
  return true;
}
function qeLabel_(el) {
  var T = DocumentApp.ElementType, t = el.getType();
  if (t === T.TABLE) return 'Table';
  if (t === T.PARAGRAPH || t === T.LIST_ITEM) {
    for (var j = 0; j < el.getNumChildren(); j++) if (el.getChild(j).getType() === T.INLINE_IMAGE) return 'Picture';
    if (t === T.PARAGRAPH && el.asParagraph().getPositionedImages().length) return 'Picture';
  }
  if (t === T.HORIZONTAL_RULE) return 'Line';
  return 'Other content';
}
/** One paragraph or list item as {t, runs:[{x, b, i, u, a}]}: t = p | h1 | h2 | h3 | ul | ol. */
function qeItem_(el) {
  var T = DocumentApp.ElementType, H = DocumentApp.ParagraphHeading, t = 'p';
  if (el.getType() === T.LIST_ITEM) { var g = el.asListItem().getGlyphType(); t = (g === DocumentApp.GlyphType.NUMBER || g === DocumentApp.GlyphType.LATIN_LOWER || g === DocumentApp.GlyphType.LATIN_UPPER || g === DocumentApp.GlyphType.ROMAN_LOWER || g === DocumentApp.GlyphType.ROMAN_UPPER) ? 'ol' : 'ul'; }
  else { var h = el.asParagraph().getHeading(); if (h === H.TITLE || h === H.HEADING1) t = 'h1'; else if (h === H.SUBTITLE || h === H.HEADING2) t = 'h2'; else if (h === H.HEADING3 || h === H.HEADING4 || h === H.HEADING5 || h === H.HEADING6) t = 'h3'; }
  var runs = [];
  if (el.getNumChildren()) {
    var tx = el.editAsText(), s = tx.getText(), idx = tx.getTextAttributeIndices();
    for (var k = 0; k < idx.length; k++) {
      var a = idx[k], z = k + 1 < idx.length ? idx[k + 1] : s.length; if (z <= a) continue;
      runs.push({ x: s.slice(a, z), b: !!tx.isBold(a), i: !!tx.isItalic(a), u: !!tx.isUnderline(a), a: tx.getLinkUrl(a) || '' });
    }
  }
  return { t: t, runs: runs };
}
function qeVer_(docId) { return String(DriveApp.getFileById(docId).getLastUpdated().getTime()); }
/** The note's sections for the quick editor. */
function api_quickEditLoad(id) {
  var n = readTable_('Notes').filter(function (x) { return x.id === id; })[0]; if (!n) throw new Error('Note not found');
  if (n.source === 'link' || n.source === 'sheet' || n.source === 'shared') throw new Error('This note is edited in its own app');
  var doc = DocumentApp.openById(n.docId), segs = qeSegments_(doc.getBody());
  if (!segs.some(function (s) { return s.type === 'text'; })) segs.push({ type: 'text', from: -1, to: -1, items: [] });   // only pictures: room to type under them
  return { ver: qeVer_(n.docId), segs: segs.map(function (s) { return s.type === 'text' ? { type: 'text', items: s.items } : { type: 'fixed', label: s.label }; }) };
}
/** Save: changed = {segmentIndex: items}. Refused if the note was changed somewhere else since it was loaded. */
function api_quickEditSave(id, ver, changed) {
  var n = readTable_('Notes').filter(function (x) { return x.id === id; })[0]; if (!n) throw new Error('Note not found');
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    if (qeVer_(n.docId) !== String(ver)) throw new Error('This note was changed somewhere else since you opened it. Close the editor and open it again.');
    var doc = DocumentApp.openById(n.docId), body = doc.getBody(), segs = qeSegments_(body);
    if (!segs.some(function (s) { return s.type === 'text'; })) segs.push({ type: 'text', from: -1, to: -1, items: [] });
    var keys = Object.keys(changed || {}).map(Number).sort(function (a, b) { return b - a; });   // bottom up, so earlier positions hold
    keys.forEach(function (k) {
      var seg = segs[k]; if (!seg || seg.type !== 'text') throw new Error('The note\'s layout changed. Close the editor and open it again.');
      var items = (changed[k] || []).length ? changed[k] : [{ t: 'p', runs: [] }], at = seg.from < 0 ? body.getNumChildren() : seg.from;   // a cleared section keeps one empty line (a doc can't lose its last paragraph)
      if (seg.from >= 0 && seg.to === body.getNumChildren() - 1) body.appendParagraph('');   // a doc can't lose its last paragraph: keep an empty one at the end
      items.forEach(function (it, j) { qeInsert_(body, at + j, it); });
      if (seg.from >= 0) for (var r = seg.to; r >= seg.from; r--) body.getChild(r + items.length).removeFromParent();
    });
    if (!body.getNumChildren()) body.appendParagraph('');
    doc.saveAndClose();
    api_updateNote(id, {});   // touch: new updated time, header line kept
    return { ok: true, ver: qeVer_(n.docId) };
  } finally { lock.releaseLock(); }
}
function qeInsert_(body, at, it) {
  var text = (it.runs || []).map(function (r) { return String(r.x || ''); }).join('').replace(/\n/g, ' '), el;
  if (it.t === 'ul' || it.t === 'ol') { el = body.insertListItem(at, text); el.setGlyphType(it.t === 'ol' ? DocumentApp.GlyphType.NUMBER : DocumentApp.GlyphType.BULLET); }
  else { el = body.insertParagraph(at, text); el.setHeading(it.t === 'h1' ? DocumentApp.ParagraphHeading.HEADING1 : it.t === 'h2' ? DocumentApp.ParagraphHeading.HEADING2 : it.t === 'h3' ? DocumentApp.ParagraphHeading.HEADING3 : DocumentApp.ParagraphHeading.NORMAL); }
  if (!text) return el;
  var tx = el.editAsText(), pos = 0;
  tx.setBold(false).setItalic(false).setUnderline(false).setLinkUrl(null);
  (it.runs || []).forEach(function (r) {
    var len = String(r.x || '').replace(/\n/g, ' ').length; if (!len) return; var z = pos + len - 1;
    if (r.b) tx.setBold(pos, z, true); if (r.i) tx.setItalic(pos, z, true); if (r.u) tx.setUnderline(pos, z, true);
    if (r.a && /^(https?:|mailto:|tel:)/i.test(r.a)) tx.setLinkUrl(pos, z, r.a);
    pos += len;
  });
  return el;
}

/** A short invite to send by text message: their personal setup link (the same one the invite email carries). */
function api_inviteText(email) {
  email = String(email || '').toLowerCase(); var t = userRows_(), u = t.rows.filter(function (x) { return x.email === email; })[0];
  if (!u) throw new Error('Not on the list');
  var tok = u.invite; if (!tok) { tok = inviteToken_(); t.sh.getRange(u.row, 12, 1, 2).setValues([[tok, today_()]]); }
  var first = String(u.name || '').split(/\s+/)[0], me = String(Session.getEffectiveUser().getEmail() || ''), from = me.split('@')[0].split('.')[0];
  from = from ? from.charAt(0).toUpperCase() + from.slice(1) : '';
  var link = APP_URL + '#invite=' + tok;
  var text = 'Hi' + (first ? ' ' + first : '') + ', you\'re invited to ArNotes, the notes-and-photos app I built. Everything stays in your own Google Drive. ' +
    'Set it up here (about 10 minutes, best on a computer, with a Google account): ' + link + (from ? ' - ' + from : '');
  return { text: text, link: link, name: u.name || '' };
}

/* ---- Places: a map link (Google Maps, Apple Maps, Waze, MapQuest) becomes a place note: 📍 name and address,
 * a small map, "Open in Maps", tagged Where. ---- */
var MAP_HOST_RE_ = /^https?:\/\/((www\.)?google\.[a-z.]+\/maps|maps\.google\.[a-z.]+|maps\.app\.goo\.gl|goo\.gl\/maps|maps\.apple\.com|(www\.)?waze\.com\/(ul|live-map)|(www\.)?mapquest\.com|mqs\.link)/i;
function isMapUrl_(url) { return MAP_HOST_RE_.test(String(url || '')); }
/** Follow short links (maps.app.goo.gl etc.) to the full map address, which carries the place and its coordinates. */
function resolveMapUrl_(url) {
  var u = url;
  for (var i = 0; i < 6; i++) {
    var r; try { r = UrlFetchApp.fetch(u, { followRedirects: false, muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0 (compatible; ArNotes place)' } }); } catch (e) { break; }
    var c = r.getResponseCode(); if (c < 300 || c >= 400) break;
    var h = r.getHeaders(), loc = h.Location || h.location; if (!loc) break;
    u = /^https?:/i.test(loc) ? loc : u.replace(/^(https?:\/\/[^\/]+).*$/, '$1') + loc;
  }
  return u;
}
/** {name, address, lat, lng} from a map link and the text that was shared with it. */
function placeInfo_(url, text) {
  var full = resolveMapUrl_(url), p = { name: '', address: '', lat: null, lng: null, url: url, full: full }, m, d = function (x) { try { return decodeURIComponent(String(x).replace(/\+/g, ' ')); } catch (e) { return String(x); } };
  if ((m = full.match(/!3d(-?\d+\.\d+)!4d(-?\d+\.\d+)/))) { p.lat = +m[1]; p.lng = +m[2]; }
  else if ((m = full.match(/[?&](?:q|query|ll|daddr|center|to)=(?:ll\.)?(-?\d+\.\d+)(?:,|%2C)\s*(-?\d+\.\d+)/i))) { p.lat = +m[1]; p.lng = +m[2]; }
  else if ((m = full.match(/@(-?\d+\.\d+),(-?\d+\.\d+)/))) { p.lat = +m[1]; p.lng = +m[2]; }
  if ((m = full.match(/\/maps\/place\/([^\/@?]+)/))) {
    var s = d(m[1]); if (!/^-?\d+(\.\d+)?,\s*-?\d+/.test(s) && !/°/.test(s)) { var k = s.indexOf(','); p.name = k > 0 ? s.slice(0, k).trim() : s.trim(); p.address = k > 0 ? s.slice(k + 1).trim() : ''; }
  }
  if (!p.name && (m = full.match(/[?&]q=([^&]+)/)) && !/^-?\d+\.\d+,/.test(d(m[1]))) p.name = d(m[1]).trim();
  if (!p.address && (m = full.match(/[?&]address=([^&]+)/))) p.address = d(m[1]).trim();
  // the lines shared with the link (Google Maps shares "Name\nAddress\nlink")
  var lines = String(text || '').replace(/https?:\/\/\S+/g, '').split('\n').map(function (l) { return l.trim(); }).filter(String);
  if (lines.length) { if (!p.name) p.name = lines[0]; if (!p.address && lines.length > 1) p.address = lines.slice(1).join(', '); }
  if (!p.name || p.lat == null) { try { var info = linkInfo_(full); if (info) { if (!p.name) p.name = String(info.title || '').replace(/\s*[-·|]\s*(Google Maps|MapQuest|Waze|Apple Maps)\s*$/i, ''); if (!p.address && info.desc) p.address = info.desc.slice(0, 160); } } catch (e) {} }
  if (!p.name && p.lat != null) p.name = 'Dropped pin';
  if (!p.name) p.name = 'Place';
  return p;
}
/** A small map: the OpenStreetMap tile around the place (no account or key needed). */
function placeTile_(lat, lng) {
  var z = 16, n = Math.pow(2, z), x = Math.floor((lng + 180) / 360 * n), r = lat * Math.PI / 180;
  var y = Math.floor((1 - Math.log(Math.tan(r) + 1 / Math.cos(r)) / Math.PI) / 2 * n);
  var res = UrlFetchApp.fetch('https://tile.openstreetmap.org/' + z + '/' + x + '/' + y + '.png', { muteHttpExceptions: true, headers: { 'User-Agent': 'ArNotes place notes (personal notes app)' } });
  return res.getResponseCode() === 200 ? res.getBlob().setName('map.png') : null;
}
/** Put the place card at the top of a note (under its Notebook line). Returns {title}. */
function addPlaceCard_(docId, url, text) {
  var p = placeInfo_(url, text), doc = DocumentApp.openById(docId), b = doc.getBody(), at = 1;
  var first = b.getChild(0); if (!(first.getType() === DocumentApp.ElementType.PARAGRAPH && /^Notebook:/.test(first.asParagraph().getText()))) at = 0;
  var open = p.lat != null ? 'https://www.google.com/maps/search/?api=1&query=' + p.lat + ',' + p.lng : p.full || url;
  var h = b.insertParagraph(at++, '📍 ' + p.name); h.setHeading(DocumentApp.ParagraphHeading.HEADING2); h.editAsText().setLinkUrl(null);
  if (p.address) b.insertParagraph(at++, p.address).setHeading(DocumentApp.ParagraphHeading.NORMAL).editAsText().setBold(false).setLinkUrl(null);
  var o = b.insertParagraph(at++, 'Open in Maps'); o.setHeading(DocumentApp.ParagraphHeading.NORMAL); o.editAsText().setBold(true).setLinkUrl(open);
  if (p.lat != null) {
    b.insertParagraph(at++, p.lat.toFixed(6) + ', ' + p.lng.toFixed(6)).setHeading(DocumentApp.ParagraphHeading.NORMAL).editAsText().setBold(false).setFontSize(10).setForegroundColor('#666666').setLinkUrl(null);
    try { var t = placeTile_(p.lat, p.lng); if (t) { inlineImg_(b.insertParagraph(at++, ''), t, 256, 256); var c = b.insertParagraph(at++, 'Map © OpenStreetMap contributors'); c.editAsText().setFontSize(8).setForegroundColor('#888888').setBold(false).setLinkUrl(null); } } catch (e) {}
  }
  b.insertParagraph(at, '').editAsText().setBold(false).setFontSize(11).setForegroundColor('#000000').setLinkUrl(null);
  doc.saveAndClose();
  return { title: '📍 ' + p.name, place: p };
}

/* ---- Text pasted or shared from an AI chat: Markdown (**bold**, # headings, - lists, tables, ```code```) becomes real formatting ---- */
function looksMarkdown_(t) {
  t = String(t || ''); var n = 0;
  if (/^#{1,6}\s+\S/m.test(t)) n += 2;
  if (/^\s*\|.+\|\s*$\n^\s*\|?\s*:?-{3,}/m.test(t)) n += 2;
  if (/^```/m.test(t)) n += 2;
  if (/\*\*[^*\n]+\*\*/.test(t)) n++;
  if (/^\s*[-*+]\s+\S/m.test(t)) n++;
  if (/^\s*\d+[.)]\s+\S/m.test(t)) n++;
  if (/\[[^\]]+\]\(https?:\/\/[^)]+\)/.test(t)) n++;
  return n >= 2;
}
function mdToHtml_(md) {
  var e = function (s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
  var inl = function (s) {
    var codes = []; s = e(s).replace(/`([^`]+)`/g, function (m, c) { codes.push(c); return '\u0000' + (codes.length - 1) + '\u0000'; });
    s = s.replace(/\[([^\]]+)\]\((https?:\/\/[^)\s]+)\)/g, '<a href="$2">$1</a>')
      .replace(/\*\*([^*]+)\*\*/g, '<b>$1</b>').replace(/__([^_]+)__/g, '<b>$1</b>')
      .replace(/(^|[^*\w])\*([^*\n]+)\*(?!\w)/g, '$1<i>$2</i>').replace(/(^|[^_\w])_([^_\n]+)_(?!\w)/g, '$1<i>$2</i>')
      .replace(/~~([^~]+)~~/g, '<s>$1</s>');
    return s.replace(/\u0000(\d+)\u0000/g, function (m, k) { return '<span style="font-family:Courier New">' + codes[+k] + '</span>'; });
  };
  var lines = String(md).replace(/\r/g, '').split('\n'), out = [], i = 0;
  var cells = function (l) { return l.trim().replace(/^\|/, '').replace(/\|$/, '').split('|').map(function (c) { return c.trim(); }); };
  while (i < lines.length) {
    var l = lines[i], m;
    if (/^```/.test(l)) { var code = []; i++; while (i < lines.length && !/^```/.test(lines[i])) code.push(lines[i++]); i++;
      out.push('<p style="font-family:Courier New;font-size:10pt">' + code.map(e).join('<br>') + '</p>'); continue; }
    if ((m = l.match(/^(#{1,6})\s+(.*)$/))) { var lv = Math.min(m[1].length, 3); out.push('<h' + lv + '>' + inl(m[2].replace(/\s*#+\s*$/, '')) + '</h' + lv + '>'); i++; continue; }
    if (/^\s*([-*_])(\s*\1){2,}\s*$/.test(l)) { out.push('<hr>'); i++; continue; }
    if (/^\s*\|.*\|\s*$/.test(l) && i + 1 < lines.length && /^\s*\|?\s*:?-{3,}/.test(lines[i + 1])) {
      var head = cells(l), rows = []; i += 2; while (i < lines.length && /^\s*\|.*\|\s*$/.test(lines[i])) rows.push(cells(lines[i++]));
      out.push('<table border="1" style="border-collapse:collapse"><tr>' + head.map(function (c) { return '<td><b>' + inl(c) + '</b></td>'; }).join('') + '</tr>' +
        rows.map(function (r) { return '<tr>' + r.map(function (c) { return '<td>' + inl(c) + '</td>'; }).join('') + '</tr>'; }).join('') + '</table>'); continue; }
    if (/^\s*([-*+]|\d+[.)])\s+/.test(l)) {
      var ordered = /^\s*\d+[.)]\s+/.test(l), items = [];
      while (i < lines.length && /^\s*([-*+]|\d+[.)])\s+/.test(lines[i])) { var it = lines[i].replace(/^\s*([-*+]|\d+[.)])\s+/, ''); items.push((/^\s{2,}/.test(lines[i]) ? '&nbsp;&nbsp;&nbsp;' : '') + inl(it.replace(/^\[( |x)\]\s+/i, function (m0, x) { return x.trim() ? '☑ ' : '☐ '; }))); i++; }
      out.push('<' + (ordered ? 'ol' : 'ul') + '>' + items.map(function (x) { return '<li>' + x + '</li>'; }).join('') + '</' + (ordered ? 'ol' : 'ul') + '>'); continue; }
    if (/^\s*>\s?/.test(l)) { var q = []; while (i < lines.length && /^\s*>\s?/.test(lines[i])) q.push(lines[i++].replace(/^\s*>\s?/, ''));
      out.push('<p style="margin-left:24pt;color:#555"><i>' + q.map(inl).join('<br>') + '</i></p>'); continue; }
    if (!l.trim()) { i++; continue; }
    var para = [l]; i++; while (i < lines.length && lines[i].trim() && !/^(#{1,6}\s|```|\s*([-*+]|\d+[.)])\s+|\s*>|\s*\|.*\|\s*$)/.test(lines[i])) para.push(lines[i++]);
    out.push('<p>' + para.map(inl).join('<br>') + '</p>');
  }
  return out.join('\n');
}

/* ======================= ArNotes Friends: sharing notes between ArNotes users =======================
 * Sharing a note shares its Google Doc (and its attachments) from your Drive with a friend's Google account:
 * Viewer by default (can't download, print or copy), or Editor (can't re-share). Google's own "shared with you"
 * email is not sent; the friend's ArNotes finds shared notes in their Drive by a marker on the file and lists them
 * under Shared with me, tagged ArNotes Friends › <your name>. Whole tags can be shared too: notes tagged later are
 * shared within 15 minutes, and a note that loses the tag is unshared.
 * Sheets (hidden): Friends [email, name, tag, added] · Sharing [kind note|tag, target, email, role, added] ·
 * Shared out [noteId, fileId, email, role, via, at] (via = 'note' or 'tag:<name>'). */
var FRIENDS_ROOT_ = 'ArNotes Friends';
function shareSheet_(name, head) {
  var ss = ss_(), sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold'); sh.setFrozenRows(1); try { sh.hideSheet(); } catch (e) {} }
  return sh;
}
function friendsSh_() { return shareSheet_('Friends', ['email', 'name', 'tag', 'added']); }
function sharingSh_() { return shareSheet_('Sharing', ['kind', 'target', 'email', 'role', 'added']); }
function sharedOutSh_() { return shareSheet_('Shared out', ['noteId', 'fileId', 'email', 'role', 'via', 'at']); }
function rowsOf_(sh) { var v = sh.getDataRange().getValues(), h = v.shift(); return v.map(function (r, i) { var o = { _row: i + 2 }; h.forEach(function (k, j) { o[k] = r[j]; }); return o; }); }
function myEmail_() { return String(Session.getEffectiveUser().getEmail() || '').toLowerCase(); }
function validEmail_(e) { e = String(e || '').trim().toLowerCase(); if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e)) throw new Error('That isn\'t an email address: ' + e); return e; }
/** The friend's tag (ArNotes Friends › Name), made if needed. */
function friendTag_(name) {
  name = String(name || '').replace(/\s+/g, ' ').trim().slice(0, 60) || 'Friend';
  var sh = ss_().getSheetByName('Tags'), have = {}; readTable_('Tags').forEach(function (t) { have[String(t.name).toLowerCase()] = String(t.parent || ''); });
  if (!have.hasOwnProperty(FRIENDS_ROOT_.toLowerCase())) { sh.appendRow([FRIENDS_ROOT_, '']); have[FRIENDS_ROOT_.toLowerCase()] = ''; }
  var tag = name;
  if (have.hasOwnProperty(tag.toLowerCase()) && have[tag.toLowerCase()] !== FRIENDS_ROOT_) tag = name + ' (friend)';
  if (!have.hasOwnProperty(tag.toLowerCase())) sh.appendRow([tag, FRIENDS_ROOT_]);
  return tag;
}
function friendByEmail_(email) { return rowsOf_(friendsSh_()).filter(function (f) { return String(f.email).toLowerCase() === email; })[0] || null; }
function addFriend_(email, name) {
  email = validEmail_(email); if (email === myEmail_()) throw new Error('That\'s your own account');
  var f = friendByEmail_(email); if (f) return f;
  name = String(name || '').trim() || email.split('@')[0].replace(/[._]+/g, ' ').replace(/\b\w/g, function (c) { return c.toUpperCase(); });
  var tag = friendTag_(name);
  friendsSh_().appendRow([email, name, tag, new Date()]);
  return { email: email, name: name, tag: tag };
}
function api_friends() {
  var out = rowsOf_(sharedOutSh_()), rules = rowsOf_(sharingSh_());
  return rowsOf_(friendsSh_()).map(function (f) {
    var e = String(f.email).toLowerCase(), notes = {};
    out.forEach(function (o) { if (String(o.email).toLowerCase() === e) notes[o.noteId] = 1; });
    return { email: e, name: f.name, tag: f.tag, notes: Object.keys(notes).length,
      tags: rules.filter(function (r) { return r.kind === 'tag' && String(r.email).toLowerCase() === e; }).map(function (r) { return { tag: r.target, role: r.role }; }) };
  });
}
function api_friendAdd(email, name) { addFriend_(email, name); return api_friends(); }
/** Stop sharing everything with a friend and take them off the list (their tag and the notes they shared with you stay). */
function api_friendRemove(email) {
  email = validEmail_(email);
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var rs = sharingSh_(), rules = rowsOf_(rs).filter(function (r) { return String(r.email).toLowerCase() === email; });
    rules.map(function (r) { return r._row; }).sort(function (a, b) { return b - a; }).forEach(function (r) { rs.deleteRow(r); });
    var os = sharedOutSh_(), outs = rowsOf_(os).filter(function (o) { return String(o.email).toLowerCase() === email; }), done = {};
    outs.forEach(function (o) { if (!done[o.fileId]) { done[o.fileId] = 1; try { unshareFile_(o.fileId, email); } catch (e) {} } });
    outs.map(function (o) { return o._row; }).sort(function (a, b) { return b - a; }).forEach(function (r) { os.deleteRow(r); });
    var f = friendByEmail_(email); if (f) friendsSh_().deleteRow(f._row);
  } finally { lock.releaseLock(); }
  return api_friends();
}
/* ---- Drive permissions ---- */
function driveCall_(method, path, body) {
  var o = { method: method, headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true };
  if (body) { o.contentType = 'application/json'; o.payload = JSON.stringify(body); }
  var r = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/' + path, o), c = r.getResponseCode();
  if (c >= 300) { var m = ''; try { m = JSON.parse(r.getContentText()).error.message; } catch (e) {} throw new Error('Drive ' + c + (m ? ': ' + m : '')); }
  return c === 204 ? {} : JSON.parse(r.getContentText() || '{}');
}
function filePerm_(fileId, email) {
  var l = driveCall_('get', 'files/' + fileId + '/permissions?supportsAllDrives=true&fields=permissions(id,emailAddress,role)');
  return (l.permissions || []).filter(function (p) { return String(p.emailAddress || '').toLowerCase() === email; })[0] || null;
}
/** Give a friend view or edit access to one file. mark = put the ArNotes marker and limits on it (the note's own Doc, or a photo). */
function shareFile_(fileId, email, role, mark) {
  var r = role === 'writer' ? 'writer' : 'reader', p = filePerm_(fileId, email);
  if (!p) driveCall_('post', 'files/' + fileId + '/permissions?sendNotificationEmail=false&supportsAllDrives=true', { type: 'user', role: r, emailAddress: email });
  else if (p.role !== r && p.role !== 'owner') driveCall_('patch', 'files/' + fileId + '/permissions/' + p.id + '?supportsAllDrives=true', { role: r });
  if (mark) { try { driveCall_('patch', 'files/' + fileId + '?supportsAllDrives=true', { properties: { arnotesShare: mark, arnotesFrom: myEmail_() }, copyRequiresWriterPermission: true, writersCanShare: false }); } catch (e) { Logger.log('Mark ' + fileId + ': ' + e); } }
}
function unshareFile_(fileId, email) {
  var p = filePerm_(fileId, email);
  if (p && p.role !== 'owner') driveCall_('delete', 'files/' + fileId + '/permissions/' + p.id + '?supportsAllDrives=true');
}
/** A note's files: its Doc plus its attachments. */
function noteFiles_(noteId, docId) {
  var files = [docId];
  try { var att = ss_().getSheetByName('Attachments').getDataRange().getValues(); for (var i = 1; i < att.length; i++) if (att[i][0] === noteId && att[i][1] && files.indexOf(att[i][1]) < 0) files.push(att[i][1]); } catch (e) {}
  return files;
}
/** Share one note (or photo) with a friend, recording why (via). Returns '' or an error message. */
function grantItem_(item, email, role, via, out) {
  var files = item.photo ? [item.docId] : noteFiles_(item.id, item.docId), err = '';
  files.forEach(function (fid, k) {
    try { shareFile_(fid, email, role, k === 0 ? (item.photo ? 'photo' : 'note') : ''); }
    catch (e) { if (k === 0) err = String(e.message || e); return; }
    var had = out.filter(function (o) { return o.noteId === item.id && o.fileId === fid && String(o.email).toLowerCase() === email && o.via === via; })[0];
    if (had) { if (had.role !== role) sharedOutSh_().getRange(had._row, 4).setValue(role); }
    else { sharedOutSh_().appendRow([item.id, fid, email, role, via, new Date()]); out.push({ noteId: item.id, fileId: fid, email: email, role: role, via: via, _row: sharedOutSh_().getLastRow() }); }
  });
  return err;
}
/** Take back one way an item was shared; the file is unshared only if no other way still shares it. */
function revokeItem_(itemId, email, via) {
  var os = sharedOutSh_(), out = rowsOf_(os), mine = out.filter(function (o) { return o.noteId === itemId && String(o.email).toLowerCase() === email && o.via === via; });
  mine.forEach(function (o) {
    var still = out.some(function (x) { return x !== o && x.fileId === o.fileId && String(x.email).toLowerCase() === email && mine.indexOf(x) < 0; });
    if (!still) { try { unshareFile_(o.fileId, email); } catch (e) { Logger.log('Unshare ' + o.fileId + ': ' + e); } }
  });
  mine.map(function (o) { return o._row; }).sort(function (a, b) { return b - a; }).forEach(function (r) { os.deleteRow(r); });
  return mine.length;
}
function api_shareNotes(ids, emails, role) {
  role = role === 'writer' ? 'writer' : 'reader';
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var notes = {}; readTable_('Notes').forEach(function (n) { notes[n.id] = n; });
    var rs = sharingSh_(), rules = rowsOf_(rs), out = rowsOf_(sharedOutSh_()), failed = [], done = 0;
    (emails || []).forEach(function (em) {
      var f = addFriend_(em), email = f.email || validEmail_(em);
      (ids || []).forEach(function (id) {
        var n = notes[id]; if (!n) return;
        if (n.source === 'shared') { failed.push(n.title + ' (it belongs to a friend)'); return; }
        var r = rules.filter(function (x) { return x.kind === 'note' && x.target === id && String(x.email).toLowerCase() === email; })[0];
        if (r) { if (r.role !== role) rs.getRange(r._row, 4).setValue(role); } else { rs.appendRow(['note', id, email, role, new Date()]); rules.push({ kind: 'note', target: id, email: email, role: role, _row: rs.getLastRow() }); }
        var e = grantItem_({ id: id, docId: n.docId }, email, role, 'note', out);
        if (e) failed.push(n.title + ': ' + e); else done++;
      });
    });
    return { shared: done, failed: failed, friends: api_friends() };
  } finally { lock.releaseLock(); }
}
function api_unshareNotes(ids, email) {
  email = validEmail_(email);
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var rs = sharingSh_(), want = {}; (ids || []).forEach(function (id) { want[id] = 1; });
    rowsOf_(rs).filter(function (r) { return r.kind === 'note' && want[r.target] && String(r.email).toLowerCase() === email; })
      .map(function (r) { return r._row; }).sort(function (a, b) { return b - a; }).forEach(function (r) { rs.deleteRow(r); });
    (ids || []).forEach(function (id) { revokeItem_(id, email, 'note'); });
  } finally { lock.releaseLock(); }
  return api_friends();
}
/** Who a note is shared with, and how. */
function api_noteShares(id) {
  var by = {};
  rowsOf_(sharedOutSh_()).forEach(function (o) { if (o.noteId !== id) return; var e = String(o.email).toLowerCase(); by[e] = by[e] || { email: e, role: o.role, via: [] }; if (by[e].via.indexOf(o.via) < 0) by[e].via.push(o.via); if (o.role === 'writer') by[e].role = 'writer'; });
  var names = {}; rowsOf_(friendsSh_()).forEach(function (f) { names[String(f.email).toLowerCase()] = f.name; });
  return Object.keys(by).map(function (e) { by[e].name = names[e] || e; return by[e]; });
}
function api_shareTag(tag, emails, role) {
  role = role === 'writer' ? 'writer' : 'reader';
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    if (!readTable_('Tags').some(function (t) { return t.name === tag; })) throw new Error('No tag called ' + tag);
    var rs = sharingSh_(), rules = rowsOf_(rs);
    (emails || []).forEach(function (em) {
      var email = addFriend_(em).email || validEmail_(em);
      var r = rules.filter(function (x) { return x.kind === 'tag' && x.target === tag && String(x.email).toLowerCase() === email; })[0];
      if (r) { if (r.role !== role) rs.getRange(r._row, 4).setValue(role); } else rs.appendRow(['tag', tag, email, role, new Date()]);
    });
  } finally { lock.releaseLock(); }
  var res = shareSync_(tag, 240000);
  return { shared: res.added, failed: res.failed, more: res.more, friends: api_friends() };
}
function api_unshareTag(tag, email) {
  email = validEmail_(email);
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var rs = sharingSh_();
    rowsOf_(rs).filter(function (r) { return r.kind === 'tag' && r.target === tag && String(r.email).toLowerCase() === email; })
      .map(function (r) { return r._row; }).sort(function (a, b) { return b - a; }).forEach(function (r) { rs.deleteRow(r); });
    var ids = {}; rowsOf_(sharedOutSh_()).forEach(function (o) { if (o.via === 'tag:' + tag && String(o.email).toLowerCase() === email) ids[o.noteId] = 1; });
    Object.keys(ids).forEach(function (id) { revokeItem_(id, email, 'tag:' + tag); });
  } finally { lock.releaseLock(); }
  return api_friends();
}
/** The tag and every tag under it. */
function tagFamily_(tag) {
  var kids = {}; readTable_('Tags').forEach(function (t) { var p = String(t.parent || ''); (kids[p] = kids[p] || []).push(String(t.name)); });
  var out = {}, st = [tag]; while (st.length) { var x = st.pop(); if (out[x]) continue; out[x] = 1; (kids[x] || []).forEach(function (k) { st.push(k); }); }
  return out;
}
/** Bring tag shares up to date: share notes and photos that now carry the tag, unshare ones that lost it.
 *  Also drops shares of notes that were deleted. */
function shareSync_(onlyTag, budget, held) {   // held: the caller already holds the script lock
  var start = Date.now(), res = { added: 0, removed: 0, failed: [], more: false };
  var lock = held ? null : LockService.getScriptLock(); if (lock && !lock.tryLock(onlyTag ? 30000 : 2000)) return res;
  try {
    var rules = rowsOf_(sharingSh_()).filter(function (r) { return r.kind === 'tag' && (!onlyTag || r.target === onlyTag); });
    var notes = readTable_('Notes'), live = {}; notes.forEach(function (n) { live[n.id] = n; });
    var out = rowsOf_(sharedOutSh_());
    if (!onlyTag) {   // shares of notes that are gone (deleted or in the Trash)
      var photos0 = {}; try { photoTagRows_().forEach(function (p) { photos0[p.fileId] = 1; }); } catch (e) {}
      var gone = {}; out.forEach(function (o) { if (!live[o.noteId] && !photos0[o.noteId]) gone[o.noteId + '|' + String(o.email).toLowerCase() + '|' + o.via] = o; });
      Object.keys(gone).forEach(function (k) { if (Date.now() - start > budget) { res.more = true; return; } var o = gone[k]; res.removed += revokeItem_(o.noteId, String(o.email).toLowerCase(), o.via); });
      out = rowsOf_(sharedOutSh_());
    }
    var photos = null;
    rules.forEach(function (r) {
      var fam = tagFamily_(r.target), email = String(r.email).toLowerCase(), via = 'tag:' + r.target, want = {};
      notes.forEach(function (n) { if (n.source === 'shared') return; if (splitTags_(n.tags).some(function (t) { return fam[t]; })) want[n.id] = { id: n.id, docId: n.docId, title: n.title }; });
      if (!photos) { photos = []; try { photos = photoTagRows_(); } catch (e) {} }
      photos.forEach(function (p) { if (splitTags_(p.tags).some(function (t) { return fam[t]; })) want[p.fileId] = { id: p.fileId, docId: p.fileId, photo: true, title: p.name }; });
      var have = {}; out.forEach(function (o) { if (o.via === via && String(o.email).toLowerCase() === email) have[o.noteId] = o.role; });
      Object.keys(want).forEach(function (id) {
        if (have[id] === r.role) return;
        if (Date.now() - start > budget) { res.more = true; return; }
        var e = grantItem_(want[id], email, r.role, via, out); if (e) res.failed.push(want[id].title + ': ' + e); else res.added++;
      });
      Object.keys(have).forEach(function (id) { if (!want[id] && Date.now() - start < budget) res.removed += revokeItem_(id, email, via); });
    });
  } finally { if (lock) lock.releaseLock(); }
  return res;
}
/** Photos sheet rows that have tags, as {fileId, name, tags}. (Not photoRows_: that name is the gallery's full row reader.) */
function photoTagRows_() {
  var sh = ss_().getSheetByName('Photos'); if (!sh) return [];
  var v = sh.getDataRange().getValues(), h = v.shift(), fi = h.indexOf('fileId'), ni = h.indexOf('name'), ti = h.indexOf('tags');
  return v.filter(function (r) { return r[fi] && r[ti]; }).map(function (r) { return { fileId: String(r[fi]), name: String(r[ni]), tags: r[ti] }; });
}
/* ---- The other side: notes friends shared with you ---- */
/** Find files friends' ArNotes shared with this account and list them (tagged with the friend's name); drop ones no longer shared. */
function incomingShares_(held) {   // held: the caller already holds the script lock
  var me = myEmail_(), files = [], tok = '', ok = true;
  do {
    var q = encodeURIComponent("sharedWithMe and trashed=false and (properties has { key='arnotesShare' and value='note' } or properties has { key='arnotesShare' and value='photo' })");
    var r; try { r = driveCall_('get', 'files?q=' + q + '&pageSize=200&fields=nextPageToken,files(id,name,mimeType,webViewLink,owners(emailAddress,displayName),properties)' + (tok ? '&pageToken=' + tok : '')); }
    catch (e) { ok = false; Logger.log('Shared with me: ' + e); break; }
    files = files.concat(r.files || []); tok = r.nextPageToken || '';
  } while (tok);
  if (!ok) return 0;
  var lock = held ? null : LockService.getScriptLock(); if (lock && !lock.tryLock(10000)) return 0;
  try {
    var sh = ss_().getSheetByName('Notes'), notes = readTable_('Notes', true), have = {}, added = 0;
    notes.forEach(function (n) { if (n.source === 'shared') have[n.docId] = n; });
    var seen = {};
    files.forEach(function (f) {
      seen[f.id] = 1; if (have[f.id]) return;
      var o = (f.owners || [])[0] || {}, from = String((f.properties || {}).arnotesFrom || o.emailAddress || '').toLowerCase();
      if (!from || from === me) return;
      var fr = null; try { fr = addFriend_(from, o.displayName || ''); } catch (e) {}
      var now = new Date(), id = Utilities.getUuid(), tags = fr && fr.tag ? [fr.tag] : [];
      sh.appendRow(noteToRow_({ id: id, title: String(f.name || 'Shared note').replace(/\.[A-Za-z0-9]{2,4}$/, ''), notebook: 'Inbox', tags: tags.join(TAG_SEP), created: now, updated: now,
        docId: f.id, starred: false, source: 'shared', sourceUrl: f.webViewLink || '', author: from, attachments: 0 }));
      added++;
    });
    // no longer shared (or deleted by the owner): take it off this list
    var rows = []; notes.forEach(function (n, i) { if (n.source === 'shared' && !seen[n.docId]) rows.push(n._row); });
    rows.sort(function (a, b) { return b - a; }).forEach(function (r) { sh.deleteRow(r); });
    if (added || rows.length) props_().setProperty('sharedIn', JSON.stringify({ at: new Date().toISOString(), added: added, removed: rows.length }));
    return added + rows.length;
  } finally { if (lock) lock.releaseLock(); }
}
function api_sharedCheck() { return incomingShares_(); }
/** What the app shows for a friend's note: it opens Google's own viewer (the owner may not allow downloading). */
function sharedView_(n) {
  var meta = null; try { meta = driveCall_('get', 'files/' + n.docId + '?supportsAllDrives=true&fields=id,name,mimeType,webViewLink,capabilities(canEdit,canCopy),owners(displayName,emailAddress)'); } catch (e) {}
  if (!meta) return { html: '<p style="font:14px sans-serif">This note is no longer shared with you.</p>', atts: [], docId: n.docId, shared: { gone: true } };
  var o = (meta.owners || [])[0] || {};
  return { html: '', atts: [], docId: n.docId, shared: { mime: meta.mimeType, canEdit: !!(meta.capabilities || {}).canEdit, canCopy: !!(meta.capabilities || {}).canCopy,
    from: o.displayName || n.author, fromEmail: o.emailAddress || n.author, url: meta.webViewLink || n.sourceUrl } };
}
/** Keep your own copy of a friend's note (only when they let you edit it: view-only notes can't be copied). */
function api_saveSharedCopy(id) {
  var n = readTable_('Notes').filter(function (x) { return x.id === id; })[0]; if (!n || n.source !== 'shared') throw new Error('Not a friend\'s note');
  var meta = driveCall_('get', 'files/' + n.docId + '?fields=mimeType,capabilities(canCopy)');
  if (!(meta.capabilities || {}).canCopy) throw new Error('Your friend shared this as view only, so it can\'t be copied');
  var f = DriveApp.getFileById(n.docId).makeCopy(n.title, DriveApp.getFolderById(props_().getProperty('notesId')));
  var now = new Date(), nid = Utilities.getUuid(), tags = splitTags_(n.tags);
  ss_().getSheetByName('Notes').appendRow(noteToRow_({ id: nid, title: n.title, notebook: 'Inbox', tags: tags.join(TAG_SEP), created: now, updated: now, docId: f.getId(), starred: false,
    source: meta.mimeType === 'application/vnd.google-apps.spreadsheet' ? 'sheet' : 'arenote', sourceUrl: '', author: '', attachments: 0 }));
  try { if (meta.mimeType === 'application/vnd.google-apps.document') { var d = DocumentApp.openById(f.getId()), b = d.getBody(), c0 = b.getChild(0); if (c0.getType() === DocumentApp.ElementType.PARAGRAPH && /^Notebook:/.test(c0.asParagraph().getText())) c0.asParagraph().setText(headerLine_('Inbox', tags)); d.saveAndClose(); } } catch (e) {}
  return { id: nid };
}


/* ---------- Recipes: a note tagged Recipes (or a tag under it) shows as a recipe card ----------
 * The card's parts (title, serves, times, ingredients, steps, notes, source) are kept in the "Recipes" sheet, one row per note.
 * The app reads a note's own words into a card when there is no row yet; a scanned recipe photo keeps its OCR text in "raw"
 * so the app can read that instead. Saving from the card's Edit window writes the row. Nothing in the note itself changes. */
var RECIPE_TAG = 'Recipes';
var RECIPE_COLS = ['noteId', 'json', 'updated', 'raw'];
function recipeSheet_() {
  var sh = ensureSheet_('Recipes', RECIPE_COLS);
  if (sh.getLastColumn() < RECIPE_COLS.length) sh.getRange(1, 1, 1, RECIPE_COLS.length).setValues([RECIPE_COLS]).setFontWeight('bold');
  return sh;
}
function recipeRow_(sh, id) {
  var n = sh.getLastRow(); if (n < 2) return 0;
  var ids = sh.getRange(2, 1, n - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return i + 2;
  return 0;
}
/** {r: the saved card or null, raw: OCR text of a scanned recipe photo or ''} */
function api_recipeGet(id) {
  var sh = recipeSheet_(), row = recipeRow_(sh, String(id));
  if (!row) return { r: null, raw: '' };
  var v = sh.getRange(row, 1, 1, RECIPE_COLS.length).getValues()[0], r = null;
  try { r = v[1] ? JSON.parse(v[1]) : null; } catch (e) {}
  return { r: r, raw: String(v[3] || '') };
}
/** Save (or with r = null, forget) a note's recipe card. */
function api_recipeSave(id, r) {
  id = String(id || ''); if (!id) throw new Error('No note');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = recipeSheet_(), row = recipeRow_(sh, id), j = r ? JSON.stringify(r) : '';
    if (j.length > 45000) throw new Error('That recipe is too long to save');
    if (!row) { if (!r) return true; sh.appendRow([id, j, new Date(), '']); return true; }
    if (!r) { var raw = sh.getRange(row, 4).getValue(); if (raw) sh.getRange(row, 2, 1, 2).setValues([['', new Date()]]); else sh.deleteRow(row); return true; }
    sh.getRange(row, 2, 1, 2).setValues([[j, new Date()]]);
    return true;
  } finally { lock.releaseLock(); }
}
/** Several at once (Claude's one-time conversion): {noteId: card}. */
function api_recipeSaveMany(map) {
  var n = 0; Object.keys(map || {}).forEach(function (id) { api_recipeSave(id, map[id]); n++; }); return n;
}
function recipeRawSave_(id, text) {
  if (!id || !text) return;
  var sh = recipeSheet_(), row = recipeRow_(sh, id), t = String(text).slice(0, 45000);
  if (row) sh.getRange(row, 4).setValue(t); else sh.appendRow([id, '', new Date(), t]);
}
/** A recipe note that is only a picture (a scanned photo, or a note with a photo in it): read the picture's words now,
 *  keep them, and give them to the app to make the card from. */
function api_recipeRead(id) {
  var n = readTable_('Notes').filter(function (x) { return x.id === id; })[0];
  if (!n) throw new Error('Note not found');
  var text = '';
  if (n.source === 'link') text = ocrText_(String(n.docId));
  else {
    var pics = readTable_('Attachments').filter(function (a) { return a.noteId === id && /^image\//i.test(String(a.mime)); });
    for (var i = 0; i < pics.length && i < 3; i++) { try { text += (text ? '\n' : '') + ocrText_(String(pics[i].fileId)); } catch (e) { Logger.log('Recipe OCR: ' + e); } }
    if (!text.trim()) {
      try { var imgs = DocumentApp.openById(String(n.docId)).getBody().getImages().sort(function (a, b) { return b.getWidth() * b.getHeight() - a.getWidth() * a.getHeight(); });
        if (imgs.length) text = ocrBlob_(imgs[0].getBlob()); } catch (e) { Logger.log('Recipe OCR: ' + e); }
    }
  }
  recipeRawSave_(id, text);
  return { raw: text };
}
/** Does this text read like a recipe? Several lines that start with an amount and a kitchen unit, plus cooking words,
 *  or Ingredients / Directions headings. */
function looksRecipe_(lines) {
  var all = lines.join('\n');
  var heads = /(^|\n)\s*ingredients?\b/i.test(all) && /(^|\n)\s*(directions|instructions|method|preparation|steps)\b/i.test(all);
  var qty = lines.filter(function (l) { return /^[\-\u2022*\s]*(\d+(\s+\d\/\d)?|\d\/\d|[\u00bc-\u00be\u2150-\u215e])\s*(-\s*\d+\s*)?(c\b|cups?|tbsp|tbs|tbspn|tablespoons?|tsp|tspn|teaspoons?|oz|ounces?|lbs?|pounds?|pints?|quarts?|qts?|qt|g\b|kg|ml|cans?|sticks?|cloves?|pkg|packages?|dash|pinch|large|medium|small|eggs?)\b/i.test(l); }).length;
  var cook = (all.match(/\b(bake|baked|preheat|simmer|boil|stir|whisk|saut[e\u00e9]|mix|combine|chill|fry|marinate|knead|roast|grill|blend|beat|fold|season)\b/gi) || []).length;
  return (heads && qty >= 2) || (qty >= 3 && cook >= 1) || (qty >= 5);
}
function recipeTitle_(lines) {
  for (var i = 0; i < Math.min(lines.length, 4); i++) {
    var l = lines[i].trim();
    if (/^(ingredients?|directions|instructions)\b/i.test(l) || /^[\d\u00bc-\u00be]/.test(l) || l.length < 3 || l.length > 60) continue;
    if ((l.match(/[A-Za-z]/g) || []).length < 3) continue;
    return l.replace(/\s+/g, ' ').replace(/\s+\d+\s+\D.*$/, '').replace(/\b([a-z])/g, function (c) { return c.toUpperCase(); }).replace(/\B([A-Z]+)/g, function (w) { return w.toLowerCase(); });
  }
  return '';
}
