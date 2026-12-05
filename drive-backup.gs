/**
 * AmCard → Google Drive backup.
 *
 * Paste this into a new Google Apps Script project (script.google.com), deploy it as a
 * Web app (Execute as: Me, Who has access: Anyone) and paste the Web app URL into AmCard.
 *
 * It keeps a mirror of your AmCard cards in your Drive:
 *   AmCard/
 *     AmCard cards        (Google Sheet: one row per card, with a link to its photo)
 *     amcard-cards.json   (complete data, for restoring)
 *     Photos/             (front photo of each card, and back photo where scanned)
 *
 * Only AmCard can write here: the first request AmCard sends sets a secret, and every later
 * request must carry the same secret. To reconnect AmCard later, run resetSecret() once.
 */

const FOLDER_NAME = 'AmCard';
const COLUMNS = [
  ['Name', c => [c.firstName, c.lastName].filter(Boolean).join(' ') || c.company || ''],
  ['Position', c => c.title], ['Company', c => c.company], ['Department', c => c.department],
  ['Mobile', c => c.mobile], ['Office phone', c => c.phone], ['Fax', c => c.fax], ['Email', c => c.email], ['Other email', c => c.email2],
  ['Website', c => c.website], ['Address', c => c.address], ['City', c => c.city], ['Country', c => c.country],
  ['Notes', c => c.notes], ['My notes', c => c.memo], ['Scanned', c => String(c.createdAt || '').slice(0, 10)],
];

function doPost(e) {
  const body = JSON.parse(e.postData.contents);
  const props = PropertiesService.getScriptProperties();
  const secret = props.getProperty('SECRET');
  if (!secret) props.setProperty('SECRET', String(body.secret || ''));
  else if (body.secret !== secret) return out_({ error: 'This backup is connected to another AmCard. Run resetSecret() to reconnect.' });

  const folder = folder_(DriveApp.getRootFolder(), FOLDER_NAME);
  const photos = folder_(folder, 'Photos');

  // Photos: replace the photo of each card sent, and remove photos of deleted cards.
  let saved = 0;
  (body.photos || []).forEach(p => {
    const side = p.side === 'back' ? 'back' : 'front';
    removePhotos_(photos, p.id, side);
    photos.createFile(Utilities.newBlob(Utilities.base64Decode(p.data), 'image/jpeg', `${p.name}-${p.id.slice(0, 8)}${side === 'back' ? '-back' : ''}.jpg`));
    saved++;
  });
  (body.deleteIds || []).forEach(id => { removePhotos_(photos, id, 'front'); removePhotos_(photos, id, 'back'); });
  // A card whose back photo was removed in AmCard loses it here too.
  (body.cards || []).forEach(c => { if (c.hasBack === false) removePhotos_(photos, c.id, 'back'); });

  // Cards: rewrite the sheet and the data file from the full list.
  if (Array.isArray(body.cards)) {
    const links = {}, backs = {};
    const it = photos.getFiles();
    while (it.hasNext()) {
      const f = it.next(), m = f.getName().match(/-([0-9a-f]{8})(-back)?\.jpg$/);
      if (m) (m[2] ? backs : links)[m[1]] = f.getUrl();
    }
    writeSheet_(folder, body.cards, links, backs);
    const json = JSON.stringify(body.cards, null, 2);
    const existing = folder.getFilesByName('amcard-cards.json');
    if (existing.hasNext()) existing.next().setContent(json); else folder.createFile('amcard-cards.json', json, 'application/json');
  }
  return out_({ ok: true, photos: saved, cards: Array.isArray(body.cards) ? body.cards.length : null, folder: folder.getUrl() });
}

function writeSheet_(folder, cards, links, backs) {
  const props = PropertiesService.getScriptProperties();
  let ss = null;
  const id = props.getProperty('SHEET_ID');
  if (id) { try { ss = SpreadsheetApp.openById(id); if (DriveApp.getFileById(id).isTrashed()) ss = null; } catch (err) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('AmCard cards');
    DriveApp.getFileById(ss.getId()).moveTo(folder);
    props.setProperty('SHEET_ID', ss.getId());
  }
  const sh = ss.getSheets()[0];
  sh.setName('Cards');
  const head = COLUMNS.map(c => c[0]).concat('Photo', 'Back photo');
  const rows = cards
    .slice()
    .sort((a, b) => String(b.createdAt).localeCompare(String(a.createdAt)))
    .map(c => { const k = String(c.id).slice(0, 8); return COLUMNS.map(col => String(col[1](c) || '')).concat(links[k] || '', backs[k] || ''); });
  sh.clearContents();
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  if (rows.length) sh.getRange(2, 1, rows.length, head.length).setNumberFormat('@').setValues(rows);
  sh.setFrozenRows(1);
}

function folder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}
function removePhotos_(photos, id, side) {
  const k = String(id).slice(0, 8), ending = side === 'back' ? `-${k}-back.jpg` : `-${k}.jpg`;
  const it = photos.searchFiles(`title contains '${k}' and trashed = false`);
  while (it.hasNext()) { const f = it.next(); if (f.getName().endsWith(ending)) f.setTrashed(true); }
}
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/** Run this once from the editor if you ever need to connect AmCard again. */
function resetSecret() {
  PropertiesService.getScriptProperties().deleteProperty('SECRET');
}
