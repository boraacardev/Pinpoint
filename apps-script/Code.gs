// Pinpoint: Google Apps Script web app
// - Serves the game from GitHub (so every GitHub update reaches this link).
// - Stores ratings in a Google Sheet called "Pinpoint reviews" in the owner's Drive.
//   Stars count right away. Names and messages only show after the "Approve" box is ticked in the Sheet.

const SRC = 'https://raw.githubusercontent.com/boraacardev/Pinpoint/main/index.html';

function doGet(e) {
  if (e && e.parameter && e.parameter.api === 'reviews') return json_(getReviews());
  let html = '';
  try {
    const res = UrlFetchApp.fetch(SRC, { muteHttpExceptions: true });
    if (res.getResponseCode() === 200) html = res.getContentText('UTF-8');
  } catch (err) {}
  if (!html) return HtmlService.createHtmlOutput('<p style="font:18px sans-serif;padding:24px">Pinpoint could not load right now. Please refresh in a minute.</p>');
  return HtmlService.createHtmlOutput(html)
    .setTitle('Pinpoint map quiz')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Used by the github.io and Vercel copies of the site
function doPost(e) {
  let data = {};
  try { data = JSON.parse(e.postData.contents); } catch (err) {}
  return json_(data.action === 'delete' ? deleteReview(data) : submitReview(data));
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// The Sheet is created automatically the first time; its id is remembered in Script Properties.
function sheet_() {
  const props = PropertiesService.getScriptProperties();
  let ss = null;
  const id = props.getProperty('SHEET_ID');
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (err) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('Pinpoint reviews');
    props.setProperty('SHEET_ID', ss.getId());
    const sh = ss.getSheets()[0];
    sh.setName('Reviews');
    sh.appendRow(['Time', 'Name', 'Stars', 'Message', 'Approve', 'Reviewer ID']);
    sh.setFrozenRows(1);
  }
  return ss.getSheetByName('Reviews');
}

function getReviews() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('reviews');
  if (hit) return JSON.parse(hit);
  const rows = sheet_().getDataRange().getValues().slice(1);
  const counts = [0, 0, 0, 0, 0];
  let sum = 0, n = 0;
  const reviews = [];
  rows.forEach(r => {
    const s = Number(r[2]);
    if (!(s >= 1 && s <= 5)) return;
    counts[s - 1]++; sum += s; n++;
    if (r[4] === true && String(r[1]).trim()) {
      reviews.push({ name: String(r[1]), stars: s, message: String(r[3] || '').replace(/^'/, ''), time: new Date(r[0]).getTime() });
    }
  });
  reviews.sort((a, b) => b.time - a.time);
  const out = { count: n, average: n ? Math.round(sum / n * 10) / 10 : 0, counts: counts, reviews: reviews.slice(0, 50) };
  cache.put('reviews', JSON.stringify(out), 60);
  return out;
}

function submitReview(d) {
  d = d || {};
  let name = String(d.name || '').trim().replace(/\s+/g, ' ');
  const stars = Math.round(Number(d.stars));
  let message = String(d.message || '').trim().slice(0, 300);
  const id = String(d.id || '').slice(0, 64);
  if (!/^[A-Za-z][A-Za-z'’-]{0,19} [A-Za-z]\.?$/.test(name)) return { ok: false, error: 'Use your first name and last initial, like "Bora A."' };
  if (!(stars >= 1 && stars <= 5)) return { ok: false, error: 'Pick 1 to 5 stars.' };
  if (!id) return { ok: false, error: 'Something went wrong. Refresh the page and try again.' };
  name = name.replace(/^./, c => c.toUpperCase()).replace(/ ([a-z])\.?$/i, (x, c) => ' ' + c.toUpperCase() + '.');
  if (/^[=+\-@]/.test(message)) message = "'" + message; // keep the Sheet from treating it as a formula

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    const vals = sh.getDataRange().getValues();
    let row = -1;
    for (let i = 1; i < vals.length; i++) if (vals[i][5] === id) { row = i + 1; break; }
    if (row > 0) {
      // Same person updating their review: new words need approving again
      const changed = vals[row - 1][1] !== name || vals[row - 1][3] !== message;
      sh.getRange(row, 1, 1, 4).setValues([[new Date(), name, stars, message]]);
      if (changed) sh.getRange(row, 5).setValue(false);
    } else {
      sh.appendRow([new Date(), name, stars, message, false, id]);
      row = sh.getLastRow();
    }
    sh.getRange(row, 5).insertCheckboxes();
  } finally {
    lock.releaseLock();
  }
  CacheService.getScriptCache().remove('reviews');
  return { ok: true };
}

// Lets a person remove their own review (matched by the random Reviewer ID their browser keeps)
function deleteReview(d) {
  const id = String((d || {}).id || '').slice(0, 64);
  if (!id) return { ok: false, error: 'Something went wrong. Refresh the page and try again.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let found = false;
  try {
    const sh = sheet_();
    const vals = sh.getDataRange().getValues();
    for (let i = vals.length - 1; i >= 1; i--) if (vals[i][5] === id) { sh.deleteRow(i + 1); found = true; }
  } finally {
    lock.releaseLock();
  }
  CacheService.getScriptCache().remove('reviews');
  return found ? { ok: true } : { ok: false, error: 'Your review was already removed.' };
}

// Run this once from the editor to create the Sheet and approve permissions
function setup() {
  const sh = sheet_();
  Logger.log('Reviews sheet: ' + sh.getParent().getUrl());
}
