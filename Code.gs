/**
 * Educatius School Portal: sheet and Drive reader
 * Paste this into the SCHOOL DATABASE sheet: Extensions > Apps Script.
 */
var ROOT_FOLDER_ID = '1XsF20i6YoVzl3-MuHoZpT6rgxWaAcgQp'; // Drive root folder (contains one folder per School ID)
var SHEET_NAME = 'Master';
var CACHE_KEY = 'portal_json_v2';
var CACHE_SECONDS = 300; // site data is refreshed at most every 5 minutes

function doGet() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get(CACHE_KEY);
  if (hit) return respond_(hit);
  var json = JSON.stringify(buildPayload_());
  try { cache.put(CACHE_KEY, json, CACHE_SECONDS); } catch (err) { /* too large for cache: skip */ }
  return respond_(json);
}

function respond_(json) {
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function buildPayload_() {
  var ss = SpreadsheetApp.getActive();
  var master = readTable_(ss.getSheetByName(SHEET_NAME), 'School');
  var tabs = {};
  SECTION_TABS.forEach(function (t) { tabs[t.key] = readByIdMulti_(ss.getSheetByName(t.sheet), t.multi); });
  var folders = folderMap_();
  var schools = [], warnings = [];

  for (var r = 0; r < master.rows.length; r++) {
    var row = master.rows[r];
    if (String(row['Publish']).trim().toUpperCase() !== 'YES') continue;
    var id = String(row['School ID']).trim().toLowerCase();
    if (!id) { warnings.push('Row ' + (master.firstRow + r) + ' (' + row['School'] + '): Publish is YES but School ID is empty'); continue; }
    var obj = {};
    for (var k in row) if (k) obj[k] = row[k];       // keep the flat Master fields for backward compatibility
    obj['School ID'] = id;
    // New structure: one object per category, joined by School ID
    obj.info = tabs.info[id] || {};
    obj.academics = tabs.academics[id] || {};
    obj.activities = tabs.activities[id] || [];      // array of rows
    obj.area = tabs.area[id] || {};
    obj.admission = tabs.admission[id] || {};
    var media = mediaFor_(folders[id]);
    obj.images = media.images; obj.videos = media.videos; obj.pdf = media.pdf;
    if (!folders[id]) warnings.push(id + ': no Drive folder with this name');
    schools.push(obj);
  }
  return { schools: schools, warnings: warnings, updated: new Date().toISOString() };
}

// Category tabs: joined to Master by School ID. multi = true means many rows per school (Activities).
var SECTION_TABS = [
  { key: 'info', sheet: 'SchoolInfo', multi: false },
  { key: 'academics', sheet: 'Academics', multi: false },
  { key: 'activities', sheet: 'Activities', multi: true },
  { key: 'area', sheet: 'Area', multi: false },
  { key: 'admission', sheet: 'Admission', multi: false }
];

// Reads a tab into { firstRow, headers, rows: [ {header: value} ] }, starting at the row whose first cell is headerFirstCell
function readTable_(sheet, headerFirstCell) {
  var out = { firstRow: 2, headers: [], rows: [] };
  if (!sheet) return out;
  var values = sheet.getDataRange().getDisplayValues();
  var h = 0;
  while (h < values.length && String(values[h][0]).trim() !== headerFirstCell) h++;
  if (h >= values.length) return out;
  var headers = values[h].map(function (x) { return String(x).trim(); });
  out.headers = headers; out.firstRow = h + 2;
  for (var r = h + 1; r < values.length; r++) {
    var o = {};
    for (var c = 0; c < headers.length; c++) if (headers[c]) o[headers[c]] = String(values[r][c]).trim();
    out.rows.push(o);
  }
  return out;
}

// { "adrian-hs": {...} } or, when multi, { "adrian-hs": [ {...}, {...} ] }. Empty cells are dropped to keep the JSON small.
function readByIdMulti_(sheet, multi) {
  var t = readTable_(sheet, 'School ID');
  var map = {};
  t.rows.forEach(function (row) {
    var id = String(row['School ID']).trim().toLowerCase();
    if (!id) return;
    var o = {};
    for (var k in row) if (row[k] !== '' && k !== 'School ID' && k !== 'School') o[k] = row[k];
    if (multi) { (map[id] = map[id] || []).push(o); }
    else map[id] = o;
  });
  return map;
}

// { "adrian-hs": Folder, ... }
function folderMap_() {
  var map = {};
  var it = DriveApp.getFolderById(ROOT_FOLDER_ID).getFolders();
  while (it.hasNext()) { var f = it.next(); map[f.getName().trim().toLowerCase()] = f; }
  return map;
}

// Folder contents: images keyed by file name (main, logo, 1, 2, ...), videos named Video1, Video2, ..., and one profile PDF
function mediaFor_(folder) {
  var out = { images: {}, videos: [], pdf: '' };
  if (!folder) return out;
  var vids = [], pdfs = [];
  var it = folder.getFiles();
  while (it.hasNext()) {
    var f = it.next();
    var mime = String(f.getMimeType());
    var key = f.getName().replace(/\.[^.]+$/, '').trim().toLowerCase();
    if (mime.indexOf('image/') === 0) {
      if (!out.images[key]) out.images[key] = f.getId();
    } else if (mime.indexOf('video/') === 0) {
      var m = key.match(/(\d+)/);
      vids.push({ n: m ? Number(m[1]) : 999, id: f.getId() });
    } else if (mime === 'application/pdf') {
      pdfs.push({ p: key === 'profile' ? 0 : 1, id: f.getId() });
    }
  }
  vids.sort(function (a, b) { return a.n - b.n; });
  out.videos = vids.map(function (v) { return v.id; });
  pdfs.sort(function (a, b) { return a.p - b.p; });
  if (pdfs.length) out.pdf = pdfs[0].id;
  return out;
}

// Sheet menu: Portal > Refresh site now
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Portal').addItem('Refresh site now', 'clearCache').addToUi();
}
function clearCache() {
  CacheService.getScriptCache().remove(CACHE_KEY);
  SpreadsheetApp.getActive().toast('Done. The site shows the latest data on the next page load.');
}
// Run once from the editor to check the output: View > Logs
function testPayload() {
  var p = buildPayload_();
  Logger.log(p.schools.length + ' schools, warnings: ' + JSON.stringify(p.warnings));
}
