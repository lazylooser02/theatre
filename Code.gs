/**
 * Movie Time — Google Sheets receiver (Code.gs)
 *
 * Create this script from the destination spreadsheet (Extensions > Apps Script), then:
 *   1. Run setup()        — creates the Movies and Watchlist tabs and a random SYNC_TOKEN script property.
 *                           Copy the token from the execution log into the app's Settings.
 *   2. Run installIcon()  — saves the Movie Time logo to Drive and uses it as the Home Screen icon
 *                           for the status page below (optional).
 *   3. Deploy > New deployment > Web app: Execute as "Me", access "Anyone". Paste the /exec URL in the app.
 *
 * Each sync replaces the contents of the Movies and Watchlist tabs with the latest browser snapshot,
 * so do not keep your own notes on those two tabs.
 */

var APP_NAME = 'Movie Time';
var THEME_COLOR = '#f4f0e8';
var MAX_ROWS = 5000;          // per tab, per sync
var MAX_BODY_CHARS = 3000000; // reject oversized requests

var MOVIE_HEADERS = [
  'TMDB ID', 'Title', 'Release Date', 'Poster Path', 'Date Watched', 'Watched Year', 'Times Watched',
  'Cinema', 'Format', 'Rating', 'Note', 'Favorite', 'Ticket Price', 'Record ID', 'Synced At'
];
var WATCHLIST_HEADERS = ['TMDB ID', 'Title', 'Release Date', 'Poster Path', 'Planned Date', 'Synced At'];
// Zero-based columns that must stay text (avoid Sheets turning dates/ids into other types).
var MOVIE_TEXT_COLS = [0, 1, 2, 3, 4, 5, 7, 8, 10, 13, 14];
var WATCHLIST_TEXT_COLS = [0, 1, 2, 3, 4, 5];

/* ------------------------------------------------------------------ *
 * Web app entry points
 * ------------------------------------------------------------------ */

/** Health check. ?format=json returns JSON; otherwise a small branded status page for iPhone. */
function doGet(event) {
  var wantsJson = event && event.parameter && event.parameter.format === 'json';
  if (wantsJson) return jsonResponse({ ok: true, message: 'Movie Time sync receiver is ready.' });

  var props = PropertiesService.getScriptProperties();
  var movies = 0, watchlist = 0, linked = false;
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) {
      linked = true;
      var m = ss.getSheetByName('Movies'), w = ss.getSheetByName('Watchlist');
      movies = m ? Math.max(0, m.getLastRow() - 1) : 0;
      watchlist = w ? Math.max(0, w.getLastRow() - 1) : 0;
    }
  } catch (e) {}

  var appUrl = props.getProperty('APP_URL') || '';
  if (!/^https:\/\/[^\s"'<>]+$/.test(appUrl)) appUrl = '';
  var html =
    '<!doctype html><html><head><base target="_top"><meta charset="utf-8"><style>' +
    'body{font:16px -apple-system,system-ui,sans-serif;background:' + THEME_COLOR + ';color:#203b32;margin:0;padding:calc(env(safe-area-inset-top) + 32px) 24px;text-align:center}' +
    'h1{font:600 28px Georgia,serif;margin:12px 0 6px}p{color:#778078;margin:6px 0}' +
    '.card{max-width:360px;margin:24px auto;padding:18px;border-radius:16px;background:#fffdf8;border:1px solid #e5e1d7}' +
    'b{font-size:26px;display:block}a.btn{display:inline-block;margin-top:14px;padding:13px 22px;border-radius:12px;background:#203b32;color:#fffdf8;text-decoration:none;font-weight:600}' +
    '</style></head><body><h1>' + APP_NAME + '</h1><p>Sync receiver is ' + (props.getProperty('SYNC_TOKEN') ? 'ready' : 'not set up yet — run setup()') + '.</p>' +
    '<div class="card"><b>' + movies + '</b>screenings synced<br><br><b>' + watchlist + '</b>watchlist movies' +
    (linked ? '' : '<p>Script is not bound to a spreadsheet.</p>') + '</div>' +
    (appUrl ? '<a class="btn" href="' + appUrl + '">Open Movie Time</a>' : '<p>Tip: run setAppUrl(\'https://your-site/\') to add an Open button.</p>') +
    '</body></html>';

  var out = HtmlService.createHtmlOutput(html)
    .setTitle(APP_NAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .addMetaTag('apple-mobile-web-app-capable', 'yes')
    .addMetaTag('mobile-web-app-capable', 'yes')
    .addMetaTag('apple-mobile-web-app-title', APP_NAME)
    .addMetaTag('apple-mobile-web-app-status-bar-style', 'default')
    .addMetaTag('theme-color', THEME_COLOR)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  var icon = props.getProperty('ICON_URL');
  if (icon) out.setFaviconUrl(icon);
  return out;
}

/** Receives the browser snapshot: { token, movies: [], watchlist: [], syncedAt }. */
function doPost(event) {
  var lock = LockService.getScriptLock();
  try {
    var raw = (event && event.postData && event.postData.contents) || '';
    if (raw.length > MAX_BODY_CHARS) return jsonResponse({ ok: false, error: 'Request is too large.' });
    var payload = JSON.parse(raw || '{}');

    var syncToken = PropertiesService.getScriptProperties().getProperty('SYNC_TOKEN');
    if (!syncToken || !safeEqual(String(payload.token || ''), syncToken)) {
      return jsonResponse({ ok: false, error: 'Invalid sync token.' });
    }

    lock.waitLock(15000);
    var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    if (!spreadsheet) throw new Error('Bind this script to the destination spreadsheet.');
    var syncedAt = clean(payload.syncedAt, 40) || new Date().toISOString();

    var movies = asArray(payload.movies).map(function (m) {
      return [
        clean(m.tmdbId, 20), clean(m.title, 200), cleanDate(m.releaseDate), clean(m.posterPath, 80), cleanDate(m.date),
        /^\d{4}$/.test(String(m.watchedYear || '')) ? String(m.watchedYear) : '', clampInt(m.timesWatched, 1, 99, 1),
        clean(m.cinema, 100), clean(m.format, 40), clampInt(m.rating, 0, 5, 0), clean(m.note, 500),
        (m.favorite === true || m.favorite === 'true') ? 'yes' : '', clampNum(m.price), clean(m.id, 60), syncedAt
      ];
    });
    var watchlist = asArray(payload.watchlist).map(function (m) {
      return [clean(m.tmdbId, 20), clean(m.title, 200), cleanDate(m.releaseDate), clean(m.posterPath, 80), cleanDate(m.planDate), syncedAt];
    });

    replaceSheet(spreadsheet, 'Movies', MOVIE_HEADERS, movies, MOVIE_TEXT_COLS);
    replaceSheet(spreadsheet, 'Watchlist', WATCHLIST_HEADERS, watchlist, WATCHLIST_TEXT_COLS);
    SpreadsheetApp.flush();
    return jsonResponse({ ok: true, syncedAt: syncedAt, movies: movies.length, watchlist: watchlist.length });
  } catch (error) {
    return jsonResponse({ ok: false, error: String(error && error.message || error) });
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

/* ------------------------------------------------------------------ *
 * One-time setup helpers (run from the Apps Script editor)
 * ------------------------------------------------------------------ */

/** Creates the tabs and a random SYNC_TOKEN (kept if one already exists). Prints the token to the log. */
function setup() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet) throw new Error('Open Apps Script from the destination spreadsheet (Extensions > Apps Script).');
  ensureSheet(spreadsheet, 'Movies', MOVIE_HEADERS);
  ensureSheet(spreadsheet, 'Watchlist', WATCHLIST_HEADERS);
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SYNC_TOKEN')) props.setProperty('SYNC_TOKEN', Utilities.getUuid() + Utilities.getUuid().replace(/-/g, ''));
  Logger.log('Setup complete. Paste this sync token into Movie Time > Settings (keep it private): ' + props.getProperty('SYNC_TOKEN'));
}

/** Shows the current token again in the execution log. */
function showToken() {
  Logger.log('SYNC_TOKEN: ' + (PropertiesService.getScriptProperties().getProperty('SYNC_TOKEN') || '(not set — run setup())'));
}

/** Replaces the token. Update the app's Settings afterwards. */
function rotateToken() {
  var token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperty('SYNC_TOKEN', token);
  Logger.log('New SYNC_TOKEN: ' + token);
}

/** Optional: link shown as the "Open Movie Time" button on the status page. */
function setAppUrl(url) {
  if (!/^https:\/\/[^\s"'<>]+$/.test(String(url || ''))) throw new Error('Pass an https:// URL.');
  PropertiesService.getScriptProperties().setProperty('APP_URL', String(url));
}

/** Saves the Movie Time logo to Drive and registers it as the status page Home Screen icon. */
function installIcon() {
  var blob = Utilities.newBlob(Utilities.base64Decode(ICON_B64), 'image/png', 'movie-time-icon.png');
  var file = DriveApp.createFile(blob);
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  var url = 'https://drive.google.com/uc?export=view&id=' + file.getId();
  PropertiesService.getScriptProperties().setProperty('ICON_URL', url);
  Logger.log('Icon URL saved: ' + url);
  return url;
}

/* ------------------------------------------------------------------ *
 * Helpers
 * ------------------------------------------------------------------ */

function ensureSheet(spreadsheet, name, headers) {
  var sheet = spreadsheet.getSheetByName(name) || spreadsheet.insertSheet(name);
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#e4e9df');
  sheet.setFrozenRows(1);
  return sheet;
}

function replaceSheet(spreadsheet, name, headers, rows, textCols) {
  var sheet = spreadsheet.getSheetByName(name) || spreadsheet.insertSheet(name);
  sheet.clearContents();
  var capped = rows.slice(0, MAX_ROWS);
  var total = capped.length + 1;
  if (sheet.getMaxRows() < total) sheet.insertRowsAfter(sheet.getMaxRows(), total - sheet.getMaxRows());
  textCols.forEach(function (col) { sheet.getRange(1, col + 1, total, 1).setNumberFormat('@'); });
  var values = [headers].concat(capped).map(function (row) { return row.map(safeCell); });
  sheet.getRange(1, 1, values.length, headers.length).setValues(values);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#e4e9df');
  sheet.setFrozenRows(1);
}

function asArray(value) { return Array.isArray(value) ? value.filter(function (v) { return v && typeof v === 'object'; }).slice(0, MAX_ROWS) : []; }
function clean(value, max) { return value === null || value === undefined ? '' : String(value).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').slice(0, max); }
function cleanDate(value) { return /^\d{4}-\d{2}-\d{2}$/.test(String(value || '')) ? String(value) : ''; }
function clampInt(value, min, max, fallback) { var n = Math.round(Number(value)); return isNaN(n) ? fallback : Math.max(min, Math.min(max, n)); }
function clampNum(value) { var n = Number(value); return isNaN(n) || n <= 0 ? '' : Math.min(Math.round(n * 100) / 100, 100000); }

function safeCell(value) {
  if (value === null || value === undefined) return '';
  if (typeof value === 'string' && /^[=+\-@]/.test(value)) return "'" + value;   // block formula injection
  return value;
}

function safeEqual(a, b) {   // length-independent comparison
  var diff = a.length ^ b.length;
  for (var i = 0; i < Math.max(a.length, b.length); i++) diff |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return diff === 0;
}

function jsonResponse(value) {
  return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON);
}

// Movie Time logo (180x180 PNG) used by installIcon().
var ICON_B64 = 'iVBORw0KGgoAAAANSUhEUgAAALQAAAC0CAYAAAA9zQYyAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAs9SURBVHhe7Z3/a1/VGcf9U/zNn/xFBN0EoQidgrQ4CEiprBgmLUKx07XMGcq0wRospEqtnUshI1ayFjSlw4DfCq6lQhZa01GjLc0WQ8SaTWS/3/G+fW5385zP5347n+Se89z3Dy+oyb2Hw3Ne99xznufceNfdD92XEGKFu/QPCIkZCk1MQaGJKSg0MQWFJqag0MQUFJqYgkITU1BoYgoKTUxBoYkpKDQxBYUmpqDQxBQUmpiCQhNTUGhiCgpNTEGhiSkoNDEFhSamoNDEFBSamMKk0PdseSAZ2v2rlJGxl5OxY0eI8Mr4q3dic+/Wh53YxY4JoSHw088/m7x7ZipZWrqW/PfH70hF1m4tJ6fPTifPHdxvQvCohX70qaHk7OwH6aDogSLN+Ozzj9LJQcc6FqIU+qFfPpaKrAeDDA6IjWWJjn3oRCU0lhYn3zvpBJ9sHJg47n/8EWcsQiUaoRHUi1+cdwJONp6vF6+kyzs9JiEShdAIJoKqA002j9WVG1GsrYMXGus4bvrCAdkQPUYhEbTQ2PxhZtBBJe0S8mYxWKGRE124OucEk7QPJhlMNnrMQiBYoZmWCxtMNiEWYoIUGus0HcC6II96fPLtZOrMVDI3f8H5fRdZWJhLTs9MJ+PvvJHGR/++LscnTzhj1zbBCY1cs0/5GoO2fXiH0y4ektWV6871XWDt++Xk0PhhJyaIE+Klr68KNuuh5aiDExqHiXTgqoKB2/LkNqfNjJ17n3Hu6QK9ZM6AkD4POpaGus02CUro28FtntXAEkO3qZn95Jxzn2UWF684MdBAeH1fHUIqugQl9P7Rl5xg1WH4hfLEv+/gxQbWzDoGGiw99H11wClH3WZbBCW070ZlaPcup03NgdER5z7LVHlrYZmm76sD9jy6zbYIRmikgHwrglh/63Y1GGB9n2UwSegYaPBm0/fVJZRiSzBCDyJVd+HSeafdPHholm42z6DESNlGGQxiX3H0T2867bZBMEIP6ljo2FtHnLYB0oFYT+rruwAe9H5FEJ+sUp65+YtO220QjNC+6+c8mHGwnsYgokSLV6pPvtUCeDPteXFfOlvf/uZy10Bm5gxkp/SYtkEwQvPcRvzgQdHjutkEI7TvhpC0TwgHloIQGksDHRwSHyFkOoIQGk+2Dg6JDwotUGgbUGiBQtuAQgsU2gYUWnhw+9b0gAyS/D5HGQEOryPHipN7OC7qm2tF/hp5bDx0G9VHFD70NXXQfcQBLFQI9XV1aNJHCi1A6OzfSPw3HYx+XyTjqxV9bRUgSq/cqk8fUdzQ7YGZD993rq0CROvVR4jdtI/9Ti2W9ZFCC3mhAWYHHawyis5xpAefGgwuZibdlk8f8bbQ7fj2sdfXORkTpyac68so6iNma319HgotaKGbnP6CYLrdPE2+K+w18/n0sejLkSZ9xAOg28iDt4G+p4yyPhYdIaDQAoVu1kcK7RKk0E1e51xyuHDJ0RLcFJZvuPrBTeF6ghF6o1JiTNs1o0kfKbTAwooNKLRAoW1AoQUKbQMKLVBoG1BogULbgEILFNoGFFqg0Dag0AKFtgGFFii0DSi0QKFtQKEFCm0DCi1QaBtQaIFC24BCC6ELvXL+XPLjt984PyfrodBC6EJ/dfRgcvl3v07+OfPn5Kfvbjq/J7eh0EIMQs/v25kCsf917lTy0w/fOtd1HQotxCR0xpcje5Ll2b8413YZCi3EKHTGwh/2pmtsfU8XodBCzEJnXB39TbJ66WPn3i5BoQULQmf847UDya3L9f4cgRUotGBJ6Azc0zWxKbRgUeiMb04cTta++rvTpkUotGBZ6DtiT7ye/GfJ9v8jkUILXRA648bkUbNVRwotdElocPm3u5Kb0380JzaFFromdIa1cjqFFroqdIaVcjqFFroudEbs5XQKLVDo9cRaTqfQAoXuTWzldAotUOhirh35fRQbRwotUOjexJbeo9AChXZBASa2yiKFFij0/8HZj39f/9LpQwxQaIFC3z6dF/shJgotdFlobPisHDOl0EIXhcaHADGl5KpAoYUuCR1r0aQKFFrogtCxl7WrQKEFy0Lj4BFEjv3gURUotGBRaGtHQ6tAoQVLQsdW3RskFFqwIrTlz6uqQKGF2IVGdS+2MvVGQKGFWIVePHYo+ureIKHQQmxC47+tVPcGCYUWYhHaYnVvkFBoIXShsdlb/dus83OyHgothC40qQaFFii0DSi0QKFtQKEFCm0DCi1QaBtQaIFC24BCCxTaBhRaoNA2oNAChbYBhRYotA0otEChbUChBQptAwotUGgbUGjhZ0/8Ihl760hy4dJ5J0h1WVy8koy/80ba3sSpiWR15bpzTV1Oz0yn7Q26j4fGD6d9XPt+2bmmLlNnpu70cWFhzvl9XdDHrD20XaWPFFp4cPvWO/8eGXvZCVRVIN49Wx5Y1/b9jz/SeIAxiNuHdzj99ekj5NB93PLktsZ9XLp5rWcfIaK+tip4yJr0kUILeaHBzIfvO8EqAwOrByHj0aeGnOurAHF1Wz59hBD9+ggp9fVV2PPiPqetjNlP6v+Fprn5C437SKEFLTQGSQerDMwqut08ZbNLLzC763Z8+ohlhm7Ht4/95ANN3iRlfSxawlFoQQs9tHuXE6wy8IrV7eb57POPnHvK0G349vHA6IjTjk8f8VbSbeQZfuFZ554yyvqIGVzfk0GhBS10k5kFSwDdbp6imaUfWKrodnz6WPYWadLHordIk3V0UR/xNijaHFJoIS80goYdtg5WGQh0PwEx6+jrq4BNpm7Lt4/YXOn2QJMHBPQT8N6tD6czuL6+DPQRaVTdHkBWRl+fh0ILmdAYbJ+0GCTbufeZdW1jEIpmlTIgDOTI2guxj1j35tfSvn3EWl5nTqr0kUILP3/isUYzXj/w6q67Hi0Da8fQ+wiJm8zK/UBbdR4MCi2wUmgDCi1QaBtQaIFC24BCC0g96eCQ+KDQOXRwSHz0S0luJsEI/fUAMwikHfLpzbYIRuiLX1RPD5WBlBjyxyiooGBR9fijdVBNRT75uYP7k+OTbw80xbd2a9kZ0zYIRujTZ6edIDUBud1e5eAqxx+tggdcF3MAZtQmpwZ7gTesbr8NghH6lfFXnSDVBTNOL5kzUBrv4kxddMS0aRlf8+6ZKaftNghG6EGk7spO3AEsP/R9lkGFU8dAgyWIvq8uRQ/NZhKM0GDhqt+SAMcldZuapoeAYqXf4aU8TT+AyMD6uehc9mYSlNBjx+ofd8zTa52oaXryLlaqCI39hb6vDrOf/tVpsy2CEtp3psAOXrep4ZLDxXfJ8fTz5W/GzSIooYFPtgObwqJcKGaiLm4Ki95cWCr4ZH/m5i86bbZJcEIjS4E1mQ5cVZCG6iU1ZC76fMgy/b4MR5zwEYO+vg4hzc4gOKHB8ckTTuDqgAFExgObxKyI0MWZWZMVmzBjIz6+hZWzsx84Y9c2QQqNWZql8LDBWzSEsxuaIIUGaRHEY+lBNpbQlhoZwQoNEDQdSNI+SK/qsQqFoIUGvrlpMlhCXDfnCV5o0LXqXqicfO9kMBXBfkQhNMDyY3XlhhNksjkU/Z2/kIhGaICNIrMfmwsmkVA3gL2ISmiAVx5mC87WGwsyTKgH9CpShUx0Qmcg0NgwUuzBg7Vy0bnykIlW6AzM2Hgl4oD50pJf5aurYDbGGRpUVWObkTXRC63ZNrwj2T/6Ujp745WJT7LIevDwIz74SiiEPz0wSMwJTboNhSamoNDEFBSamIJCE1NQaGIKCk1MQaGJKSg0MQWFJqag0MQUFJqYgkITU1BoYgoKTUxBoYkpKDQxBYUmpqDQxBQUmpiCQhNTUGhiCgpNTPE/JOhzrBbfu/IAAAAASUVORK5CYII=';
