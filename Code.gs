/**
 * Run setup() once from the spreadsheet-bound editor before deploying.
 * Deploy as a Web app, execute as Me, access Anyone.
 */
const SHEET_NAME = 'Movies';
const FIELDS = ['id', 'title', 'platform', 'year', 'genre', 'language',
  'director', 'rating', 'dateWatched', 'summary', 'rewatch', 'createdAt'];

function setup() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet) throw new Error('Run setup from the bound Google Sheet.');
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', spreadsheet.getId());
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    getMovieSheet_();
  } finally {
    lock.releaseLock();
  }
}

function getMovieSheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('Run setup() in the Apps Script editor first.');
  const book = SpreadsheetApp.openById(id);
  let sheet = book.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = book.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, FIELDS.length).setValues([FIELDS]);
    sheet.setFrozenRows(1);
  }
  const header = sheet.getRange(1, 1, 1, FIELDS.length).getDisplayValues()[0];
  if (header.join('|') !== FIELDS.join('|')) {
    throw new Error('Movies sheet headers do not match the CineLog format.');
  }
  return sheet;
}

function normalizeMovie_(item, allowNewId) {
  if (!item || typeof item !== 'object' || Array.isArray(item)) throw new Error('Invalid movie.');
  const title = String(item.title || '').trim();
  if (!title || title.length > 500) throw new Error('Every movie needs a title of at most 500 characters.');
  const id = String(item.id || (allowNewId ? Utilities.getUuid() : ''));
  if (!/^[A-Za-z0-9_-]{1,100}$/.test(id)) throw new Error('Invalid movie id.');
  const year = item.year === '' || item.year == null ? null : Number(item.year);
  if (year !== null && (!Number.isInteger(year) || year < 1 || year > 9999)) throw new Error('Invalid year.');
  const date = String(item.dateWatched || '');
  if (date && !/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('Invalid viewing date.');
  const text = key => String(item[key] ?? '');
  const createdAt = item.createdAt == null || item.createdAt === '' ? null : Number(item.createdAt);
  if (createdAt !== null && !Number.isFinite(createdAt)) throw new Error('Invalid creation time.');
  return { id, title, platform: text('platform') || 'Not Set', year,
    genre: text('genre'), language: text('language'), director: text('director'),
    rating: text('rating'), dateWatched: date, summary: text('summary'),
    rewatch: item.rewatch === true, createdAt };
}

function readMovies_(sheet) {
  const count = sheet.getLastRow() - 1;
  if (count <= 0) return [];
  return sheet.getRange(2, 1, count, FIELDS.length).getValues()
    .filter(row => row[0] && row[1])
    .map(row => {
      const obj = Object.fromEntries(FIELDS.map((field, i) => [field, row[i]]));
      if (obj.dateWatched instanceof Date) {
        obj.dateWatched = Utilities.formatDate(obj.dateWatched, 'UTC', 'yyyy-MM-dd');
      }
      return normalizeMovie_(obj, false);
    });
}

// A revision represents the actual rows, including manual sheet edits.
function revision_(movies) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, JSON.stringify(movies), Utilities.Charset.UTF_8);
  return bytes.map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
}

function json_(value) {
  return ContentService.createTextOutput(JSON.stringify(value))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const movies = readMovies_(getMovieSheet_());
    if (e && e.parameter && e.parameter.action === 'state') {
      return json_({ movies, revision: revision_(movies) });
    }
    return json_(movies);
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const payload = JSON.parse(e.postData.contents);
    if (!payload || !Array.isArray(payload.movies) || payload.movies.length > 5000 ||
        typeof payload.revision !== 'string') throw new Error('Expected movies and revision.');
    const movies = payload.movies.map(m => normalizeMovie_(m, false));
    if (new Set(movies.map(m => m.id)).size !== movies.length) throw new Error('Duplicate movie ids.');
    lock.waitLock(30000);
    const sheet = getMovieSheet_();
    const current = readMovies_(sheet);
    if (revision_(current) !== payload.revision) {
      return json_({ ok: false, conflict: true, error: 'Cloud data changed. Resolve the conflict in settings.' });
    }
    const rows = movies.map(m => FIELDS.map(field => {
      const value = m[field];
      // Preserve text as text when writing to Sheets.
      if (typeof value === 'string' && /^[=+@-]/.test(value)) return "'" + value;
      return value == null ? '' : value;
    }));
    const oldCount = sheet.getLastRow() - 1;
    if (rows.length) {
      if (sheet.getMaxRows() < rows.length + 1) {
        sheet.insertRowsAfter(sheet.getMaxRows(), rows.length + 1 - sheet.getMaxRows());
      }
      const range = sheet.getRange(2, 1, rows.length, FIELDS.length);
      range.setNumberFormat('@');
      range.setValues(rows);
    }
    if (oldCount > rows.length) {
      sheet.getRange(rows.length + 2, 1, oldCount - rows.length, FIELDS.length).clearContent();
    }
    SpreadsheetApp.flush();
    const stored = readMovies_(sheet);
    return json_({ ok: true, revision: revision_(stored) });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}
