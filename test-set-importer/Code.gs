/**
 * Test Set Importer for Metro AG Test Sets
 *
 * Claude drops CSV files into the Test Set Inbox folder in Drive. Every
 * 5 minutes runTestSetImport() reads any new ones, oldest first.
 *
 * How the sheet looks (read from the sheet itself, never hard coded):
 *   Group colors come from the color key above Past Swimmers on the MASTER
 *   tabs (AGE, AG 1, AG 2, AG 3, AG 4). A swimmer's group is the color their
 *   name already has on the other tabs (the Attendance tab's Group column if
 *   no tab has one). The 10x100 IM tab tops out at AG 2.
 *   Time colors (first, drop, add, tie, DQ) come from the colored time cells.
 *   Empty cells get the gray the tab already uses for empty cells.
 *   New rows copy the look and height of the swimmer row above them, and new
 *   date columns copy the look and width of the date column before them.
 *   A run stops starting new files after 4.5 minutes, so it never hits the
 *   6 minute limit; what is left waits for the next run.
 *
 * Times files (header tab,date,name,seconds,new_swimmer):
 *   1. Uses the column whose header already equals the test date, or adds a
 *      date column after the newest one (in date order for an older test).
 *   2. Writes each average next to the swimmer's name, colored against the
 *      swimmer's fastest earlier time on that tab:
 *        first ever time, drop, add, exact tie, DQ (written like DQ 1:23.0)
 *   3. Adds a swimmer above the Past Swimmers row only when the CSV marks
 *      them new_swimmer = yes, with their name in their group color.
 *   4. Best (column A) changes only when the new time is faster or Best is
 *      empty. A DQ never counts.
 *   5. Copies the times to 10x100 Kick MASTER or 10x100 Swim MASTER.
 *
 * MASTER tabs: dates in row 1, the stroke (FREE, FLY, BACK, BREAST, IM) in
 * row 2, names in column A, Best columns between them. A new test gets its
 * own column holding every time from that stroke tab column. In a MASTER
 * column that already exists, only imported swimmers are replaced, so notes
 * like DQ 1:32.4 stay. A swimmer missing from MASTER is added with the other
 * current swimmers, above the color key, unless MASTER has a similar name
 * (Sam and Sam K); that is logged instead. A swimmer added to MASTER gets
 * every stroke Best from their best time on each stroke tab. Best AVE stays
 * a formula; Best Free, Fly, Back, Breast and IM change only for a faster time.
 *
 * Rename files (header rename_from,rename_to[,tab]) change every plain cell
 * whose whole text is the old name, on every tab or just the one named.
 *
 * Sync files (header sync_tab,date) copy an existing stroke tab column into
 * its MASTER, filling only empty MASTER cells.
 *
 * Fix files (header fix,tab,date,name,group) repair the look of earlier
 * work: group (name, group), row (tab, name), column (tab, date) and
 * master (stroke tab, date).
 *
 * Sorting: after a run, every tab it wrote times or Bests to is sorted
 * fastest first. Stroke tabs sort by Best (column A); MASTER tabs sort by
 * Best AVE (AVE on 10x200 MASTER). Current swimmers and Past Swimmers sort
 * separately, so nobody crosses the Past Swimmers row or the color key.
 * Swimmers with no Best go to the bottom of their part; ties keep their
 * order. Whole rows move, so colors and formulas go with the swimmer.
 * Renames and group colors do not sort. A sort that runs out of time
 * finishes on the next run.
 *
 * Setup: run installImportTrigger() once from the editor and allow access.
 * repairTimeFormats() shows times as times again wherever one shows as a
 * long number like 0.0011527. It is safe to run any time.
 */

const CONFIG = Object.freeze({
  SPREADSHEET_ID: 'PASTE_TEST_SET_SPREADSHEET_ID',
  INBOX_FOLDER_ID: 'PASTE_INBOX_FOLDER_ID',
  LOG_SPREADSHEET_ID: 'PASTE_LOG_SPREADSHEET_ID',
  OWNER_EMAIL: 'PASTE_OWNER_EMAIL',
  TRIGGER_MINUTES: 5,
  MIN_SECONDS: 5,
  MAX_SECONDS: 900,
  MAX_ROWS_PER_FILE: 400,
  MAX_RENAMES_PER_FILE: 20,
  MAX_SYNCS_PER_FILE: 20,
  MAX_FIXES_PER_FILE: 40,
  TIME_BUDGET_MS: 270000,
  SORT_BUDGET_MS: 300000,
  SORT_PENDING_KEY: 'sort-pending',
  MASTER_SORT_LABELS: Object.freeze(['best ave', 'ave']),
  MAX_FILE_BYTES: 200000,
  MAX_FILES_PER_RUN: 20,
  CSV_HEADER: Object.freeze(['tab', 'date', 'name', 'seconds', 'new_swimmer']),
  RENAME_HEADER: Object.freeze(['rename_from', 'rename_to']),
  SYNC_HEADER: Object.freeze(['sync_tab', 'date']),
  FIX_HEADER: Object.freeze(['fix', 'tab', 'date', 'name', 'group']),
  RESERVED_NAMES: Object.freeze(['best', 'name', 'past swimmers', 'group', 'average', 'age', 'first']),
  PAST_SWIMMERS_LABEL: 'past swimmers',
  KEY_ROW_LABELS: Object.freeze(['age', 'first']),
  IM_TAB: '10x100 IM Swim (AG 2 & 3)',
  GROUP_ORDER: Object.freeze(['elite', 'ag1', 'ag2', 'ag3', 'ag4']),
  GROUP_NAMES: Object.freeze({ elite: 'AG Elite', ag1: 'AG 1', ag2: 'AG 2', ag3: 'AG 3', ag4: 'AG 4' }),
  DONE_PREFIX: 'done:',
  COLOR_SAMPLE_COLUMNS: 10,
  EMPTY_SAMPLE_COLUMNS: 15,
  MIN_COLOR_SAMPLES: 2,
  GROUP_HUE_TOLERANCE: 8,
  DEFAULT_EMPTY_FILL: '#d9d9d9',
  LOST_TIME_MAX_DAYS: 0.01,
  SECONDS_FORMAT: '0.###############',
  DEFAULT_COLORS: Object.freeze({
    first: '#6aa84f',
    drop: '#d9ead3',
    add: '#f4cccc',
    tie: '#6d9eeb',
    dq: '#cc0000',
  }),
  MASTER_TABS: Object.freeze({
    '10x100 FREE Kick': Object.freeze({ master: '10x100 Kick MASTER', label: 'FREE' }),
    '10x100 FLY Kick': Object.freeze({ master: '10x100 Kick MASTER', label: 'FLY' }),
    '10x100 BACK Kick': Object.freeze({ master: '10x100 Kick MASTER', label: 'BACK' }),
    '10x100 BREAST Kick': Object.freeze({ master: '10x100 Kick MASTER', label: 'BREAST' }),
    '10x100 FREE Swim': Object.freeze({ master: '10x100 Swim MASTER', label: 'FREE' }),
    '10x100 BACK Swim': Object.freeze({ master: '10x100 Swim MASTER', label: 'BACK' }),
    '10x100 BREAST Swim': Object.freeze({ master: '10x100 Swim MASTER', label: 'BREAST' }),
    '10x100 IM Swim (AG 2 & 3)': Object.freeze({ master: '10x100 Swim MASTER', label: 'IM' }),
  }),
  MASTER_DATE_TOLERANCE_DAYS: 3,
  MASTER_TIME_FORMAT: '[m]:ss.0',
});

const COLOR_KINDS = Object.freeze(['first', 'drop', 'add', 'tie', 'dq']);

const LOG_HEADER = Object.freeze([
  'Logged at', 'File', 'Tab', 'Test date', 'Column', 'Times written',
  'Swimmers added', 'Not found on tab', 'Best not updated', 'Status', 'Detail',
]);

/** Text that a sheet would treat as a formula. */
const FORMULA_START = /^[=+\-@]/;

/* ------------------------------------------------------------------ */
/* Setup                                                                */
/* ------------------------------------------------------------------ */

/** Run once from the editor: authorizes the script and starts the 5 minute check. */
function installImportTrigger() {
  removeImportTrigger();
  ScriptApp.newTrigger('runTestSetImport')
      .timeBased()
      .everyMinutes(CONFIG.TRIGGER_MINUTES)
      .create();
  const folder = DriveApp.getFolderById(CONFIG.INBOX_FOLDER_ID);
  const book = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const log = SpreadsheetApp.openById(CONFIG.LOG_SPREADSHEET_ID);
  console.log('Checking "' + folder.getName() + '" every ' + CONFIG.TRIGGER_MINUTES +
      ' minutes. Writing to "' + book.getName() + '". Logging to "' + log.getName() + '".');
}

/** Stops the automatic check. */
function removeImportTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (trigger) {
    if (trigger.getHandlerFunction() === 'runTestSetImport') ScriptApp.deleteTrigger(trigger);
  });
}

/**
 * Safe to run any time: times that show as long numbers
 * (like 0.0011527) instead of 1:39.6 get their time format back, on every
 * tab. Only the number format changes; the times themselves stay the same.
 * Safe to run any time.
 */
function repairTimeFormats() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(60000)) throw new Error('The importer is busy. Try again in a minute.');
  try {
    const book = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const tz = book.getSpreadsheetTimeZone();
    const style = { timeFormats: Object.create(null), secondsFormats: Object.create(null) };
    const results = [];
    book.getSheets().forEach(function (sheet) {
      const layout = nameLayout_(sheet, tz);
      if (!layout) return;
      const fixed = fixTimeFormats_(style, sheet, layout);
      if (fixed.length === 0) return;
      results.push({
        tab: sheet.getName(), written: fixed.length, status: 'OK',
        detail: 'Shown as times again: ' + fixed.join(', '),
      });
    });
    if (results.length === 0) results.push({ status: 'OK', detail: 'Every time already shows as a time' });
    appendLog_(results.map(function (r) { return logRow_('repairTimeFormats', r); }));
    console.log(results.map(function (r) { return (r.tab ? r.tab + ': ' : '') + r.detail; }).join('\n'));
  } finally {
    lock.releaseLock();
  }
}

/* ------------------------------------------------------------------ */
/* Main                                                                 */
/* ------------------------------------------------------------------ */

/** Trigger handler. Safe to run by hand too. */
function runTestSetImport() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  try {
    const props = PropertiesService.getScriptProperties();
    const pending = listPendingFiles_(props);
    if (pending.length === 0 && readPendingSorts_(props).length === 0) return;

    const run = {
      book: SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID), style: null, started: Date.now(),
      toSort: Object.create(null),
    };
    const logRows = [];
    const finished = [];
    for (let i = 0; i < pending.length; i++) {
      // Files left when time runs short wait for the next run.
      if (finished.length && Date.now() - run.started > CONFIG.TIME_BUDGET_MS) break;
      const file = pending[i];
      let results;
      try {
        results = importFile_(run, file);
      } catch (err) {
        results = [{ status: 'ERROR', detail: errorText_(err) }];
      }
      results.forEach(function (result) { logRows.push(logRow_(file.getName(), result)); });
      finished.push(file);
    }
    if (run.style) {
      logRows.push(logRow_('(colors used)', { status: 'INFO', detail: describeStyle_(run.style) }));
    }

    // Remember which tabs need sorting before anything else, so a sort is
    // never lost, even if this run stops early.
    const toSort = Object.keys(run.toSort);
    if (toSort.length) savePendingSorts_(props, readPendingSorts_(props).concat(toSort));

    // Log first, then mark done. If logging fails the files are retried,
    // which is safe because a rerun finds the same date column and names.
    appendLog_(logRows);
    const stamp = new Date().toISOString();
    finished.forEach(function (file) {
      props.setProperty(CONFIG.DONE_PREFIX + file.getId(), stamp);
    });

    // Sort the tabs this run (or an earlier one that ran out of time) changed.
    appendLog_(sortPendingTabs_(run, props));
  } finally {
    lock.releaseLock();
  }
}

function listPendingFiles_(props) {
  const files = [];
  const iterator = DriveApp.getFolderById(CONFIG.INBOX_FOLDER_ID).getFiles();
  while (iterator.hasNext()) {
    const file = iterator.next();
    if (file.isTrashed() || !isCsvFile_(file)) continue;
    if (props.getProperty(CONFIG.DONE_PREFIX + file.getId())) continue;
    files.push(file);
  }
  files.sort(function (a, b) {
    return a.getDateCreated().getTime() - b.getDateCreated().getTime();
  });
  return files.slice(0, CONFIG.MAX_FILES_PER_RUN);
}

function isCsvFile_(file) {
  const type = file.getMimeType();
  return type === 'text/csv' || (type === 'text/plain' && /\.csv$/i.test(file.getName()));
}

function importFile_(run, file) {
  const owner = ownerEmail_(file);
  if (owner !== CONFIG.OWNER_EMAIL) {
    return [{ status: 'SKIPPED', detail: 'File owner is "' + owner + '", expected ' + CONFIG.OWNER_EMAIL }];
  }
  if (file.getSize() > CONFIG.MAX_FILE_BYTES) {
    return [{ status: 'SKIPPED', detail: 'File is over ' + CONFIG.MAX_FILE_BYTES + ' bytes' }];
  }
  const text = file.getBlob().getDataAsString('UTF-8').replace(/^﻿/, '');
  const rows = Utilities.parseCsv(text);

  if (rows.length && headerIs_(rows[0], CONFIG.RENAME_HEADER)) {
    const renames = parseRenameRows_(rows);
    return withErrors_(applyRenames_(run.book, renames.renames), renames.errors);
  }
  if (rows.length && headerIs_(rows[0], CONFIG.SYNC_HEADER)) {
    const syncs = parseSyncRows_(rows);
    syncs.syncs.forEach(function (s) { markForSort_(run, masterTabFor_(run.book, s.tab)); });
    return withErrors_(applySyncs_(run.book, syncs.syncs, styleFor_(run)), syncs.errors);
  }
  if (rows.length && headerIs_(rows[0], CONFIG.FIX_HEADER)) {
    const fixes = parseFixRows_(rows);
    fixes.actions.forEach(function (a) {
      if (a.fix === 'row' || a.fix === 'column') markForSort_(run, a.tab);
      else if (a.fix === 'master') markForSort_(run, masterTabFor_(run.book, a.tab));
    });
    const fixed = runFixes_(run.book, fixes.actions, styleFor_(run),
        { deadline: run.started + CONFIG.TIME_BUDGET_MS });
    return withErrors_(fixed, fixes.errors);
  }

  const parsed = parseImportRows_(rows);
  const results = parsed.groups.map(function (group) {
    markForSort_(run, group.tab);
    markForSort_(run, masterTabFor_(run.book, group.tab));
    try {
      return applyGroup_(run.book, group, styleFor_(run));
    } catch (err) {
      return { tab: group.tab, date: group.date, status: 'ERROR', detail: errorText_(err) };
    }
  });
  return withErrors_(results, parsed.errors);
}

function withErrors_(results, errors) {
  if (errors.length) {
    results.push({ status: results.length ? 'CHECK' : 'ERROR', detail: errors.join(' | ') });
  }
  return results;
}

function ownerEmail_(file) {
  try {
    const owner = file.getOwner();
    return owner ? String(owner.getEmail()).trim().toLowerCase() : '';
  } catch (err) {
    return '';
  }
}

function styleFor_(run) {
  if (!run.style) run.style = buildStyle_(run.book);
  return run.style;
}

/* ------------------------------------------------------------------ */
/* Sorting by Best                                                      */
/* ------------------------------------------------------------------ */

/** Notes that a tab was changed by this run and should be sorted. */
function markForSort_(run, tabName) {
  if (!tabName) return;
  const sheet = findSheet_(run.book, tabName);
  if (sheet) run.toSort[sheet.getName()] = true;
}

/** The MASTER tab a stroke tab copies into, or ''. */
function masterTabFor_(book, tabName) {
  const sheet = tabName ? findSheet_(book, tabName) : null;
  const link = sheet ? CONFIG.MASTER_TABS[sheet.getName()] : null;
  return link ? link.master : '';
}

function readPendingSorts_(props) {
  let list = [];
  try {
    list = JSON.parse(props.getProperty(CONFIG.SORT_PENDING_KEY) || '[]');
  } catch (err) {
    list = [];
  }
  return Array.isArray(list) ? list.filter(function (t) { return typeof t === 'string' && t; }) : [];
}

function savePendingSorts_(props, list) {
  const unique = [];
  list.forEach(function (t) { if (unique.indexOf(t) === -1) unique.push(t); });
  props.setProperty(CONFIG.SORT_PENDING_KEY, JSON.stringify(unique));
}

/**
 * Sorts every tab waiting to be sorted, while time allows. A tab leaves the
 * waiting list once it is sorted (or cannot be); one cut short by time
 * stays on it for the next run. Returns log rows.
 */
function sortPendingTabs_(run, props) {
  const rows = [];
  let waiting = readPendingSorts_(props);
  if (waiting.length === 0) return rows;
  const deadline = run.started + CONFIG.SORT_BUDGET_MS;
  const tz = run.book.getSpreadsheetTimeZone();
  SpreadsheetApp.flush();
  const todo = waiting.slice();
  for (let i = 0; i < todo.length; i++) {
    if (Date.now() > deadline) {
      rows.push(logRow_('(sort)', {
        status: 'INFO', detail: 'Out of time; sorting ' + todo.slice(i).join(', ') + ' finishes on the next run',
      }));
      break;
    }
    let result;
    try {
      result = sortTab_(run.book, todo[i], tz, deadline);
    } catch (err) {
      result = { tab: todo[i], status: 'ERROR', detail: 'Sort stopped: ' + errorText_(err) };
    }
    rows.push(logRow_('(sort)', result));
    if (!result.unfinished) {
      waiting = waiting.filter(function (t) { return t !== todo[i]; });
      savePendingSorts_(props, waiting);
    }
  }
  return rows;
}

/** Sorts one tab's current swimmers and Past Swimmers, each fastest first. */
function sortTab_(book, tabName, tz, deadline) {
  const out = fixResult_(tabName, '');
  const sheet = findSheet_(book, tabName);
  if (!sheet) return fail_(out, 'Not sorted: no tab named "' + tabName + '"');
  out.tab = sheet.getName();
  const layout = nameLayout_(sheet, tz);
  if (!layout) return check_(out, 'Not sorted: the Name column could not be found');
  const keyCol = sortColumn_(sheet, layout);
  if (!keyCol) return check_(out, 'Not sorted: no Best AVE column');
  const keyLabel = layout.kind === 'master' ? String(sheet.getRange(2, keyCol).getDisplayValues()[0][0]).trim() : 'Best';

  const lastRow = sheet.getLastRow();
  const names = sheet.getRange(1, layout.nameCol, lastRow, 1).getValues();
  const index = buildNameIndex_(names, layout.firstRow);
  const blocks = [{ label: 'current swimmers', start: layout.firstRow, end: (index.keyRow || index.pastRow || lastRow + 1) - 1 }];
  if (index.pastRow) blocks.push({ label: 'Past Swimmers', start: index.pastRow + 1, end: lastRow });

  const parts = [];
  let moved = 0;
  for (let b = 0; b < blocks.length; b++) {
    const block = blocks[b];
    // Stop at the last named row, so rows below the list never move.
    while (block.end >= block.start && normName_(names[block.end - 1][0]) === '') block.end--;
    if (block.end <= block.start) continue;
    const r = sortBlock_(sheet, layout, keyCol, block, deadline);
    moved += r.moves;
    if (r.skipped) {
      out.status = 'CHECK';
      parts.push(block.label + ' not sorted (' + r.skipped + ')');
    } else {
      parts.push(block.label + ': ' + (r.moves ? r.moves + ' moved' : 'already in order'));
    }
    if (r.unfinished) {
      out.unfinished = true;
      parts.push('out of time, finishes on the next run');
      break;
    }
  }
  out.written = moved;
  out.detail = 'Sorted by ' + keyLabel + ', fastest first. ' + (parts.length ? parts.join('; ') : 'Nothing to sort');
  return out;
}

function check_(result, message) {
  result.status = 'CHECK';
  result.detail = message;
  return result;
}

/** Column to sort by: Best on stroke tabs, Best AVE (or AVE) on MASTER tabs. */
function sortColumn_(sheet, layout) {
  if (layout.kind !== 'master') return layout.bestCols[0];
  const labels = sheet.getRange(1, 1, 2, layout.firstDateCol - 1).getDisplayValues();
  for (let i = 0; i < CONFIG.MASTER_SORT_LABELS.length; i++) {
    for (let r = 1; r >= 0; r--) {
      for (let j = 0; j < layout.bestCols.length; j++) {
        const c = layout.bestCols[j];
        if (normName_(labels[r][c - 1]) === CONFIG.MASTER_SORT_LABELS[i]) return c;
      }
    }
  }
  return 0;
}

/**
 * Puts the rows start..end in Best order with as few row moves as
 * possible: rows already in the right order relative to each other stay,
 * the rest are moved in beside the swimmer that should come before them.
 * A row without a swimmer name stops the sort of that part.
 */
function sortBlock_(sheet, layout, keyCol, block, deadline) {
  const n = block.end - block.start + 1;
  const names = sheet.getRange(block.start, layout.nameCol, n, 1).getValues();
  const shown = sheet.getRange(block.start, keyCol, n, 1).getDisplayValues();
  const items = [];
  for (let i = 0; i < n; i++) {
    if (!isSwimmerKey_(normName_(names[i][0]))) {
      return { moves: 0, skipped: 'row ' + (block.start + i) + ' is not a swimmer' };
    }
    items.push({ id: i, secs: parseTime_(shown[i][0]) });
  }
  const desired = items.slice().sort(function (a, b) {
    if ((a.secs === null) !== (b.secs === null)) return a.secs === null ? 1 : -1;
    if (a.secs !== null && a.secs !== b.secs) return a.secs - b.secs;
    return a.id - b.id;
  });
  const rank = [];
  desired.forEach(function (item, k) { rank[item.id] = k; });

  const cur = items.map(function (item) { return item.id; });
  const keep = keepInOrder_(cur.map(function (id) { return rank[id]; }));
  const settled = [];
  cur.forEach(function (id, p) { if (keep[p]) settled[id] = true; });

  let moves = 0;
  for (let k = 0; k < n; k++) {
    const id = desired[k].id;
    if (settled[id]) continue;
    if (Date.now() > deadline) return { moves: moves, unfinished: true };
    const p = cur.indexOf(id);
    cur.splice(p, 1);
    const q = k === 0 ? 0 : cur.indexOf(desired[k - 1].id) + 1;
    if (q !== p) {
      const dest = q < p ? block.start + q : block.start + q + 1;
      sheet.moveRows(sheet.getRange((block.start + p) + ':' + (block.start + p)), dest);
      moves++;
    }
    cur.splice(q, 0, id);
    settled[id] = true;
  }
  return { moves: moves };
}

/** Marks the positions of a longest increasing run in ranks (they stay put). */
function keepInOrder_(ranks) {
  const tails = [];
  const tailAt = [];
  const prev = [];
  for (let i = 0; i < ranks.length; i++) {
    let lo = 0;
    let hi = tails.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (tails[mid] < ranks[i]) lo = mid + 1;
      else hi = mid;
    }
    tails[lo] = ranks[i];
    tailAt[lo] = i;
    prev[i] = lo > 0 ? tailAt[lo - 1] : -1;
  }
  const keep = ranks.map(function () { return false; });
  let k = tails.length ? tailAt[tails.length - 1] : -1;
  while (k >= 0) {
    keep[k] = true;
    k = prev[k];
  }
  return keep;
}

/* ------------------------------------------------------------------ */
/* Writing one tab and date                                             */
/* ------------------------------------------------------------------ */

function applyGroup_(book, group, style) {
  const result = {
    tab: group.tab, date: group.date, column: '', written: 0,
    added: [], unmatched: [], staleBest: [], status: 'OK', detail: '',
  };
  const notes = [];

  const sheet = findSheet_(book, group.tab);
  if (!sheet) return fail_(result, 'No tab named "' + group.tab + '"');
  result.tab = sheet.getName();

  const tz = book.getSpreadsheetTimeZone();
  const layout = nameLayout_(sheet, tz);
  if (!layout || layout.kind !== 'test') {
    return fail_(result, 'Not a test set tab (A1 must be Best and B1 must be Name)');
  }
  const header = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 2)).getValues()[0];
  const empty = emptyFillFor_(style, sheet, layout);
  const emptyBest = emptyBestFillFor_(style, sheet, layout);

  // 1. Find or make the date column.
  const place = locateDateColumn_(header, group.date, tz);
  const col = place.col;
  if (place.mode === 'append' && col <= sheet.getLastColumn()) {
    const below = sheet.getRange(1, col, Math.max(sheet.getLastRow(), 1), 1).getDisplayValues();
    if (below.some(function (r) { return String(r[0]).trim() !== ''; })) {
      return fail_(result, 'Column ' + columnLetter_(col) + ' is not empty, so nothing was written');
    }
  }
  if (place.mode === 'insert') {
    sheet.insertColumnAfter(place.after);
    notes.push('Inserted column ' + columnLetter_(col) + ' in date order');
  } else if (place.mode === 'append' && col > sheet.getMaxColumns()) {
    sheet.insertColumnAfter(sheet.getMaxColumns());
  }
  if (place.mode !== 'existing') {
    let source = 0;
    if (place.mode === 'insert') source = place.after >= 3 ? place.after : col + 1;
    else if (place.lastDateCol >= 3) source = place.lastDateCol;
    const maxRows = sheet.getMaxRows();
    if (source) {
      sheet.getRange(1, source, maxRows, 1).copyTo(
          sheet.getRange(1, col, maxRows, 1), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      sheet.setColumnWidth(col, sheet.getColumnWidth(source));
    }
    sheet.getRange(1, col)
        .setValue(Utilities.parseDate(group.date, tz, 'yyyy-MM-dd'))
        .setNumberFormat('M/d/yyyy');
    paintColumn_(sheet, layout, col, empty, null);
    layout.lastDateCol = place.mode === 'append' ? col : layout.lastDateCol + 1;
  }
  result.column = columnLetter_(col);

  // 2. Write swimmers already on the tab, colored against their earlier times.
  const lastRow = Math.max(sheet.getLastRow(), 1);
  const index = buildNameIndex_(sheet.getRange(1, 2, lastRow, 1).getValues(), 2);
  const current = sheet.getRange(1, col, lastRow, 1).getValues();
  const earlier = col > 3 ? sheet.getRange(1, 3, lastRow, col - 3).getValues() : null;
  const replaced = [];
  const toAdd = [];
  group.entries.forEach(function (entry) {
    const row = index.rows[normName_(entry.name)];
    if (row) {
      const value = cellValue_(entry);
      const old = current[row - 1][0];
      result.written++;
      if (sameValue_(old, value)) return;
      if (old !== '' && old !== null) {
        replaced.push(entry.name + ' ' + (isDate_(old) ? '(a time shown as a date)' : old) + ' to ' + value);
      }
      const kind = classifyCell_(value, earlier ? fastest_(earlier[row - 1]) : null);
      sheet.getRange(row, col).setValue(value).setBackground(style.colors[kind]);
    } else if (entry.isNew) {
      toAdd.push(entry);
    } else {
      result.unmatched.push(entry.name);
    }
  });

  // 3. Add new swimmers at the end of the current group, in their group color.
  toAdd.forEach(function (entry) {
    const groupKey = groupFor_(style, entry.name);
    const row = insertSwimmerRow_(sheet, layout, entry.name, groupKey, style, empty, emptyBest);
    const value = cellValue_(entry);
    sheet.getRange(row, col).setValue(value).setBackground(style.colors[classifyCell_(value, null)]);
    result.added.push(entry.name);
    result.written++;
    if (!groupKey) notes.push('No group color found for ' + entry.name);
  });

  // Times here are seconds. A cell formatted as a duration (like [h]:mm:ss)
  // would show 107.2 as 2572:48:00, so give it the tab's plain number format.
  const asSeconds = fixSecondsColumn_(style, sheet, layout, col);
  if (asSeconds.length) notes.push('Shown as seconds: ' + asSeconds.join(', '));

  // 4. Best: formulas get their range extended; typed Bests change only for a faster time.
  if (place.mode === 'append' && place.lastDateCol >= 3) {
    const extended = extendStrokeBest_(sheet, columnLetter_(place.lastDateCol), columnLetter_(col));
    if (extended) notes.push('Best formula extended to column ' + columnLetter_(col) + ' on ' + extended + ' rows');
  }
  updateStrokeBests_(sheet, layout, group.entries, notes);

  // 5. Flag swimmers whose Best does not show the new time (DQs never count).
  SpreadsheetApp.flush();
  const finalRows = Math.max(sheet.getLastRow(), 1);
  const finalIndex = buildNameIndex_(sheet.getRange(1, 2, finalRows, 1).getValues(), 2);
  const best = sheet.getRange(1, 1, finalRows, 1).getDisplayValues();
  group.entries.forEach(function (entry) {
    if (entry.dq) return;
    const row = finalIndex.rows[normName_(entry.name)];
    if (!row) return;
    const shown = parseTime_(best[row - 1][0]);
    if (shown === null || shown > entry.seconds + 0.05) result.staleBest.push(entry.name);
  });
  if (replaced.length) notes.push('Replaced: ' + replaced.join('; '));

  // 6. Copy the column to the Kick or Swim MASTER.
  try {
    const master = syncMasterColumn_(book, sheet, col, group.date,
        group.entries.map(function (e) { return e.name; }), style);
    if (master) {
      notes.push(describeMaster_(master));
      if (master.error || master.notOnMaster.length || master.staleBest.length) result.status = 'CHECK';
    }
  } catch (err) {
    notes.push('MASTER not updated: ' + errorText_(err));
    result.status = 'CHECK';
  }

  if (result.unmatched.length || result.staleBest.length) result.status = 'CHECK';
  result.detail = notes.join(' | ');
  return result;
}

function fail_(result, message) {
  result.status = 'ERROR';
  result.detail = message;
  return result;
}

function sameValue_(a, b) {
  if (typeof a === 'number' && typeof b === 'number') return Math.abs(a - b) < 1e-9;
  return a !== '' && a !== null && String(a).trim() === String(b).trim();
}

function findSheet_(book, tabName) {
  const exact = book.getSheetByName(tabName);
  if (exact) return exact;
  const want = normName_(tabName);
  const matches = book.getSheets().filter(function (s) { return normName_(s.getName()) === want; });
  return matches.length === 1 ? matches[0] : null;
}

function extendStrokeBest_(sheet, from, to) {
  if (sheet.getLastRow() < 2) return 0;
  const formulas = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getFormulas();
  let extended = 0;
  formulas.forEach(function (r, i) {
    if (!r[0]) return;
    const next = extendRowRanges_(r[0], i + 2, from, to);
    if (next !== r[0]) {
      sheet.getRange(i + 2, 1).setFormula(next);
      extended++;
    }
  });
  return extended;
}

/**
 * A typed Best (column A) takes a new time only when it is faster, or when
 * Best is empty. Best formulas are left to recalculate.
 */
function updateStrokeBests_(sheet, layout, entries, notes) {
  const lastRow = sheet.getLastRow();
  const names = sheet.getRange(1, layout.nameCol, lastRow, 1).getValues();
  const index = buildNameIndex_(names, layout.firstRow);
  const bestRange = sheet.getRange(1, 1, lastRow, 1);
  const shown = bestRange.getDisplayValues();
  const formulas = bestRange.getFormulas();
  const changed = [];
  entries.forEach(function (entry) {
    if (entry.dq || entry.seconds === null) return;
    const row = index.rows[normName_(entry.name)];
    if (!row || formulas[row - 1][0]) return;
    const now = parseTime_(shown[row - 1][0]);
    if (now !== null && entry.seconds >= now - 0.05) return;
    const ref = now === null ? filledRowAbove_(sheet, 1, row - 1, layout.firstRow, names, null) : 0;
    writeBestCell_(sheet, row, 1, entry.seconds, ref);
    changed.push(entry.name);
  });
  if (changed.length) notes.push('New Best for ' + changed.join(', '));
}

/* ------------------------------------------------------------------ */
/* Rows, columns and cells                                              */
/* ------------------------------------------------------------------ */

/**
 * Where names, Best and dates live on a tab. Test set tabs: Best in A,
 * names in B, dates from C. MASTER tabs: names in A from row 3, Best
 * columns until the first date in row 1. Anything else returns null.
 */
function nameLayout_(sheet, tz) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 2) return null;
  const top = sheet.getRange(1, 1, 2, lastCol).getValues();
  if (normName_(top[0][0]) === 'best' && normName_(top[0][1]) === 'name') {
    return {
      kind: 'test', nameCol: 2, firstRow: 2, bestCols: [1], firstDateCol: 3,
      lastDateCol: lastFilledCol_(top[0], null, 3),
    };
  }
  if (normName_(top[1][0]) === 'name') {
    const firstDateCol = firstDateColumn_(top[0], tz);
    if (!firstDateCol) return null;
    const bestCols = [];
    for (let c = 2; c < firstDateCol; c++) bestCols.push(c);
    return {
      kind: 'master', nameCol: 1, firstRow: 3, bestCols: bestCols, firstDateCol: firstDateCol,
      lastDateCol: lastFilledCol_(top[0], top[1], firstDateCol),
    };
  }
  return null;
}

function lastFilledCol_(row1, row2, from) {
  for (let c = row1.length; c >= from; c--) {
    if (String(row1[c - 1]).trim() !== '' || (row2 && String(row2[c - 1]).trim() !== '')) return c;
  }
  return from - 1;
}

function isSwimmerKey_(key) {
  return !!key && key !== CONFIG.PAST_SWIMMERS_LABEL && CONFIG.KEY_ROW_LABELS.indexOf(key) === -1;
}

/** Nearest swimmer row at or above fromRow, skipping names in skip. */
function swimmerRowAbove_(names, fromRow, firstRow, skip) {
  for (let r = Math.min(fromRow, names.length); r >= firstRow; r--) {
    const key = normName_(names[r - 1][0]);
    if (isSwimmerKey_(key) && !(skip && skip[key])) return r;
  }
  return 0;
}

/** Nearest swimmer row at or above fromRow with something in column col. */
function filledRowAbove_(sheet, col, fromRow, firstRow, names, skip) {
  if (fromRow < firstRow) return 0;
  const shown = sheet.getRange(1, col, fromRow, 1).getDisplayValues();
  for (let r = fromRow; r >= firstRow; r--) {
    const key = normName_(names[r - 1] ? names[r - 1][0] : '');
    if (!isSwimmerKey_(key) || (skip && skip[key])) continue;
    if (String(shown[r - 1][0]).trim() !== '') return r;
  }
  return 0;
}

/**
 * Adds a swimmer row with the other current swimmers: above the color key
 * on MASTER tabs, above Past Swimmers on test set tabs. Returns its row.
 */
function insertSwimmerRow_(sheet, layout, name, groupKey, style, empty, emptyBest) {
  const names = sheet.getRange(1, layout.nameCol, Math.max(sheet.getLastRow(), 1), 1).getValues();
  const index = buildNameIndex_(names, layout.firstRow);
  let row = index.keyRow || index.pastRow;
  if (row) {
    sheet.insertRowBefore(row);
  } else {
    row = sheet.getLastRow() + 1;
    if (row > sheet.getMaxRows()) sheet.insertRowAfter(sheet.getMaxRows());
  }
  const ref = swimmerRowAbove_(names, row - 1, layout.firstRow, null);
  if (ref) styleRowLike_(sheet, layout, row, ref, empty, emptyBest, names, null, style);
  sheet.getRange(row, layout.nameCol).setValue(name)
      .setBackground(groupKey ? groupFillFor_(style, groupKey, sheet.getName()) : null);
  return row;
}

/**
 * Gives a row the look and height of swimmer row ref: same formats, Best
 * formulas (like Best AVE) copied, empty cells in the tab's gray, and a
 * filled Best cell looking like the nearest filled Best above it. Cells that
 * already hold something keep their number format, so a time stays a time.
 * names: the name column (rows above row are read); skip: names to pass over.
 */
function styleRowLike_(sheet, layout, row, ref, empty, emptyBest, names, skip, style) {
  const maxCols = sheet.getMaxColumns();
  const whole = sheet.getRange(row, 1, 1, maxCols);
  const before = whole.getValues()[0];
  const beforeShown = whole.getDisplayValues()[0];
  const kept = whole.getNumberFormats()[0];
  sheet.getRange(ref, 1, 1, maxCols).copyTo(whole, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  if (before.some(function (v) { return v !== '' && v !== null; })) {
    const pasted = whole.getNumberFormats()[0];
    whole.setNumberFormats([pasted.map(function (format, j) {
      const v = before[j];
      if (v === '' || v === null) return format;
      if (isTimeColumn_(layout, j + 1) && isLostTime_(v) && !/:/.test(beforeShown[j])) {
        return timeFormatFor_(style, sheet, layout);
      }
      return kept[j];
    })]);
  }
  sheet.setRowHeightsForced(row, 1, sheet.getRowHeight(ref));
  const width = layout.lastDateCol - layout.firstDateCol + 1;
  if (width > 0) sheet.getRange(row, layout.firstDateCol, 1, width).setBackground(empty);
  const lead = layout.firstDateCol - 1;
  const refFormulas = sheet.getRange(ref, 1, 1, lead).getFormulas()[0];
  const own = sheet.getRange(row, 1, 1, lead);
  const ownFormulas = own.getFormulas()[0];
  const ownShown = own.getDisplayValues()[0];
  layout.bestCols.forEach(function (c) {
    if (refFormulas[c - 1]) {
      sheet.getRange(ref, c).copyTo(sheet.getRange(row, c), SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
    } else if (ownFormulas[c - 1]) {
      return;
    } else if (String(ownShown[c - 1]).trim() === '') {
      sheet.getRange(row, c).setBackground(emptyBest);
    } else {
      const look = filledRowAbove_(sheet, c, row - 1, layout.firstRow, names, skip);
      if (look) {
        sheet.getRange(look, c).copyTo(sheet.getRange(row, c), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      }
    }
  });
}

/**
 * Sets the fill of one date column for swimmer rows: empty cells get the
 * tab's gray; filled cells get colorFor(row, key, text), or keep their fill
 * when it returns undefined. Past Swimmers and color key rows are untouched.
 */
function paintColumn_(sheet, layout, col, empty, colorFor) {
  const n = sheet.getLastRow() - layout.firstRow + 1;
  if (n < 1) return;
  const names = sheet.getRange(layout.firstRow, layout.nameCol, n, 1).getValues();
  const range = sheet.getRange(layout.firstRow, col, n, 1);
  const shown = range.getDisplayValues();
  const fills = range.getBackgrounds();
  range.setBackgrounds(fills.map(function (fill, i) {
    const key = normName_(names[i][0]);
    if (!isSwimmerKey_(key)) return [fill[0]];
    const text = String(shown[i][0]).trim();
    if (text === '') return [empty];
    const color = colorFor ? colorFor(layout.firstRow + i, key, text) : undefined;
    return [color === undefined ? fill[0] : color];
  }));
}

/** Columns that hold times stored as part of a day: Best on test set tabs, Best and dates on MASTER. */
function isTimeColumn_(layout, col) {
  return layout.kind === 'master' ? col >= 2 && col <= layout.lastDateCol : col === 1;
}

/** A time stored as part of a day (1:39.6 is 0.00115) but shown as a plain number. */
function isLostTime_(value) {
  return typeof value === 'number' && value > 0 && value < CONFIG.LOST_TIME_MAX_DAYS;
}

/** The number format this tab already shows times in, like [m]:ss.0. */
function timeFormatFor_(style, sheet, layout) {
  if (!style.timeFormats) style.timeFormats = Object.create(null);
  const name = sheet.getName();
  if (!(name in style.timeFormats)) {
    const counts = Object.create(null);
    const lastRow = sheet.getLastRow();
    const from = layout.kind === 'master' ? 2 : 1;
    const to = layout.kind === 'master' ? layout.lastDateCol : 1;
    if (lastRow >= layout.firstRow && to >= from) {
      const block = sheet.getRange(layout.firstRow, from, lastRow - layout.firstRow + 1, to - from + 1);
      const values = block.getValues();
      const formats = block.getNumberFormats();
      values.forEach(function (row, i) {
        row.forEach(function (v, j) {
          const f = String(formats[i][j]);
          if (isDate_(v) && /ss/.test(f)) counts[f] = (counts[f] || 0) + 1;
        });
      });
    }
    style.timeFormats[name] = modeKey_(counts) || CONFIG.MASTER_TIME_FORMAT;
  }
  return style.timeFormats[name];
}

/**
 * Finds times shown as something that is not a time and fixes how they are
 * shown (the stored times never change). Returns the cells it fixed.
 *   MASTER times and every Best are stored as part of a day: one showing as
 *   a long number (0.00115) or a date gets the tab's time format.
 *   Test set times are stored as seconds: one showing as a date or a huge
 *   duration gets the plain number format the tab's other times use.
 *   A time someone typed as 1:05.2 is left alone.
 */
function fixTimeFormats_(style, sheet, layout) {
  const fixed = [];
  const lastRow = sheet.getLastRow();
  if (lastRow < layout.firstRow || layout.lastDateCol < 1) return fixed;
  const block = sheet.getRange(layout.firstRow, 1, lastRow - layout.firstRow + 1, layout.lastDateCol);
  const values = block.getValues();
  const formats = block.getNumberFormats();
  const shown = block.getDisplayValues();
  values.forEach(function (row, i) {
    row.forEach(function (v, j) {
      const col = j + 1;
      const format = String(formats[i][j]);
      let want = '';
      if (col === layout.nameCol) return;
      if (isTimeColumn_(layout, col)) {
        // Only cells that do not already read like a time (no colon shown).
        const looksWrong = !/:/.test(shown[i][j]);
        const shownAsDate = isDate_(v) && !/ss/.test(format) && Math.abs(serialDays_(v)) < 1;
        if (looksWrong && (isLostTime_(v) || shownAsDate)) want = timeFormatFor_(style, sheet, layout);
      } else if (layout.kind === 'test' && col >= layout.firstDateCol && isDate_(v) && serialDays_(v) >= 2) {
        want = secondsFormatFor_(style, sheet, layout);
      }
      if (!want || want === format) return;
      sheet.getRange(layout.firstRow + i, col).setNumberFormat(want);
      fixed.push(columnLetter_(col) + (layout.firstRow + i));
    });
  });
  return fixed;
}

/**
 * Test set times are seconds. Any cell in this column holding a time but
 * formatted as a duration or date (it shows 107.2 as 2572:48:00) gets the
 * plain number format the tab's other times use. Returns the cells fixed.
 */
function fixSecondsColumn_(style, sheet, layout, col) {
  const fixed = [];
  const lastRow = sheet.getLastRow();
  if (lastRow < layout.firstRow) return fixed;
  const values = sheet.getRange(layout.firstRow, col, lastRow - layout.firstRow + 1, 1).getValues();
  values.forEach(function (row, i) {
    const v = row[0];
    if (!isDate_(v) || serialDays_(v) < 2) return;
    const format = secondsFormatFor_(style, sheet, layout) || CONFIG.SECONDS_FORMAT;
    sheet.getRange(layout.firstRow + i, col).setNumberFormat(format);
    fixed.push(columnLetter_(col) + (layout.firstRow + i));
  });
  return fixed;
}

/** Days since the sheet's day zero (12/30/1899), give or take the time zone. */
function serialDays_(date) {
  return (date.getTime() - Date.UTC(1899, 11, 30)) / 86400000;
}

/** The number format a test set tab's times (plain seconds) use, or '' if it has none. */
function secondsFormatFor_(style, sheet, layout) {
  if (!style.secondsFormats) style.secondsFormats = Object.create(null);
  const name = sheet.getName();
  if (!(name in style.secondsFormats)) {
    const counts = Object.create(null);
    const lastRow = sheet.getLastRow();
    const width = layout.lastDateCol - layout.firstDateCol + 1;
    if (lastRow >= layout.firstRow && width > 0) {
      const block = sheet.getRange(layout.firstRow, layout.firstDateCol, lastRow - layout.firstRow + 1, width);
      const values = block.getValues();
      const formats = block.getNumberFormats();
      values.forEach(function (row, i) {
        row.forEach(function (v, j) {
          if (typeof v === 'number' && v >= CONFIG.MIN_SECONDS) {
            counts[formats[i][j]] = (counts[formats[i][j]] || 0) + 1;
          }
        });
      });
    }
    style.secondsFormats[name] = modeKey_(counts);
  }
  return style.secondsFormats[name];
}

/**
 * Writes a Best time the way the column already stores them: a duration,
 * plain seconds or text, judged from ref's cell (or this cell's own value).
 */
function writeBestCell_(sheet, row, col, seconds, ref) {
  const cell = sheet.getRange(row, col);
  let sample = cell.getValue();
  if (ref) {
    const refCell = sheet.getRange(ref, col);
    refCell.copyTo(cell, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    sample = refCell.getValue();
  }
  if (isDate_(sample)) {
    cell.setValue(seconds / 86400);
  } else if (typeof sample === 'number' && sample !== 0) {
    cell.setValue(seconds);
  } else if (typeof sample === 'string' && sample.trim() !== '') {
    cell.setValue(formatTime_(seconds));
  } else {
    cell.setValue(formatTime_(seconds));
  }
}

/* ------------------------------------------------------------------ */
/* MASTER tabs                                                          */
/* ------------------------------------------------------------------ */

/**
 * Copies one stroke tab column into its MASTER tab.
 * onlyNames: swimmers to write even over an existing MASTER value (an
 * import), or null to fill only empty MASTER cells (a sync). A MASTER column
 * created here gets every time in the stroke column either way.
 * Returns null when the tab has no MASTER.
 */
function syncMasterColumn_(book, strokeSheet, strokeCol, iso, onlyNames, style) {
  const link = CONFIG.MASTER_TABS[strokeSheet.getName()];
  if (!link) return null;
  const out = {
    master: link.master, column: '', created: false, written: 0, kept: 0,
    added: [], notOnMaster: [], staleBest: [], notes: [], error: '',
  };
  const master = book.getSheetByName(link.master);
  if (!master) {
    out.error = 'no tab named ' + link.master;
    return out;
  }
  const tz = book.getSpreadsheetTimeZone();
  const layout = nameLayout_(master, tz);
  if (!layout || layout.kind !== 'master') {
    out.error = 'A2 should say Name and row 1 should hold dates';
    return out;
  }
  const width = master.getLastColumn();
  const dates = master.getRange(1, 1, 1, width).getValues()[0];
  const labels = master.getRange(2, 1, 1, width).getDisplayValues()[0];
  const firstDateCol = layout.firstDateCol;
  const bestCols = masterBestColumns_(labels, firstDateCol);
  const empty = emptyFillFor_(style, master, layout);
  const emptyBest = emptyBestFillFor_(style, master, layout);
  const timeFormat = timeFormatFor_(style, master, layout);

  // 1. Find or make the MASTER column for this date and stroke.
  const place = locateMasterColumn_(dates, labels, iso, link.label, tz, firstDateCol);
  const col = place.col;
  if (place.mode === 'append' && col <= master.getLastColumn()) {
    const below = master.getRange(1, col, master.getLastRow(), 1).getDisplayValues();
    if (below.some(function (r) { return String(r[0]).trim() !== ''; })) {
      out.error = 'column ' + columnLetter_(col) + ' is not empty, so nothing was written';
      return out;
    }
  }
  if (place.mode !== 'existing') {
    if (place.mode === 'insert') master.insertColumnAfter(place.after);
    else if (col > master.getMaxColumns()) master.insertColumnAfter(master.getMaxColumns());
    const source = place.mode === 'insert'
        ? (place.after >= firstDateCol ? place.after : col + 1)
        : place.lastDateCol;
    const maxRows = master.getMaxRows();
    if (source >= firstDateCol) {
      master.getRange(1, source, maxRows, 1).copyTo(
          master.getRange(1, col, maxRows, 1), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      master.setColumnWidth(col, master.getColumnWidth(source));
    }
    master.getRange(1, col)
        .setValue(Utilities.parseDate(iso, tz, 'yyyy-MM-dd'))
        .setNumberFormat('M/d/yyyy');
    master.getRange(2, col).setValue(link.label);
    paintColumn_(master, layout, col, empty, null);
    layout.lastDateCol = place.mode === 'append' ? col : layout.lastDateCol + 1;
    out.created = true;
  }
  out.column = columnLetter_(col);

  // 2. Times in the stroke column to copy (made to show as seconds first,
  //    so a time is never read as a date).
  const strokeLayout = nameLayout_(strokeSheet, tz);
  if (strokeLayout && strokeLayout.kind === 'test') {
    const fixed = fixSecondsColumn_(style, strokeSheet, strokeLayout, strokeCol);
    if (fixed.length) {
      SpreadsheetApp.flush();
      out.notes.push(strokeSheet.getName() + ' shown as seconds: ' + fixed.join(', '));
    }
  }
  const sLast = strokeSheet.getLastRow();
  const sNames = strokeSheet.getRange(1, 2, sLast, 1).getValues();
  const sValues = strokeSheet.getRange(1, strokeCol, sLast, 1).getValues();
  const sFills = strokeSheet.getRange(1, strokeCol, sLast, 1).getBackgrounds();
  const wanted = onlyNames ? new Set(onlyNames.map(normName_)) : null;
  const items = [];
  for (let r = 2; r <= sLast; r++) {
    const name = String(sNames[r - 1][0] === null ? '' : sNames[r - 1][0]).replace(/\s+/g, ' ').trim();
    const key = normName_(name);
    const value = sValues[r - 1][0];
    if (!isSwimmerKey_(key) || value === '' || value === null) continue;
    const force = !!(wanted && wanted.has(key));
    if (!out.created && wanted && !force) continue;
    if (isDate_(value)) {
      out.notOnMaster.push(name + ' (time on ' + strokeSheet.getName() + ' shows as a date, not copied)');
      continue;
    }
    items.push({ name: name, key: key, value: value, fill: sFills[r - 1][0], force: force });
  }

  // 3. Write them on each swimmer's MASTER row.
  const mLast = master.getLastRow();
  const index = buildNameIndex_(master.getRange(1, 1, mLast, 1).getValues(), 3);
  const current = master.getRange(1, col, mLast, 1).getDisplayValues();
  const toAdd = [];
  const written = [];
  items.forEach(function (item) {
    const row = index.rows[item.key];
    if (!row) {
      const near = nearNames_(item.key, index);
      if (near.length) out.notOnMaster.push(item.name + ' (MASTER has ' + near.join(' / ') + ')');
      else toAdd.push(item);
      return;
    }
    if (String(current[row - 1][0]).trim() !== '' && !item.force) {
      out.kept++;
      return;
    }
    writeMasterCell_(master, row, col, item, masterFill_(master, layout, row, col, item, style), timeFormat);
    written.push(item);
  });

  // 4. Add swimmers MASTER does not have yet, with the current swimmers.
  toAdd.forEach(function (item) {
    const groupKey = groupFor_(style, item.name);
    const row = insertSwimmerRow_(master, layout, item.name, groupKey, style, empty, emptyBest);
    writeMasterCell_(master, row, col, item, masterFill_(master, layout, row, col, item, style), timeFormat);
    written.push(item);
    out.added.push(item.name);
    if (!groupKey) out.notes.push('No group color found for ' + item.name);
  });
  out.written = written.length;

  // 5. Keep MASTER Best formulas covering a new last column.
  if (place.mode === 'append' && place.lastDateCol >= firstDateCol) {
    const rows = extendMasterBest_(master, firstDateCol,
        columnLetter_(place.lastDateCol), columnLetter_(col));
    if (rows) out.notes.push('Best formulas extended on ' + rows + ' rows');
  }

  // 6. Best cells. A new row gets every stroke Best from the stroke tabs.
  //    Formulas recalculate; typed Bests take only a faster time.
  const cache = Object.create(null);
  if (out.added.length) {
    SpreadsheetApp.flush();
    const names = master.getRange(1, 1, master.getLastRow(), 1).getValues();
    const idx = buildNameIndex_(names, layout.firstRow);
    out.added.forEach(function (name) {
      const row = idx.rows[normName_(name)];
      if (row) refreshRowBest_(book, master, layout, row, names, null, emptyBest, cache);
    });
  }
  updateMasterBest_(book, master, layout, link.label, bestCols, written, out, cache);
  return out;
}

/** Stroke tab behind each Best column of a MASTER tab, keyed free, fly, back, breast, im. */
function masterStrokeTabs_(masterName) {
  const out = Object.create(null);
  Object.keys(CONFIG.MASTER_TABS).forEach(function (tab) {
    const link = CONFIG.MASTER_TABS[tab];
    if (link.master === masterName) out[link.label.toLowerCase()] = tab;
  });
  return out;
}

/** Each swimmer's fastest time on a test set tab: its Best cell and every time in the row. */
function strokeBestsFor_(book, tabName, cache) {
  if (cache && cache[tabName]) return cache[tabName];
  const out = Object.create(null);
  const sheet = findSheet_(book, tabName);
  const layout = sheet ? nameLayout_(sheet, book.getSpreadsheetTimeZone()) : null;
  if (layout && layout.kind === 'test') {
    const lastRow = sheet.getLastRow();
    const shown = sheet.getRange(1, 1, lastRow, Math.max(layout.lastDateCol, 2)).getDisplayValues();
    for (let r = layout.firstRow; r <= lastRow; r++) {
      const key = normName_(shown[r - 1][1]);
      if (!isSwimmerKey_(key) || key in out) continue;
      let best = timeFromText_(shown[r - 1][0]);
      for (let c = layout.firstDateCol; c <= layout.lastDateCol; c++) {
        const v = timeFromText_(shown[r - 1][c - 1]);
        if (v !== null && (best === null || v < best)) best = v;
      }
      out[key] = best;
    }
  }
  if (cache) cache[tabName] = out;
  return out;
}

/** Seconds for a time as shown, or null for blanks, DQs, notes and odd values. */
function timeFromText_(text) {
  const t = String(text === null || text === undefined ? '' : text).trim();
  if (!t || /^dq/i.test(t)) return null;
  const v = parseTime_(t);
  return v !== null && v >= CONFIG.MIN_SECONDS && v <= CONFIG.MAX_SECONDS ? v : null;
}

/** MASTER cells copy the stroke tab's fill; without one, they are colored by the rules. */
function masterFill_(master, layout, row, col, item, style) {
  if (!isBlankFill_(item.fill)) return item.fill;
  const text = typeof item.value === 'number' ? '' : String(item.value).trim();
  if (/^dq/i.test(text)) return style.colors.dq;
  const seconds = typeof item.value === 'number' ? item.value : parseTime_(text);
  if (seconds === null) return null;
  return style.colors[classifyCell_(seconds, masterPriorBest_(master, layout, row, col))];
}

/** Fastest earlier time in this MASTER row for the stroke of column col. */
function masterPriorBest_(master, layout, row, col) {
  const width = col - layout.firstDateCol;
  if (width < 1) return null;
  const want = normLabel_(master.getRange(2, col).getDisplayValue());
  const shown = master.getRange(row, layout.firstDateCol, 1, width).getDisplayValues()[0];
  const labels = master.getRange(2, layout.firstDateCol, 1, width).getDisplayValues()[0];
  let prior = null;
  shown.forEach(function (text, j) {
    const t = String(text).trim();
    if (normLabel_(labels[j]) !== want || /^dq/i.test(t)) return;
    const v = parseTime_(t);
    if (v !== null && (prior === null || v < prior)) prior = v;
  });
  return prior;
}

/** Writes one MASTER time as a time (in the tab's own time format), or DQ text as text. */
function writeMasterCell_(master, row, col, item, fill, timeFormat) {
  const cell = master.getRange(row, col);
  if (typeof item.value === 'number') {
    cell.setValue(item.value / 86400);
    if (!/ss/.test(String(cell.getNumberFormat()))) cell.setNumberFormat(timeFormat || CONFIG.MASTER_TIME_FORMAT);
  } else if (!isDate_(item.value)) {
    cell.setValue(String(item.value));
  }
  cell.setBackground(fill);
}

/** Extends same-tab ranges in MASTER Best formulas that end at fromLetter. */
function extendMasterBest_(master, firstDateCol, fromLetter, toLetter) {
  const lastRow = master.getLastRow();
  const width = firstDateCol - 2;
  if (lastRow < 3 || width < 1) return 0;
  const formulas = master.getRange(3, 2, lastRow - 2, width).getFormulas();
  let rows = 0;
  formulas.forEach(function (row, i) {
    const next = row.map(function (f) { return f ? extendSheetRanges_(f, fromLetter, toLetter) : f; });
    if (next.every(function (f, j) { return f === row[j]; })) return;
    rows++;
    if (row.every(function (f) { return f; })) {
      master.getRange(i + 3, 2, 1, width).setFormulas([next]);
    } else {
      next.forEach(function (f, j) {
        if (f !== row[j]) master.getRange(i + 3, j + 2).setFormula(f);
      });
    }
  });
  return rows;
}

/**
 * For swimmers just written: a typed (non-formula) Best cell for the stroke
 * takes the new time only when it is faster. An empty one takes the
 * swimmer's fastest time on the stroke tab. A typed Best AVE is recomputed.
 * Any Best that still misses the new time is reported.
 */
function updateMasterBest_(book, master, layout, label, bestCols, written, out, cache) {
  const bestCol = bestCols[label.toLowerCase()];
  if (!bestCol || written.length === 0) return;
  SpreadsheetApp.flush();
  const lastRow = master.getLastRow();
  const names = master.getRange(1, 1, lastRow, 1).getValues();
  const index = buildNameIndex_(names, 3);
  const block = master.getRange(1, 2, lastRow, layout.firstDateCol - 2);
  const formulas = block.getFormulas();
  let shown = block.getDisplayValues();
  const strokeCols = Object.keys(bestCols).filter(function (k) { return k !== 'ave'; })
      .map(function (k) { return bestCols[k]; });
  const strokeTab = masterStrokeTabs_(master.getName())[label.toLowerCase()];
  let changed = false;

  written.forEach(function (item) {
    const row = index.rows[item.key];
    if (!row || typeof item.value !== 'number') return;
    if (formulas[row - 1][bestCol - 2]) return;
    const now = parseTime_(shown[row - 1][bestCol - 2]);
    if (now !== null && item.value >= now - 0.05) return;
    let seconds = item.value;
    if (now === null && strokeTab) {
      const onTab = strokeBestsFor_(book, strokeTab, cache)[item.key];
      if (typeof onTab === 'number' && onTab < seconds) seconds = onTab;
    }
    const ref = now === null ? filledRowAbove_(master, bestCol, row - 1, 3, names, null) : 0;
    writeBestCell_(master, row, bestCol, seconds, ref);
    changed = true;
    const ave = bestCols.ave;
    if (ave && !formulas[row - 1][ave - 2]) {
      const vals = strokeCols.map(function (c) {
        return c === bestCol ? seconds : parseTime_(shown[row - 1][c - 2]);
      }).filter(function (v) { return v !== null; });
      if (vals.length) {
        const mean = vals.reduce(function (a, b) { return a + b; }, 0) / vals.length;
        const aveRef = parseTime_(shown[row - 1][ave - 2]) === null
            ? filledRowAbove_(master, ave, row - 1, 3, names, null) : 0;
        writeBestCell_(master, row, ave, mean, aveRef);
      }
    }
  });
  if (changed) {
    SpreadsheetApp.flush();
    shown = block.getDisplayValues();
  }
  written.forEach(function (item) {
    const row = index.rows[item.key];
    if (!row || typeof item.value !== 'number') return;
    const now = parseTime_(shown[row - 1][bestCol - 2]);
    if (now === null || now > item.value + 0.05) out.staleBest.push(item.name);
  });
}

/** Column of each Best header in row 2, keyed ave, free, fly, back, breast, im. */
function masterBestColumns_(labels, firstDateCol) {
  const cols = {};
  for (let c = 2; c < firstDateCol; c++) {
    const label = normName_(labels[c - 1]);
    if (label.indexOf('best ') === 0) cols[label.slice(5)] = c;
  }
  return cols;
}

function firstDateColumn_(dates, tz) {
  for (let c = 2; c <= dates.length; c++) {
    if (headerOrdinal_(dates[c - 1], tz) !== null) return c;
  }
  return 0;
}

/**
 * MASTER column for a stroke and date: the same stroke within a few days
 * (MASTER dates were typed by hand), otherwise a new one in date order.
 */
function locateMasterColumn_(dates, labels, iso, label, tz, firstDateCol) {
  let lastDateCol = firstDateCol - 1;
  for (let c = dates.length; c >= firstDateCol; c--) {
    if (String(dates[c - 1]).trim() !== '' || String(labels[c - 1] || '').trim() !== '') {
      lastDateCol = c;
      break;
    }
  }
  const target = isoToDayNumber_(iso);
  let found = 0;
  let gapFound = Infinity;
  for (let c = firstDateCol; c <= lastDateCol; c++) {
    if (normLabel_(labels[c - 1]) !== label) continue;
    const day = headerDayNumber_(dates[c - 1], tz);
    if (day === null) continue;
    const gap = Math.abs(day - target);
    if (gap <= CONFIG.MASTER_DATE_TOLERANCE_DAYS && gap < gapFound) {
      found = c;
      gapFound = gap;
    }
  }
  if (found) return { col: found, mode: 'existing', lastDateCol: lastDateCol };
  const newest = lastDateCol >= firstDateCol ? headerDayNumber_(dates[lastDateCol - 1], tz) : null;
  if (newest !== null && target < newest) {
    let after = firstDateCol - 1;
    for (let c = firstDateCol; c <= lastDateCol; c++) {
      const day = headerDayNumber_(dates[c - 1], tz);
      if (day !== null && day <= target) after = c;
    }
    return { col: after + 1, mode: 'insert', after: after, lastDateCol: lastDateCol };
  }
  return { col: lastDateCol + 1, mode: 'append', lastDateCol: lastDateCol };
}

/** Names in MASTER that look like the same swimmer (Sam and Sam K). */
function nearNames_(key, index) {
  const out = [];
  Object.keys(index.rows).forEach(function (k) {
    if (k !== key && (k.indexOf(key + ' ') === 0 || key.indexOf(k + ' ') === 0)) out.push(index.labels[k]);
  });
  return out;
}

function describeMaster_(m) {
  if (m.error) return m.master + ' not updated: ' + m.error;
  const parts = [m.master + ' column ' + m.column + (m.created ? ' (new)' : '') + ': ' + m.written + ' written'];
  if (m.kept) parts.push(m.kept + ' filled cells left as they were');
  if (m.added.length) parts.push('added ' + m.added.join(', '));
  if (m.notOnMaster.length) parts.push('not on MASTER: ' + m.notOnMaster.join(', '));
  if (m.staleBest.length) parts.push('MASTER Best not updated: ' + m.staleBest.join(', '));
  return parts.concat(m.notes).join('; ');
}

function isBlankFill_(fill) {
  const f = String(fill || '').toLowerCase();
  return !f || f === '#ffffff' || f === 'white';
}

/* ------------------------------------------------------------------ */
/* The sheet's colors                                                   */
/* ------------------------------------------------------------------ */

/**
 * Everything about how the sheet looks: time colors learned from colored
 * time cells (the MASTER color key as a fallback), group colors from the
 * color key, and each tab's gray for empty cells (learned when first used).
 */
function buildStyle_(book) {
  const key = readColorKey_(book);
  const learned = learnPalette_(book);
  const colors = {};
  const source = {};
  COLOR_KINDS.forEach(function (kind) {
    if (learned.support[kind]) {
      colors[kind] = learned.colors[kind];
      source[kind] = learned.support[kind] + ' cells';
    } else if (key.results[kind]) {
      colors[kind] = key.results[kind];
      source[kind] = 'color key';
    } else {
      colors[kind] = CONFIG.DEFAULT_COLORS[kind];
      source[kind] = 'default';
    }
  });
  return {
    book: book, colors: colors, colorSource: source, key: key,
    groupIndex: null, groupFills: null, attendance: null,
    emptyFills: Object.create(null), emptyBestFills: Object.create(null),
    emptySource: Object.create(null), globalEmpty: '', globalEmptySource: '',
  };
}

/** Reads the color key rows (AGE / AG 1 ... and First / Drop / TIE / Add / DQ) on MASTER tabs. */
function readColorKey_(book) {
  const key = { groups: {}, results: {}, rows: [] };
  book.getSheets().forEach(function (sheet) {
    if (!/master/i.test(sheet.getName())) return;
    const lastRow = sheet.getLastRow();
    const width = Math.min(sheet.getLastColumn(), 8);
    if (lastRow < 3 || width < 2) return;
    const range = sheet.getRange(1, 1, lastRow, width);
    const texts = range.getDisplayValues();
    const fills = range.getBackgrounds();
    texts.forEach(function (row, i) {
      const first = normName_(row[0]);
      const kind = first === 'age' ? 'groups' : first === 'first' ? 'results' : '';
      if (!kind) return;
      row.forEach(function (text, j) {
        const name = kind === 'groups' ? normGroup_(text) : normResult_(text);
        const fill = String(fills[i][j] || '').toLowerCase();
        if (name && !isBlankFill_(fill) && !key[kind][name]) key[kind][name] = fill;
      });
      key.rows.push(sheet.getName() + '!' + (i + 1));
    });
  });
  return key;
}

function normGroup_(text) {
  const t = normName_(text);
  if (t === 'age' || t === 'ag elite' || t === 'elite' || t === 'ag e') return 'elite';
  const m = /^ag ?([1-4])$/.exec(t);
  return m ? 'ag' + m[1] : '';
}

function normResult_(text) {
  const t = normName_(text);
  return COLOR_KINDS.indexOf(t) !== -1 ? t : '';
}

/**
 * Which group each current swimmer's name is colored as, on every tab with
 * names (Past Swimmers are left out). The 10x100 IM tab is kept apart
 * because it tops out at AG 2. Also learns the exact fill each group's
 * names use, so new names match them. excludeKeys ("tab\nname") leaves out
 * rows that are being repaired.
 */
function groupIndex_(book, style, excludeKeys) {
  const tz = book.getSpreadsheetTimeZone();
  const index = Object.create(null);
  const fillVotes = Object.create(null);
  let matched = 0;
  book.getSheets().forEach(function (sheet) {
    const layout = nameLayout_(sheet, tz);
    if (!layout) return;
    const lastRow = sheet.getLastRow();
    if (lastRow < layout.firstRow) return;
    const range = sheet.getRange(1, layout.nameCol, lastRow, 1);
    const names = range.getValues();
    const fills = range.getBackgrounds();
    const bounds = buildNameIndex_(names, layout.firstRow);
    const end = (bounds.keyRow || bounds.pastRow || lastRow + 1) - 1;
    const tab = normName_(sheet.getName());
    const im = tab === normName_(CONFIG.IM_TAB);
    for (let r = layout.firstRow; r <= end; r++) {
      const key = normName_(names[r - 1][0]);
      if (!isSwimmerKey_(key) || (excludeKeys && excludeKeys[tab + '\n' + key])) continue;
      const fill = String(fills[r - 1][0] || '').toLowerCase();
      const group = groupOfFill_(style, fill);
      if (!group) continue;
      matched++;
      const entry = index[key] || (index[key] = { main: Object.create(null), im: Object.create(null) });
      const bucket = im ? entry.im : entry.main;
      bucket[group] = (bucket[group] || 0) + 1;
      if (!im) {
        const votes = fillVotes[group] || (fillVotes[group] = Object.create(null));
        votes[fill] = (votes[fill] || 0) + 1;
      }
    }
  });
  style.groupCellsMatched = matched;
  style.groupFills = Object.create(null);
  Object.keys(fillVotes).forEach(function (g) { style.groupFills[g] = modeKey_(fillVotes[g]); });
  return index;
}

/**
 * The group a name fill stands for: the color key's exact color, or else
 * the color key entry of the same color family (shades of one hue).
 */
function groupOfFill_(style, fill) {
  if (!fill || isBlankFill_(fill)) return '';
  const groups = style.key.groups;
  const keys = Object.keys(groups);
  for (let i = 0; i < keys.length; i++) {
    if (groups[keys[i]] === fill) return keys[i];
  }
  const own = hsl_(fill);
  if (!own || own.s < 0.2) return '';
  let best = '';
  let gap = Infinity;
  keys.forEach(function (g) {
    const other = hsl_(groups[g]);
    if (!other || other.s < 0.2) return;
    let d = Math.abs(own.h - other.h);
    if (d > 180) d = 360 - d;
    if (d <= CONFIG.GROUP_HUE_TOLERANCE && d < gap) {
      best = g;
      gap = d;
    }
  });
  return best;
}

/** Hue (0 to 360), saturation and lightness (0 to 1) of a #rrggbb color, or null. */
function hsl_(hex) {
  const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(String(hex || '').trim());
  if (!m) return null;
  const r = parseInt(m[1], 16) / 255;
  const g = parseInt(m[2], 16) / 255;
  const b = parseInt(m[3], 16) / 255;
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  const d = max - min;
  if (d === 0) return { h: 0, s: 0, l: l };
  const s = d / (1 - Math.abs(2 * l - 1));
  let h;
  if (max === r) h = ((g - b) / d) % 6;
  else if (max === g) h = (b - r) / d + 2;
  else h = (r - g) / d + 4;
  h *= 60;
  if (h < 0) h += 360;
  return { h: h, s: s, l: l };
}

/** True for a gray fill (not white), the kind used for empty cells. */
function isGrayFill_(fill) {
  const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(String(fill || '').trim());
  if (!m) return false;
  const c = [m[1], m[2], m[3]].map(function (x) { return parseInt(x, 16); });
  const max = Math.max(c[0], c[1], c[2]);
  return max - Math.min(c[0], c[1], c[2]) <= 10 && max <= 247 && max >= 64;
}

/** Group from the swimmer's name colors on other tabs, then the Attendance tab. */
function groupFor_(style, name) {
  if (!style.groupIndex) style.groupIndex = groupIndex_(style.book, style, null);
  const key = normName_(name);
  const entry = style.groupIndex[key];
  let group = entry ? (modeKey_(entry.main) || modeKey_(entry.im)) : '';
  if (!group) {
    if (!style.attendance) style.attendance = attendanceGroups_(style.book);
    group = style.attendance[key] || '';
  }
  return group;
}

function attendanceGroups_(book) {
  const out = Object.create(null);
  const sheet = book.getSheetByName('Attendance');
  if (!sheet || sheet.getLastRow() < 2) return out;
  const values = sheet.getRange(1, 1, sheet.getLastRow(), Math.min(sheet.getLastColumn(), 6)).getDisplayValues();
  const head = values[0].map(normName_);
  const nameCol = head.indexOf('name');
  const groupCol = head.indexOf('group');
  if (nameCol === -1 || groupCol === -1) return out;
  for (let i = 1; i < values.length; i++) {
    const key = normName_(values[i][nameCol]);
    const group = normGroup_(values[i][groupCol]);
    if (key && group && !(key in out)) out[key] = group;
  }
  return out;
}

/** The fill for a group on a tab; the 10x100 IM tab tops out at AG 2. */
function groupFillFor_(style, group, sheetName) {
  let g = group;
  if (normName_(sheetName) === normName_(CONFIG.IM_TAB) &&
      CONFIG.GROUP_ORDER.indexOf(g) !== -1 && CONFIG.GROUP_ORDER.indexOf(g) < CONFIG.GROUP_ORDER.indexOf('ag2')) {
    g = 'ag2';
  }
  return (style.groupFills && style.groupFills[g]) || style.key.groups[g] || null;
}

/**
 * The gray this tab uses for empty time cells: from its time columns, else
 * its Best columns, else the gray other tabs use, else the default gray.
 */
function emptyFillFor_(style, sheet, layout) {
  const name = sheet.getName();
  if (!(name in style.emptyFills)) {
    const cols = layout.bestCols;
    let fill = modeKey_(emptyCounts_(sheet, layout, layout.firstDateCol, layout.lastDateCol));
    if (!fill && cols.length) fill = modeKey_(emptyCounts_(sheet, layout, cols[0], cols[cols.length - 1]));
    style.emptySource[name] = fill ? 'this tab' : '';
    if (!fill) {
      fill = globalEmptyFill_(style);
      style.emptySource[name] = style.globalEmptySource;
    }
    style.emptyFills[name] = fill;
  }
  return style.emptyFills[name];
}

/** The gray for empty Best cells: the Best columns' own gray, else the tab's. */
function emptyBestFillFor_(style, sheet, layout) {
  const name = sheet.getName();
  if (!(name in style.emptyBestFills)) {
    const cols = layout.bestCols;
    const learned = cols.length ? modeKey_(emptyCounts_(sheet, layout, cols[0], cols[cols.length - 1])) : '';
    style.emptyBestFills[name] = learned || emptyFillFor_(style, sheet, layout);
  }
  return style.emptyBestFills[name];
}

/** The most common empty-cell gray across all tabs, or the default gray. */
function globalEmptyFill_(style) {
  if (!style.globalEmpty) {
    const tz = style.book.getSpreadsheetTimeZone();
    const counts = Object.create(null);
    style.book.getSheets().forEach(function (sheet) {
      const layout = nameLayout_(sheet, tz);
      if (!layout) return;
      const cols = layout.bestCols;
      const found = [emptyCounts_(sheet, layout, layout.firstDateCol, layout.lastDateCol)];
      if (cols.length) found.push(emptyCounts_(sheet, layout, cols[0], cols[cols.length - 1]));
      found.forEach(function (c) {
        Object.keys(c).forEach(function (f) { counts[f] = (counts[f] || 0) + c[f]; });
      });
    });
    const top = modeKey_(counts);
    style.globalEmpty = top || CONFIG.DEFAULT_EMPTY_FILL;
    style.globalEmptySource = top ? 'other tabs' : 'default';
  }
  return style.globalEmpty;
}

/** How often each gray fills an empty cell of a current swimmer in recent columns. */
function emptyCounts_(sheet, layout, fromCol, toCol) {
  const counts = Object.create(null);
  const lastRow = sheet.getLastRow();
  if (!fromCol || !toCol || lastRow < layout.firstRow || toCol < fromCol) return counts;
  const names = sheet.getRange(1, layout.nameCol, lastRow, 1).getValues();
  const index = buildNameIndex_(names, layout.firstRow);
  const endRow = (index.keyRow || index.pastRow || lastRow + 1) - 1;
  if (endRow < layout.firstRow) return counts;
  const from = Math.max(fromCol, toCol - CONFIG.EMPTY_SAMPLE_COLUMNS + 1);
  const rows = endRow - layout.firstRow + 1;
  const block = sheet.getRange(layout.firstRow, from, rows, toCol - from + 1);
  const shown = block.getDisplayValues();
  const fills = block.getBackgrounds();
  shown.forEach(function (row, i) {
    if (!isSwimmerKey_(normName_(names[layout.firstRow + i - 1][0]))) return;
    row.forEach(function (v, j) {
      if (String(v).trim() !== '') return;
      const f = String(fills[i][j] || '').toLowerCase();
      if (isGrayFill_(f)) counts[f] = (counts[f] || 0) + 1;
    });
  });
  return counts;
}

function modeKey_(counts) {
  let top = '';
  let n = 0;
  Object.keys(counts).forEach(function (k) {
    if (counts[k] > n) {
      top = k;
      n = counts[k];
    }
  });
  return top;
}

function describeStyle_(style) {
  const parts = ['Times: ' + COLOR_KINDS.map(function (kind) {
    return kind + ' ' + style.colors[kind] + ' (' + style.colorSource[kind] + ')';
  }).join(', ')];
  const groups = CONFIG.GROUP_ORDER.filter(function (g) { return style.key.groups[g]; })
      .map(function (g) {
        const used = style.groupFills && style.groupFills[g];
        return CONFIG.GROUP_NAMES[g] + ' ' + style.key.groups[g] +
            (used && used !== style.key.groups[g] ? ' (names use ' + used + ')' : '');
      });
  parts.push(groups.length ? 'Groups from the color key: ' + groups.join(', ') : 'No group color key found');
  if (typeof style.groupCellsMatched === 'number') {
    parts.push(style.groupCellsMatched + ' name cells matched a group color');
  }
  const grays = Object.keys(style.emptyFills).map(function (tab) {
    return tab + ' ' + style.emptyFills[tab] + ' (' + style.emptySource[tab] + ')';
  });
  if (grays.length) parts.push('Empty cells: ' + grays.join(', '));
  return parts.join('. ');
}

/**
 * Finds the fill used for each kind of time in the newest columns of every
 * test set tab, so imported cells match what is already there.
 */
function learnPalette_(book) {
  const counts = {};
  COLOR_KINDS.forEach(function (kind) { counts[kind] = Object.create(null); });

  book.getSheets().forEach(function (sheet) {
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow < 2 || lastCol < 3) return;
    const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    if (normName_(values[0][0]) !== 'best' || normName_(values[0][1]) !== 'name') return;
    let lastDateCol = 2;
    for (let c = lastCol; c >= 3; c--) {
      if (String(values[0][c - 1]).trim() !== '') {
        lastDateCol = c;
        break;
      }
    }
    if (lastDateCol < 3) return;
    const fills = sheet.getRange(1, 1, lastRow, lastDateCol).getBackgrounds();
    countFills_(values, fills, lastDateCol, counts);
  });

  const colors = {};
  const support = {};
  COLOR_KINDS.forEach(function (kind) {
    const top = modeKey_(counts[kind]);
    const n = top ? counts[kind][top] : 0;
    const learned = top !== '' && n >= CONFIG.MIN_COLOR_SAMPLES;
    colors[kind] = learned ? top : CONFIG.DEFAULT_COLORS[kind];
    support[kind] = learned ? n : 0;
  });
  return { colors: colors, support: support };
}

/** Tallies fills by kind of time for one tab's newest date columns. */
function countFills_(values, fills, lastDateCol, counts) {
  const firstCounted = Math.max(3, lastDateCol - CONFIG.COLOR_SAMPLE_COLUMNS + 1);
  for (let r = 2; r <= values.length; r++) {
    const name = normName_(values[r - 1][1]);
    if (!isSwimmerKey_(name)) continue;
    let best = null;
    for (let c = 3; c <= lastDateCol; c++) {
      const value = values[r - 1][c - 1];
      const kind = classifyCell_(value, best);
      if (kind && c >= firstCounted) {
        const fill = String(fills[r - 1][c - 1] || '').toLowerCase();
        if (!isBlankFill_(fill)) counts[kind][fill] = (counts[kind][fill] || 0) + 1;
      }
      if (typeof value === 'number' && (best === null || value < best)) best = value;
    }
  }
}

/** first, drop, add, tie or dq for a cell value, given the fastest earlier time. */
function classifyCell_(value, priorBest) {
  if (typeof value === 'string' && /^dq/i.test(value.trim())) return 'dq';
  if (typeof value !== 'number' || isNaN(value)) return null;
  if (priorBest === null) return 'first';
  if (Math.abs(value - priorBest) < 0.05) return 'tie';
  return value < priorBest ? 'drop' : 'add';
}

function fastest_(values) {
  let best = null;
  values.forEach(function (v) {
    if (typeof v === 'number' && !isNaN(v) && (best === null || v < best)) best = v;
  });
  return best;
}

/* ------------------------------------------------------------------ */
/* Fixes (repairing the look of earlier work)                           */
/* ------------------------------------------------------------------ */

/**
 * Runs fix actions in a safe order: group colors first, then rows, then
 * whole columns. Rows being fixed are left out when working out groups.
 */
function runFixes_(book, actions, style, opts) {
  const options = opts || {};
  const results = [];
  const fixing = Object.create(null);
  (options.allRows || actions).forEach(function (a) {
    if (a.fix === 'row') fixing[normName_(a.tab) + '\n' + normName_(a.name)] = true;
  });
  // Learn each group's name color without the rows being repaired.
  style.groupIndex = groupIndex_(book, style, fixing);
  const skipped = [];
  ['group', 'row', 'column', 'master'].forEach(function (kind) {
    const todo = actions.filter(function (a) { return a.fix === kind; });
    if (todo.length === 0) return;
    if (kind === 'row') style.groupIndex = groupIndex_(book, style, fixing);
    const cache = Object.create(null);
    todo.forEach(function (a) {
      if (skipped.length || (options.deadline && Date.now() > options.deadline)) {
        skipped.push(describeFix_(a));
        return;
      }
      let result;
      try {
        if (kind === 'group') result = fixGroup_(book, style, a.name, a.group);
        else if (kind === 'row') result = fixRow_(book, style, a.tab, a.name, fixing, cache);
        else if (kind === 'column') result = fixColumn_(book, style, a.tab, a.date);
        else result = fixMasterColumn_(book, style, a.tab, a.date, cache);
      } catch (err) {
        result = { tab: a.tab || '', date: a.date || '', status: 'ERROR', detail: kind + ' fix: ' + errorText_(err) };
      }
      results.push(result);
      if (result.status !== 'ERROR' && options.done) options.done(a);
    });
  });
  if (skipped.length) {
    results.push({
      status: 'CHECK',
      detail: 'Stopped early to stay under the time limit. Not done yet: ' + skipped.join('; ') +
          (options.allRows ? '. Run the repair again to finish.' : ''),
    });
  }
  style.groupIndex = null;
  return results;
}

function describeFix_(a) {
  return [a.fix, a.tab, a.date, a.name, a.group].filter(function (x) { return x; }).join(' ');
}

function fixResult_(tab, date) {
  return { tab: tab || '', date: date || '', column: '', written: 0, added: [], unmatched: [], staleBest: [], status: 'OK', detail: '' };
}

/** Colors a swimmer's name cells in their group color on every tab. */
function fixGroup_(book, style, name, groupText) {
  const out = fixResult_('(group)', '');
  const key = normName_(name);
  const group = normGroup_(groupText);
  if (!group || !style.key.groups[group]) return fail_(out, 'No color key entry for "' + groupText + '"');
  const tz = book.getSpreadsheetTimeZone();
  const cells = [];
  book.getSheets().forEach(function (sheet) {
    const layout = nameLayout_(sheet, tz);
    if (!layout) return;
    const n = sheet.getLastRow() - layout.firstRow + 1;
    if (n < 1) return;
    const names = sheet.getRange(layout.firstRow, layout.nameCol, n, 1).getValues();
    const fill = groupFillFor_(style, group, sheet.getName());
    names.forEach(function (r, i) {
      if (normName_(r[0]) !== key) return;
      sheet.getRange(layout.firstRow + i, layout.nameCol).setBackground(fill);
      cells.push(sheet.getName() + '!' + columnLetter_(layout.nameCol) + (layout.firstRow + i));
    });
  });
  out.written = cells.length;
  if (cells.length === 0) out.status = 'CHECK';
  out.detail = name + ' is ' + CONFIG.GROUP_NAMES[group] +
      (cells.length ? ': ' + cells.join(', ') : ': name not found') + ' (10x100 IM tops out at AG 2)';
  return out;
}

/**
 * Makes an added row look like the swimmer rows around it: with the current
 * swimmers (above the color key on MASTER tabs), same formats and height,
 * group color on the name, gray empty cells, time colors and Best values.
 */
function fixRow_(book, style, tabName, name, fixing, cache) {
  const out = fixResult_(tabName, '');
  const sheet = findSheet_(book, tabName);
  if (!sheet) return fail_(out, 'No tab named "' + tabName + '"');
  out.tab = sheet.getName();
  const layout = nameLayout_(sheet, book.getSpreadsheetTimeZone());
  if (!layout) return fail_(out, 'Names on ' + out.tab + ' could not be found');
  const key = normName_(name);
  let names = sheet.getRange(1, layout.nameCol, sheet.getLastRow(), 1).getValues();
  let index = buildNameIndex_(names, layout.firstRow);
  let row = index.rows[key];
  if (!row) return fail_(out, name + ' is not on ' + out.tab);
  const notes = [];
  if (index.keyRow && row > index.keyRow && (!index.pastRow || row < index.pastRow)) {
    sheet.moveRows(sheet.getRange(row + ':' + row), index.keyRow);
    row = index.keyRow;
    notes.push('moved up with the current swimmers');
    names = sheet.getRange(1, layout.nameCol, sheet.getLastRow(), 1).getValues();
  }
  const tab = normName_(out.tab);
  const skip = Object.create(null);
  Object.keys(fixing).forEach(function (k) {
    const parts = k.split('\n');
    if (parts[0] === tab) skip[parts[1]] = true;
  });
  const ref = swimmerRowAbove_(names, row - 1, layout.firstRow, skip);
  if (!ref) return fail_(out, 'No swimmer row above ' + name + ' to copy the look from');
  const empty = emptyFillFor_(style, sheet, layout);
  const emptyBest = emptyBestFillFor_(style, sheet, layout);
  styleRowLike_(sheet, layout, row, ref, empty, emptyBest, names, skip, style);
  const groupKey = groupFor_(style, name);
  sheet.getRange(row, layout.nameCol).setBackground(groupKey ? groupFillFor_(style, groupKey, out.tab) : null);
  if (!groupKey) {
    notes.push('no group color found, name left plain');
    out.status = 'CHECK';
  }
  recolorRowTimes_(sheet, layout, row, style, empty);
  refreshRowBest_(book, sheet, layout, row, names, skip, emptyBest, cache);
  out.written = 1;
  out.detail = name + ' (row ' + row + '): look of row ' + ref +
      (groupKey ? ', ' + CONFIG.GROUP_NAMES[groupKey] : '') + (notes.length ? '; ' + notes.join('; ') : '');
  return out;
}

/** Recolors every time in one row by the rules (per stroke on MASTER tabs). */
function recolorRowTimes_(sheet, layout, row, style, empty) {
  const width = layout.lastDateCol - layout.firstDateCol + 1;
  if (width < 1) return;
  const range = sheet.getRange(row, layout.firstDateCol, 1, width);
  const shown = range.getDisplayValues()[0];
  const values = range.getValues()[0];
  const fills = range.getBackgrounds()[0];
  const labels = layout.kind === 'master'
      ? sheet.getRange(2, layout.firstDateCol, 1, width).getDisplayValues()[0] : null;
  const fastest = Object.create(null);
  const next = shown.map(function (text, j) {
    const t = String(text).trim();
    if (t === '') return empty;
    if (/^dq/i.test(t)) return style.colors.dq;
    const label = labels ? normLabel_(labels[j]) : '';
    const v = layout.kind === 'test' && typeof values[j] === 'number' ? values[j] : parseTime_(t);
    if (v === null) return fills[j];
    const kind = classifyCell_(v, label in fastest ? fastest[label] : null);
    if (!(label in fastest) || v < fastest[label]) fastest[label] = v;
    return style.colors[kind];
  });
  range.setBackgrounds([next]);
}

/**
 * Best cells of one row from everything known. Test set tab: the fastest
 * time in the row. MASTER tab: for each stroke, the fastest of the row's
 * MASTER times and the swimmer's times on that stroke's tab. A Best only
 * gets faster; empty Bests stay gray. Best AVE keeps its formula (a typed
 * Best AVE is recomputed as the average of the stroke Bests).
 */
function refreshRowBest_(book, sheet, layout, row, names, skip, emptyBest, cache) {
  const width = layout.lastDateCol - layout.firstDateCol + 1;
  const shown = width > 0 ? sheet.getRange(row, layout.firstDateCol, 1, width).getDisplayValues()[0] : [];
  const labels = layout.kind === 'master' && width > 0
      ? sheet.getRange(2, layout.firstDateCol, 1, width).getDisplayValues()[0] : null;
  const fastest = Object.create(null);
  const consider = function (key, v) {
    if (v !== null && (!(key in fastest) || v < fastest[key])) fastest[key] = v;
  };
  shown.forEach(function (text, j) {
    consider(labels ? normLabel_(labels[j]).toLowerCase() : 'best', timeFromText_(text));
  });
  const lead = layout.firstDateCol - 1;
  const leadRange = sheet.getRange(row, 1, 1, lead);
  const formulas = leadRange.getFormulas()[0];
  const current = leadRange.getDisplayValues()[0];
  // Returns the Best the cell ends up showing, in seconds, or null.
  const setBest = function (col, seconds) {
    const now = parseTime_(current[col - 1]);
    if (formulas[col - 1]) return now;
    if (seconds === null && now === null) {
      sheet.getRange(row, col).setBackground(emptyBest);
      return null;
    }
    if (seconds === null || (now !== null && seconds >= now - 0.05)) return now;
    writeBestCell_(sheet, row, col, seconds,
        now === null ? filledRowAbove_(sheet, col, row - 1, layout.firstRow, names, skip) : 0);
    return seconds;
  };
  if (layout.kind === 'test') {
    setBest(1, 'best' in fastest ? fastest.best : null);
    return;
  }
  const key = normName_(sheet.getRange(row, layout.nameCol).getValue());
  const tabs = masterStrokeTabs_(sheet.getName());
  const head = sheet.getRange(2, 1, 1, lead).getDisplayValues()[0];
  const bestCols = masterBestColumns_(head, layout.firstDateCol);
  const strokeBests = [];
  Object.keys(bestCols).forEach(function (stroke) {
    if (stroke === 'ave') return;
    if (tabs[stroke]) {
      const onTab = strokeBestsFor_(book, tabs[stroke], cache)[key];
      if (typeof onTab === 'number') consider(stroke, onTab);
    }
    const shownBest = setBest(bestCols[stroke], stroke in fastest ? fastest[stroke] : null);
    if (shownBest !== null) strokeBests.push(shownBest);
  });
  const ave = bestCols.ave;
  if (ave && !formulas[ave - 1] && strokeBests.length) {
    const mean = strokeBests.reduce(function (a, b) { return a + b; }, 0) / strokeBests.length;
    const now = parseTime_(current[ave - 1]);
    if (now === null || Math.abs(now - mean) >= 0.05) {
      writeBestCell_(sheet, row, ave, mean,
          now === null ? filledRowAbove_(sheet, ave, row - 1, layout.firstRow, names, skip) : 0);
    }
  }
}

/** Recolors a test set column by the rules and updates Best for faster times. */
function fixColumn_(book, style, tabName, iso) {
  const out = fixResult_(tabName, iso);
  const sheet = findSheet_(book, tabName);
  if (!sheet) return fail_(out, 'No tab named "' + tabName + '"');
  out.tab = sheet.getName();
  const tz = book.getSpreadsheetTimeZone();
  const layout = nameLayout_(sheet, tz);
  if (!layout || layout.kind !== 'test') return fail_(out, out.tab + ' is not a test set tab');
  const header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const col = columnForDate_(header, iso, tz, 3);
  if (!col) return fail_(out, 'No ' + isoToHeaderKey_(iso) + ' column on ' + out.tab);
  matchColumnWidth_(sheet, col, layout.firstDateCol);
  const values = sheet.getRange(1, 1, sheet.getLastRow(), col).getValues();
  paintColumn_(sheet, layout, col, emptyFillFor_(style, sheet, layout), function (row) {
    const v = values[row - 1][col - 1];
    if (typeof v === 'string' && /^dq/i.test(v.trim())) return style.colors.dq;
    if (typeof v !== 'number') return undefined;
    return style.colors[classifyCell_(v, fastest_(values[row - 1].slice(2, col - 1)))];
  });
  const entries = [];
  values.forEach(function (r, i) {
    if (i + 1 < layout.firstRow || !isSwimmerKey_(normName_(r[1])) || typeof r[col - 1] !== 'number') return;
    entries.push({ name: String(r[1]).trim(), seconds: r[col - 1], dq: false });
  });
  const notes = [];
  updateStrokeBests_(sheet, layout, entries, notes);
  out.column = columnLetter_(col);
  out.written = entries.length;
  out.detail = 'Recolored ' + out.tab + ' column ' + out.column + (notes.length ? '; ' + notes.join('; ') : '');
  return out;
}

/** Recolors a MASTER column (copying the stroke tab's fills) and updates typed Bests. */
function fixMasterColumn_(book, style, strokeTabName, iso, cache) {
  const out = fixResult_(strokeTabName, iso);
  const strokeSheet = findSheet_(book, strokeTabName);
  if (!strokeSheet) return fail_(out, 'No tab named "' + strokeTabName + '"');
  out.tab = strokeSheet.getName();
  const link = CONFIG.MASTER_TABS[out.tab];
  if (!link) return fail_(out, out.tab + ' has no MASTER tab');
  const master = book.getSheetByName(link.master);
  const tz = book.getSpreadsheetTimeZone();
  const layout = master ? nameLayout_(master, tz) : null;
  if (!layout || layout.kind !== 'master') return fail_(out, link.master + ' could not be read');
  const width = master.getLastColumn();
  const dates = master.getRange(1, 1, 1, width).getValues()[0];
  const labels = master.getRange(2, 1, 1, width).getDisplayValues()[0];
  const place = locateMasterColumn_(dates, labels, iso, link.label, tz, layout.firstDateCol);
  if (place.mode !== 'existing') return fail_(out, 'No ' + isoToHeaderKey_(iso) + ' ' + link.label + ' column on ' + link.master);
  const col = place.col;
  matchColumnWidth_(master, col, layout.firstDateCol);

  const sHeader = strokeSheet.getRange(1, 1, 1, strokeSheet.getLastColumn()).getValues()[0];
  const sCol = columnForDate_(sHeader, iso, tz, 3);
  const strokeFill = Object.create(null);
  if (sCol) {
    const sLast = strokeSheet.getLastRow();
    const sNames = strokeSheet.getRange(1, 2, sLast, 1).getValues();
    const sFills = strokeSheet.getRange(1, sCol, sLast, 1).getBackgrounds();
    sNames.forEach(function (r, i) {
      const key = normName_(r[0]);
      if (isSwimmerKey_(key) && !(key in strokeFill)) strokeFill[key] = sFills[i][0];
    });
  }
  paintColumn_(master, layout, col, emptyFillFor_(style, master, layout), function (row, key, text) {
    if (!isBlankFill_(strokeFill[key])) return strokeFill[key];
    if (/^dq/i.test(text)) return style.colors.dq;
    const v = parseTime_(text);
    if (v === null) return undefined;
    return style.colors[classifyCell_(v, masterPriorBest_(master, layout, row, col))];
  });

  const lastRow = master.getLastRow();
  const names = master.getRange(1, 1, lastRow, 1).getValues();
  const shown = master.getRange(1, col, lastRow, 1).getDisplayValues();
  const written = [];
  for (let r = layout.firstRow; r <= lastRow; r++) {
    const key = normName_(names[r - 1][0]);
    const t = String(shown[r - 1][0]).trim();
    if (!isSwimmerKey_(key) || !t || /^dq/i.test(t)) continue;
    const v = parseTime_(t);
    if (v !== null) written.push({ name: String(names[r - 1][0]).trim(), key: key, value: v });
  }
  const bestCols = masterBestColumns_(labels, layout.firstDateCol);
  const result = { staleBest: [] };
  updateMasterBest_(book, master, layout, link.label, bestCols, written, result, cache);
  out.column = columnLetter_(col);
  out.written = written.length;
  out.staleBest = result.staleBest;
  if (result.staleBest.length) out.status = 'CHECK';
  out.detail = 'Recolored ' + link.master + ' column ' + out.column + ' (' + isoToHeaderKey_(iso) + ' ' + link.label + ')';
  return out;
}

/** Makes a date column as wide as the date column before it. */
function matchColumnWidth_(sheet, col, firstDateCol) {
  const source = col > firstDateCol ? col - 1 : col + 1;
  if (source < firstDateCol || source > sheet.getMaxColumns()) return;
  const width = sheet.getColumnWidth(source);
  if (sheet.getColumnWidth(col) !== width) sheet.setColumnWidth(col, width);
}

/** The column whose header is exactly this date, or 0. */
function columnForDate_(header, iso, tz, from) {
  const key = isoToHeaderKey_(iso);
  for (let c = from; c <= header.length; c++) {
    if (headerKey_(header[c - 1], tz) === key) return c;
  }
  return 0;
}

function parseFixRows_(rows) {
  const actions = [];
  const errors = [];
  if (rows.length - 1 > CONFIG.MAX_FIXES_PER_FILE) {
    return { actions: [], errors: ['More than ' + CONFIG.MAX_FIXES_PER_FILE + ' fixes'] };
  }
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i].map(function (cell) { return String(cell).trim(); });
    if (row.every(function (cell) { return cell === ''; })) continue;
    const a = { fix: (row[0] || '').toLowerCase(), tab: row[1] || '', date: row[2] || '', name: row[3] || '', group: row[4] || '' };
    const line = 'Line ' + (i + 1) + ': ';
    const ok = (a.fix === 'group' && isSafeName_(a.name) && normGroup_(a.group)) ||
        (a.fix === 'row' && a.tab && isSafeName_(a.name)) ||
        ((a.fix === 'column' || a.fix === 'master') && a.tab && isValidIsoDate_(a.date));
    if (!ok || FORMULA_START.test(a.tab)) {
      errors.push(line + 'bad fix');
      continue;
    }
    actions.push(a);
  }
  return { actions: actions, errors: errors };
}

/* ------------------------------------------------------------------ */
/* Sync files                                                           */
/* ------------------------------------------------------------------ */

function applySyncs_(book, syncs, style) {
  return syncs.map(function (sync) {
    const result = {
      tab: sync.tab, date: sync.date, column: '', written: 0,
      added: [], unmatched: [], staleBest: [], status: 'OK', detail: '',
    };
    try {
      const sheet = findSheet_(book, sync.tab);
      if (!sheet) return fail_(result, 'No tab named "' + sync.tab + '"');
      result.tab = sheet.getName();
      if (!CONFIG.MASTER_TABS[result.tab]) return fail_(result, result.tab + ' has no MASTER tab');
      const tz = book.getSpreadsheetTimeZone();
      const header = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 2)).getValues()[0];
      if (normName_(header[0]) !== 'best' || normName_(header[1]) !== 'name') {
        return fail_(result, 'Not a test set tab (A1 must be Best and B1 must be Name)');
      }
      const col = columnForDate_(header, sync.date, tz, 3);
      if (!col) return fail_(result, 'No ' + isoToHeaderKey_(sync.date) + ' column on ' + result.tab);
      const master = syncMasterColumn_(book, sheet, col, sync.date, null, style);
      result.column = master.column;
      result.written = master.written;
      result.added = master.added;
      result.detail = describeMaster_(master);
      if (master.error) result.status = 'ERROR';
      else if (master.notOnMaster.length || master.staleBest.length) result.status = 'CHECK';
      return result;
    } catch (err) {
      return fail_(result, errorText_(err));
    }
  });
}

function parseSyncRows_(rows) {
  const errors = [];
  const syncs = [];
  if (rows.length - 1 > CONFIG.MAX_SYNCS_PER_FILE) {
    return { syncs: [], errors: ['More than ' + CONFIG.MAX_SYNCS_PER_FILE + ' syncs'] };
  }
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i].map(function (cell) { return String(cell); });
    if (row.every(function (cell) { return cell.trim() === ''; })) continue;
    const tab = (row[0] || '').trim();
    const date = (row[1] || '').trim();
    if (!tab || tab.length > 100 || FORMULA_START.test(tab) || !isValidIsoDate_(date)) {
      errors.push('Line ' + (i + 1) + ': bad tab or date');
      continue;
    }
    syncs.push({ tab: tab, date: date });
  }
  return { syncs: syncs, errors: errors };
}

/* ------------------------------------------------------------------ */
/* Renames                                                              */
/* ------------------------------------------------------------------ */

/** Replaces whole-cell matches of each old name in every tab (or one tab). Skips formulas. */
function applyRenames_(book, renames) {
  return renames.map(function (rename) {
    const changed = [];
    book.getSheets().forEach(function (sheet) {
      if (rename.tab && normName_(sheet.getName()) !== normName_(rename.tab)) return;
      const lastRow = sheet.getLastRow();
      const lastCol = sheet.getLastColumn();
      if (lastRow < 1 || lastCol < 1) return;
      const range = sheet.getRange(1, 1, lastRow, lastCol);
      const values = range.getValues();
      const formulas = range.getFormulas();
      for (let r = 0; r < lastRow; r++) {
        for (let c = 0; c < lastCol; c++) {
          const v = values[r][c];
          if (typeof v !== 'string' || formulas[r][c]) continue;
          if (v.replace(/\s+/g, ' ').trim() !== rename.from) continue;
          sheet.getRange(r + 1, c + 1).setValue(rename.to);
          changed.push(sheet.getName() + '!' + columnLetter_(c + 1) + (r + 1));
        }
      }
    });
    return {
      tab: '(rename)', date: '', column: '', written: changed.length,
      added: [], unmatched: [], staleBest: [],
      status: changed.length ? 'OK' : 'CHECK',
      detail: 'Renamed "' + rename.from + '" to "' + rename.to + '"' +
          (rename.tab ? ' on ' + rename.tab : '') +
          (changed.length ? ': ' + changed.join(', ') : ': no cells matched'),
    };
  });
}

function parseRenameRows_(rows) {
  const errors = [];
  const renames = [];
  const seen = Object.create(null);
  if (rows.length - 1 > CONFIG.MAX_RENAMES_PER_FILE) {
    return { renames: [], errors: ['More than ' + CONFIG.MAX_RENAMES_PER_FILE + ' renames'] };
  }
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i].map(function (cell) { return String(cell); });
    if (row.every(function (cell) { return cell.trim() === ''; })) continue;
    const line = 'Line ' + (i + 1) + ': ';
    const from = (row[0] || '').replace(/\s+/g, ' ').trim();
    const to = (row[1] || '').replace(/\s+/g, ' ').trim();
    const tab = (row[2] || '').trim();
    if (!isSafeName_(from) || !isSafeName_(to)) {
      errors.push(line + 'bad name');
      continue;
    }
    if (tab.length > 100 || FORMULA_START.test(tab)) {
      errors.push(line + 'bad tab');
      continue;
    }
    if (from === to) {
      errors.push(line + 'old and new names are the same');
      continue;
    }
    if (isReservedName_(from) || isReservedName_(to)) {
      errors.push(line + 'will not rename header words');
      continue;
    }
    const key = from + '\n' + normName_(tab);
    if (seen[key]) {
      errors.push(line + from + ' is listed twice');
      continue;
    }
    seen[key] = true;
    renames.push({ from: from, to: to, tab: tab });
  }
  return { renames: renames, errors: errors };
}

function isSafeName_(name) {
  return !!name && name.length <= 60 && !FORMULA_START.test(name);
}

function isReservedName_(name) {
  return CONFIG.RESERVED_NAMES.indexOf(normName_(name)) !== -1;
}

/* ------------------------------------------------------------------ */
/* Pure helpers (no Google services except Utilities.formatDate)        */
/* ------------------------------------------------------------------ */

function headerIs_(row, expected) {
  const cells = row.map(function (cell) { return String(cell).trim().toLowerCase(); });
  return cells.slice(0, expected.length).join(',') === expected.join(',');
}

/** Validates times CSV rows and groups them by tab and date. */
function parseImportRows_(rows) {
  const errors = [];
  if (!rows || rows.length === 0) return { groups: [], errors: ['File is empty'] };
  if (!headerIs_(rows[0], CONFIG.CSV_HEADER)) {
    return { groups: [], errors: ['First line must be ' + CONFIG.CSV_HEADER.join(',')] };
  }
  if (rows.length - 1 > CONFIG.MAX_ROWS_PER_FILE) {
    return { groups: [], errors: ['More than ' + CONFIG.MAX_ROWS_PER_FILE + ' rows'] };
  }

  const groups = [];
  const byKey = Object.create(null);
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i].map(function (cell) { return String(cell); });
    if (row.every(function (cell) { return cell.trim() === ''; })) continue;
    const line = 'Line ' + (i + 1) + ': ';
    const tab = (row[0] || '').trim();
    const date = (row[1] || '').trim();
    const name = (row[2] || '').replace(/\s+/g, ' ').trim();
    let timeText = (row[3] || '').trim();
    const flag = (row[4] || '').trim().toLowerCase();

    if (!tab || tab.length > 100 || FORMULA_START.test(tab)) {
      errors.push(line + 'bad tab "' + tab + '"');
      continue;
    }
    if (!isValidIsoDate_(date)) {
      errors.push(line + 'bad date "' + date + '"');
      continue;
    }
    if (!isSafeName_(name)) {
      errors.push(line + 'bad name "' + name + '"');
      continue;
    }
    const dqMatch = /^dq\s*(.*)$/i.exec(timeText);
    const dq = !!dqMatch;
    if (dq) timeText = dqMatch[1].trim();
    const seconds = dq && timeText === '' ? null : parseTime_(timeText);
    if (!(dq && seconds === null && timeText === '') &&
        (seconds === null || seconds < CONFIG.MIN_SECONDS || seconds > CONFIG.MAX_SECONDS)) {
      errors.push(line + 'bad time "' + (row[3] || '').trim() + '" for ' + name);
      continue;
    }
    if (flag !== '' && flag !== 'yes') {
      errors.push(line + 'new_swimmer must be yes or blank for ' + name);
      continue;
    }

    const key = tab + '\n' + date;
    let group = byKey[key];
    if (!group) {
      group = { tab: tab, date: date, entries: [], seen: Object.create(null) };
      byKey[key] = group;
      groups.push(group);
    }
    const nameKey = normName_(name);
    if (group.seen[nameKey]) {
      errors.push(line + name + ' is listed twice for ' + tab + ' on ' + date);
      continue;
    }
    group.seen[nameKey] = true;
    group.entries.push({ name: name, seconds: seconds, isNew: flag === 'yes', dq: dq });
  }
  return {
    groups: groups.map(function (g) { return { tab: g.tab, date: g.date, entries: g.entries }; }),
    errors: errors,
  };
}

/** What goes in the cell: the seconds, or DQ text like the sheet already uses. */
function cellValue_(entry) {
  if (!entry.dq) return entry.seconds;
  return entry.seconds === null ? 'DQ' : 'DQ ' + formatTime_(entry.seconds);
}

/** 83 becomes 1:23.0 and 40.5 stays 40.5. */
function formatTime_(seconds) {
  const tenths = Math.round(seconds * 10);
  const minutes = Math.floor(tenths / 600);
  const rest = (tenths - minutes * 600) / 10;
  if (!minutes) return rest.toFixed(1);
  return minutes + ':' + (rest < 10 ? '0' : '') + rest.toFixed(1);
}

/** Converts 79.5, 1:19.5 or 0:01:19.5 to seconds. Returns null for anything else. */
function parseTime_(text) {
  const s = String(text).trim();
  let m = /^\d{1,3}(?:\.\d{1,3})?$/.exec(s);
  if (m) return roundTo_(Number(s), 3);
  m = /^(\d{1,2}):([0-5]?\d(?:\.\d{1,3})?)$/.exec(s);
  if (m) return roundTo_(Number(m[1]) * 60 + Number(m[2]), 3);
  m = /^(\d{1,2}):([0-5]\d):([0-5]\d(?:\.\d{1,3})?)$/.exec(s);
  if (m) return roundTo_(Number(m[1]) * 3600 + Number(m[2]) * 60 + Number(m[3]), 3);
  return null;
}

function roundTo_(value, places) {
  const factor = Math.pow(10, places);
  return Math.round(value * factor) / factor;
}

function isValidIsoDate_(text) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(text));
  if (!m) return false;
  const y = Number(m[1]);
  const mo = Number(m[2]);
  const d = Number(m[3]);
  if (y < 2015 || y > 2100 || mo < 1 || mo > 12 || d < 1) return false;
  return d <= new Date(Date.UTC(y, mo, 0)).getUTCDate();
}

function isoParts_(iso) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso);
  return { y: Number(m[1]), m: Number(m[2]), d: Number(m[3]) };
}

function isoToHeaderKey_(iso) {
  const p = isoParts_(iso);
  return p.m + '/' + p.d + '/' + p.y;
}

function isoToOrdinal_(iso) {
  const p = isoParts_(iso);
  return p.y * 10000 + p.m * 100 + p.d;
}

function isoToDayNumber_(iso) {
  const p = isoParts_(iso);
  return Math.round(Date.UTC(p.y, p.m - 1, p.d) / 86400000);
}

function isDate_(value) {
  return Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime());
}

/** Header cell as M/D/YYYY so 12/1/2026, 12/01/2026 and a real date all match. */
function headerKey_(value, tz) {
  if (isDate_(value)) return Utilities.formatDate(value, tz, 'M/d/yyyy');
  const s = String(value).replace(/\s+/g, '');
  const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(s);
  return m ? Number(m[1]) + '/' + Number(m[2]) + '/' + m[3] : s;
}

/** Header cell as yyyymmdd for ordering, or null when it is not a date. */
function headerOrdinal_(value, tz) {
  if (isDate_(value)) return Number(Utilities.formatDate(value, tz, 'yyyyMMdd'));
  const s = String(value).replace(/\s+/g, '');
  let m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(s);
  if (m) return Number(m[3]) * 10000 + Number(m[1]) * 100 + Number(m[2]);
  m = /^(\d{1,2})\/(\d{4})$/.exec(s);
  if (m) return Number(m[2]) * 10000 + Number(m[1]) * 100 + 1;
  return null;
}

/** Header cell as a day count for date distances (9/31 rolls to 10/1). */
function headerDayNumber_(value, tz) {
  const ord = headerOrdinal_(value, tz);
  if (ord === null) return null;
  return Math.round(Date.UTC(Math.floor(ord / 10000), Math.floor(ord / 100) % 100 - 1, ord % 100) / 86400000);
}

function normLabel_(value) {
  return String(value === null || value === undefined ? '' : value).trim().toUpperCase();
}

/**
 * Decides where a test date goes in a tab's header row.
 * Returns {col, mode, after, lastDateCol}; mode is existing, append or insert.
 */
function locateDateColumn_(header, iso, tz) {
  let lastDateCol = 2;
  for (let c = header.length; c >= 3; c--) {
    if (String(header[c - 1]).trim() !== '') {
      lastDateCol = c;
      break;
    }
  }
  const key = isoToHeaderKey_(iso);
  for (let c = 3; c <= lastDateCol; c++) {
    if (headerKey_(header[c - 1], tz) === key) {
      return { col: c, mode: 'existing', lastDateCol: lastDateCol };
    }
  }
  const ordinal = isoToOrdinal_(iso);
  const newest = lastDateCol >= 3 ? headerOrdinal_(header[lastDateCol - 1], tz) : null;
  if (newest !== null && ordinal < newest) {
    let after = 2;
    for (let c = 3; c <= lastDateCol; c++) {
      const o = headerOrdinal_(header[c - 1], tz);
      if (o !== null && o <= ordinal) after = c;
    }
    return { col: after + 1, mode: 'insert', after: after, lastDateCol: lastDateCol };
  }
  return { col: lastDateCol + 1, mode: 'append', lastDateCol: lastDateCol };
}

/**
 * In one row's formula, moves the end of any same-row range that stops at
 * column fromLetter so it stops at toLetter instead (C5:AA5 becomes C5:AB5).
 */
function extendRowRanges_(formula, row, fromLetter, toLetter) {
  const pattern = new RegExp(
      '(^|[^A-Za-z0-9_$])(\\$?[A-Z]{1,3}\\$?' + row + ':\\$?)' + fromLetter +
      '(\\$?' + row + ')(?![0-9])', 'g');
  return formula.replace(pattern, function (match, lead, start, end) {
    return lead + start + toLetter + end;
  });
}

/**
 * Moves the end of any range on the same tab that stops at column fromLetter
 * (G3:BT3, $G$2:$BT$2 or G:BT) to toLetter. Ranges on other tabs are left alone.
 */
function extendSheetRanges_(formula, fromLetter, toLetter) {
  const pattern = new RegExp(
      '(^|[^A-Za-z0-9_$!\'])(\\$?[A-Z]{1,3}\\$?\\d*:\\$?)' + fromLetter +
      '(\\$?\\d*)(?![A-Za-z0-9_(])', 'g');
  return formula.replace(pattern, function (match, lead, start, end) {
    return lead + start + toLetter + end;
  });
}

/**
 * Maps each name in a name column to its first row (from firstRow down),
 * and finds the Past Swimmers row and the color key rows above it.
 * labels keeps each name as written.
 */
function buildNameIndex_(column, firstRow) {
  const rows = Object.create(null);
  const labels = Object.create(null);
  let pastRow = 0;
  let keyRow = 0;
  for (let i = (firstRow || 2) - 1; i < column.length; i++) {
    const key = normName_(column[i][0]);
    if (!key) continue;
    if (key === CONFIG.PAST_SWIMMERS_LABEL) {
      if (!pastRow) pastRow = i + 1;
      continue;
    }
    if (CONFIG.KEY_ROW_LABELS.indexOf(key) !== -1) {
      if (!keyRow && !pastRow) keyRow = i + 1;
      continue;
    }
    if (!(key in rows)) {
      rows[key] = i + 1;
      labels[key] = String(column[i][0]).replace(/\s+/g, ' ').trim();
    }
  }
  return { rows: rows, labels: labels, pastRow: pastRow, keyRow: keyRow };
}

function normName_(value) {
  return String(value === null || value === undefined ? '' : value)
      .replace(/\s+/g, ' ').trim().toLowerCase();
}

function columnLetter_(col) {
  let letters = '';
  let n = col;
  while (n > 0) {
    const r = (n - 1) % 26;
    letters = String.fromCharCode(65 + r) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters;
}

/* ------------------------------------------------------------------ */
/* Log                                                                  */
/* ------------------------------------------------------------------ */

function logRow_(fileName, r) {
  return [
    new Date(),
    safeCell_(fileName),
    safeCell_(r.tab || ''),
    safeCell_(r.date || ''),
    r.column || '',
    r.written || 0,
    safeCell_((r.added || []).join(', ')),
    safeCell_((r.unmatched || []).join(', ')),
    safeCell_((r.staleBest || []).join(', ')),
    r.status || '',
    safeCell_(r.detail || ''),
  ];
}

function appendLog_(rows) {
  if (rows.length === 0) return;
  const sheet = SpreadsheetApp.openById(CONFIG.LOG_SPREADSHEET_ID).getSheets()[0];
  if (sheet.getLastRow() === 0) sheet.appendRow(LOG_HEADER.slice());
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, LOG_HEADER.length).setValues(rows);
}

/** Keeps text that starts like a formula from being run as one. */
function safeCell_(value) {
  const text = String(value);
  return FORMULA_START.test(text) ? "'" + text : text;
}

function errorText_(err) {
  return String(err && err.message ? err.message : err);
}
