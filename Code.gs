// Davila Christmas Snack Selection: the shared list, stored in the Google Sheet this script is attached to.
// Setup steps are in README.md.

var MIN_SNACKS = 3, MAX_SNACKS = 8;
var PEOPLE = ['Name'];
for (var n = 1; n <= MAX_SNACKS; n++) PEOPLE.push('Snack ' + n);
var COOKS = ['Snack', 'Who is making it'];
var MAX_PEOPLE = 40;

// Reading takes no lock, so people who have the page open never hold up someone who is saving.
function doGet() {
  try {
    return json_(list_({ ok: true }));
  } catch (err) {
    return json_({ ok: false, error: 'The list could not be read. ' + err.message });
  }
}

function doPost(e) {
  return reply_(function () {
    var b = JSON.parse(e.postData.contents);
    if (b.action === 'save') return save_(b);
    if (b.action === 'remove') return remove_(b);
    if (b.action === 'claim') return claim_(b);
    if (b.action === 'unclaim') return unclaim_(b);
    throw new Error('Unknown action.');
  });
}

// Runs one change at a time, so nobody's entry is overwritten and two people can't claim the same snack.
function reply_(work) {
  var out, lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return json_({ ok: false, error: 'The list is busy right now. Please try again.' });
  try {
    try {
      out = work();
      out.ok = true;
    } catch (err) {
      out = { ok: false, error: err.message };
    }
    SpreadsheetApp.flush(); // Finish saving before the next person's change starts.
    list_(out);
  } catch (err) {
    out = { ok: false, error: 'The list could not be saved. ' + err.message };
  } finally {
    lock.releaseLock();
  }
  return json_(out);
}

function list_(out) {
  out.max = MAX_SNACKS; // Tells the page that extra favorites can be saved.
  out.copies = true; // Tells the page a snack can have one buyer for each person who asked for it.
  out.people = read_('People', PEOPLE).map(function (r) {
    return { name: r[0], snacks: r.slice(1).filter(String) };
  });
  out.cooks = read_('Cooks', COOKS).map(function (r) { return { snack: r[0], cook: r[1] }; });
  return out;
}

function json_(out) {
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function save_(b) {
  var name = clean_(b.name, 40);
  var snacks = (Array.isArray(b.snacks) ? b.snacks : []).map(function (s) { return clean_(s, 60); }).filter(String);
  if (!name) throw new Error('Please enter your name.');
  if (snacks.length < MIN_SNACKS) throw new Error('Please enter at least ' + MIN_SNACKS + ' snacks.');
  if (snacks.length > MAX_SNACKS) throw new Error('Please enter no more than ' + MAX_SNACKS + ' snacks.');
  var keys = snacks.map(key_);
  if (keys.some(function (k, i) { return keys.indexOf(k) !== i; })) throw new Error('Please make each snack different.');

  var rows = read_('People', PEOPLE), was = key_(clean_(b.editing, 40));
  var at = was ? find_(rows, was) : -1, same = find_(rows, key_(name));
  // A repeat of a save that already worked, such as after a dropped connection.
  if (same >= 0 && at < 0 && rows[same].slice(1).filter(String).map(key_).join('|') === keys.join('|')) return { dropped: [] };
  if (was && at < 0) throw new Error('That entry was removed by someone else. Add it again as new.');
  if (same >= 0 && same !== at)
    throw new Error(rows[same][0] + ' is already on the list. Go back and choose that name, or add a last initial.');
  if (at >= 0) {
    rows[at] = [name].concat(snacks);
    // Keep their sign-ups under the new name.
    write_('Cooks', COOKS, read_('Cooks', COOKS).map(function (r) { return [r[0], key_(r[1]) === was ? name : r[1]]; }));
  }
  else {
    if (rows.length >= MAX_PEOPLE) throw new Error('The list is full.');
    rows.push([name].concat(snacks));
  }
  write_('People', PEOPLE, rows);
  return { dropped: tidy_(rows) };
}

function remove_(b) {
  var k = key_(clean_(b.name, 40));
  var rows = read_('People', PEOPLE).filter(function (r) { return key_(r[0]) !== k; });
  write_('People', PEOPLE, rows);
  // Free up anything they had signed up to make.
  write_('Cooks', COOKS, read_('Cooks', COOKS).filter(function (r) { return key_(r[1]) !== k; }));
  return { dropped: tidy_(rows) };
}

// A snack can have one buyer for each person who has it as a favorite, so a snack two people
// asked for can be bought twice. "copy" is which one the page offered: 1 for the first buyer,
// 2 for a second, and so on. Pages from before this change send none, which means 1.
function claim_(b) {
  var cook = clean_(b.cook, 40), k = key_(clean_(b.snack, 60)), label = '', wanted = 0;
  var copy = Math.max(1, Math.floor(Number(b.copy)) || 1);
  if (!cook) throw new Error('Please enter your name.');
  read_('People', PEOPLE).forEach(function (r) {
    r.slice(1).forEach(function (s) { if (key_(s) === k) { wanted++; if (!label) label = s; } });
  });
  if (!label) throw new Error('That snack is no longer on the list.');
  var rows = read_('Cooks', COOKS), buyers = rows.filter(function (r) { return key_(r[0]) === k; });
  // Already theirs, such as a repeat after a dropped connection.
  if (buyers.some(function (r) { return key_(r[1]) === key_(cook); })) return {};
  if (buyers.length >= copy) throw new Error(buyers.map(function (r) { return r[1]; }).join(' and ') + ' already signed up to buy that.');
  if (buyers.length >= wanted) throw new Error('That snack already has a buyer for everyone who asked for it.');
  rows.push([label, cook]);
  write_('Cooks', COOKS, rows);
  return {};
}

function unclaim_(b) {
  var k = key_(clean_(b.snack, 60)), cook = key_(clean_(b.cook, 40));
  write_('Cooks', COOKS, read_('Cooks', COOKS).filter(function (r) { return key_(r[0]) !== k || key_(r[1]) !== cook; }));
  return {};
}

// Drops sign-ups for snacks nobody asks for any more, and reports them.
function tidy_(people) {
  var wanted = {}, dropped = [];
  people.forEach(function (r) { r.slice(1).forEach(function (s) { wanted['k' + key_(s)] = true; }); });
  var keep = read_('Cooks', COOKS).filter(function (r) {
    if (wanted['k' + key_(r[0])]) return true;
    dropped.push({ snack: r[0], cook: r[1] });
    return false;
  });
  if (dropped.length) write_('Cooks', COOKS, keep);
  return dropped;
}

function find_(rows, k) {
  for (var i = 0; i < rows.length; i++) if (key_(rows[i][0]) === k) return i;
  return -1;
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, max).trim();
}

function key_(s) { return String(s).toLowerCase().replace(/\s+/g, ' ').trim(); }

function sheet_(name, head) {
  var book = SpreadsheetApp.getActiveSpreadsheet();
  var sh = book.getSheetByName(name);
  if (!sh) {
    sh = book.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]);
  }
  return sh;
}

function read_(name, head) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name), n = sh ? sh.getLastRow() - 1 : 0;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, head.length).getValues()
    .map(function (r) { return r.map(function (c) { return clean_(c, 60); }); })
    .filter(function (r) { return r[0]; });
}

function write_(name, head, rows) {
  var sh = sheet_(name, head), n = Math.max(sh.getLastRow() - 1, rows.length);
  // One write replaces old rows and blanks leftovers, so the list is never half saved.
  // The leading ' makes Sheets keep every entry as plain text, never a formula or a date.
  var out = [head];
  for (var i = 0; i < n; i++) out.push(head.map(function (_, c) { return rows[i] && rows[i][c] ? "'" + rows[i][c] : ''; }));
  sh.getRange(1, 1, n + 1, head.length).setValues(out);
}
