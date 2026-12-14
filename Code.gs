// Davila Christmas Food Selection: the shared list, stored in the Google Sheet this script is attached to.
// Setup steps are in README.md.

var PEOPLE = ['Name', 'Snack 1', 'Snack 2', 'Snack 3'];
var COOKS = ['Snack', 'Who is making it'];
var MAX_PEOPLE = 40;

function doGet() {
  return reply_(function () { return {}; });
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

// Runs one request at a time, so two people can't claim the same snack.
function reply_(work) {
  var out, lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    out = work();
    out.ok = true;
  } catch (err) {
    out = { ok: false, error: err.message };
  }
  try {
    out.people = read_('People', PEOPLE).map(function (r) {
      return { name: r[0], snacks: r.slice(1).filter(String) };
    });
    out.cooks = read_('Cooks', COOKS).map(function (r) { return { snack: r[0], cook: r[1] }; });
  } catch (err) {
    out = { ok: false, error: 'The list could not be read. ' + err.message };
  }
  lock.releaseLock();
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function save_(b) {
  var name = clean_(b.name, 40);
  var snacks = (Array.isArray(b.snacks) ? b.snacks : []).map(function (s) { return clean_(s, 60); }).filter(String);
  if (!name) throw new Error('Please enter your name.');
  if (snacks.length !== 3) throw new Error('Please enter 3 snacks.');
  if (key_(snacks[0]) === key_(snacks[1]) || key_(snacks[0]) === key_(snacks[2]) || key_(snacks[1]) === key_(snacks[2]))
    throw new Error('Please pick 3 different snacks.');

  var rows = read_('People', PEOPLE), was = key_(clean_(b.editing, 40));
  var at = was ? find_(rows, was) : -1, same = find_(rows, key_(name));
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

function claim_(b) {
  var cook = clean_(b.cook, 40), k = key_(clean_(b.snack, 60)), label = '';
  if (!cook) throw new Error('Please enter your name.');
  read_('People', PEOPLE).forEach(function (r) {
    r.slice(1).forEach(function (s) { if (!label && key_(s) === k) label = s; });
  });
  if (!label) throw new Error('That snack is no longer on the list.');
  var rows = read_('Cooks', COOKS), at = find_(rows, k);
  if (at >= 0) throw new Error(rows[at][1] + ' already signed up to make that.');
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
  var sh = sheet_(name, head), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, head.length).getValues()
    .map(function (r) { return r.map(function (c) { return clean_(c, 60); }); })
    .filter(function (r) { return r[0]; });
}

function write_(name, head, rows) {
  var sh = sheet_(name, head), n = sh.getLastRow() - 1;
  if (n > 0) sh.getRange(2, 1, n, head.length).clearContent();
  if (!rows.length) return;
  // The leading ' makes Sheets keep every entry as plain text, never a formula or a date.
  sh.getRange(2, 1, rows.length, head.length).setValues(rows.map(function (r) {
    return head.map(function (_, i) { return r[i] ? "'" + r[i] : ''; });
  }));
}
