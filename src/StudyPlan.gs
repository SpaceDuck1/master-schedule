// =====================================================================
// Study plan: Claude's day-by-day study blocks, added to the Projects tab.
// Each block gets a Done checkbox, shows on Today / Week / Due Soon, and
// goes on your calendar. Ticking Done takes it off the calendar and
// archives it, same as any other Projects row.
//
// To use: add this file to the Apps Script project (next to Code.gs and
// Interactive.gs), pick importStudyPlan in the function dropdown, and Run.
// Safe to re-run: blocks already added (or already archived) are skipped.
// =====================================================================

const STUDY_PROJECT = 'Study plan';

// [id, 'yyyy-mm-dd', start, end, title, priority, notes]
const STUDY_PLAN = [
  // Sample plan. Each id must be unique; dates in the past are skipped.
  ['0222-a', '2027-02-22', '9:00 AM', '11:00 AM', 'ECON 201: Ch. 4 first pass', 'High', 'Midterm 1 is Wed 2/24 (Ch. 1-5).'],
  ['0222-b', '2027-02-22', '7:00 PM', '8:30 PM', 'ECON 201: Ch. 5 first pass', 'High', ''],
  ['0223-a', '2027-02-23', '9:00 AM', '11:30 AM', 'ECON 201: timed practice midterm', 'High', 'No notes. List every miss.'],
  ['0223-b', '2027-02-23', '3:00 PM', '4:00 PM', 'Recruiting: case practice with a partner', 'Medium', ''],
  ['0224-a', '2027-02-24', '8:00 AM', '9:30 AM', 'ECON 201: redo misses, light review', 'High', 'No new material.'],
];

function importStudyPlan() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName('Projects');
  const col = headerIndex_(sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]);
  const tag = function (id) { return '[plan:' + id + ']'; };
  const have = rows_(ss, 'Projects').map(function (r) { return String(r['Notes'] || ''); })
    .concat(rows_(ss, ARCHIVE_TAB).map(function (r) { return String(r['Notes'] || ''); })).join(' ');
  const today = dOnly_(new Date());
  let added = 0, skipped = 0;

  STUDY_PLAN.forEach(function (it) {
    const p = it[1].split('-');
    const date = new Date(+p[0], +p[1] - 1, +p[2]);
    if (date < today || have.indexOf(tag(it[0])) >= 0) { skipped++; return; }
    const row = firstEmptyRow_(sh);
    const v = {
      'Done': false, 'Title': it[4], 'Project': STUDY_PROJECT, 'Date': date, 'Start': it[2], 'End': it[3],
      'Status': 'Not started', 'Priority': it[5], 'Notes': (it[6] ? it[6] + ' ' : '') + tag(it[0]), 'Sync to Calendar?': true,
    };
    Object.keys(v).forEach(function (h) { if (col[h] !== undefined) safeSet_(sh.getRange(row, col[h] + 1), [[v[h]]]); });
    try { syncOneRow_(sh, row); } catch (err) { }
    added++;
  });

  // So "Study plan" is a normal choice in the Project dropdown.
  const lists = ss.getSheetByName('Lists');
  const lcol = headerIndex_(lists.getRange(1, 1, 1, lists.getLastColumn()).getValues()[0]);
  if (lcol['ProjectList'] !== undefined) {
    const vals = lists.getRange(2, lcol['ProjectList'] + 1, 120, 1).getValues().map(function (r) { return r[0]; });
    if (vals.indexOf(STUDY_PROJECT) < 0) lists.getRange(2 + vals.filter(String).length, lcol['ProjectList'] + 1).setValue(STUDY_PROJECT);
  }

  refreshViews_();
  ss.toast(added + ' study blocks added' + (skipped ? ', ' + skipped + ' skipped (past or already added)' : '') + '.', 'Study plan', 10);
}
