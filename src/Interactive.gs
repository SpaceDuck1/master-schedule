/**
 * Master Schedule: interactive layer.
 *
 * Adds a "Today" tab that rebuilds itself every morning, plus dropdowns,
 * checkboxes and date pickers across the sheet so you rarely have to type.
 *
 * Setup (once): paste this file next to CalendarSync.gs in Extensions >
 * Apps Script, save, reload the sheet, then click
 * Master Schedule > Set up interactive features.
 */

const TODAY_TAB = 'Today';
const LOG_TAB = 'Day Log';
const SLOT_START = 7 * 60;     // 7:00 AM
const SLOT_END = 24 * 60;      // last slot starts 11:30 PM
const SLOT_MIN = 30;
const GRID_TOP = 6;            // first time-slot row on Today
const N_SLOTS = (SLOT_END - SLOT_START) / SLOT_MIN;  // 34
const DUE_TOP = 6, DUE_ROWS = 14;
const EXP_ROW = 23, TASK_ROW = 27, HABIT_TOP = 30, HABIT_ROWS = 6;
const MAXR = 300;

const NEW_LISTS = {
  PlanOptions: ['Class', 'Study', 'Homework', 'Case Prep', 'Recruiting / Networking', 'Gym', 'Meal', 'Club', 'Work',
                'Social', 'Errands', 'Commute', 'Rest', 'Free'],
  Times: (function () {
    const out = [];
    for (let m = 6 * 60; m < 24 * 60; m += 15) out.push(fmtTime_(m));
    out.push('11:59 PM');  // for deadlines
    return out;
  })(),
  DayPatterns: ['MWF', 'TR', 'MW', 'WF', 'M', 'T', 'W', 'R', 'F', 'MTWRF', 'S', 'U'],
  ProjectList: ['Case Comp', 'Club', 'Personal', 'Research'],
  HowMet: ['Coffee chat', 'Info session', 'Career fair', 'Club event', 'LinkedIn cold reach', 'Referral', 'Class / Professor', 'Alumni event', 'Other'],
  Habits: ['Gym / workout', 'Read 20 min', 'Case or mental math practice', 'Networking outreach', '8 hours sleep', 'No impulse spending'],
  QuickTypes: ['Homework', 'Reading', 'Quiz', 'Midterm', 'Final', 'Exam', 'Paper', 'Presentation', 'Lab', 'Project task', 'Recruiting task'],
  WeekOptions: ['Study', 'Homework', 'Case Prep', 'Recruiting / Networking', 'Office Hours', 'Gym', 'Meal', 'Club', 'Work',
                'Social', 'Errands', 'Commute', 'Rest', 'Sleep'],
  Locations: ['Library', 'Home / Dorm', 'Rec Center', 'Student Union', 'Business School', 'Engineering Building', 'Coffee shop', 'Online / Zoom', 'Off campus'],
  Credits: ['1', '2', '3', '4', '5', '6'],
  Grades: ['A', 'A-', 'B+', 'B', 'B-', 'C+', 'C', 'C-', 'D', 'F', 'P', 'NP'],
  Weights: ['1%', '2%', '5%', '10%', '15%', '20%', '25%', '30%', '35%', '40%', '50%'],
  PercentDone: ['0%', '10%', '20%', '30%', '40%', '50%', '60%', '70%', '80%', '90%', '100%'],
  Merchants: ['Chipotle', 'Starbucks', "Trader Joe's", 'Target', 'Amazon', 'Uber / Lyft', 'DoorDash', 'Campus dining', 'Bookstore', 'Spotify', 'Gas', 'Rent', 'Paycheck', 'Venmo transfer'],
  Offices: ['New York', 'Los Angeles', 'San Francisco', 'Chicago', 'Boston', 'Washington DC', 'Dallas', 'Houston', 'Atlanta', 'Seattle', 'Any'],
  NextSteps: ['Research firm', 'Find alumni', 'Request coffee chat', 'Send thank-you', 'Follow up', 'Attend info session', 'Ask for referral', 'Submit application', 'Take online test', 'Case prep', 'Wait for response'],
  ClassYears: ['Summer 2027', 'Summer 2028', 'Full-time 2029'],
  Titles: ['Analyst', 'Associate', 'Consultant', 'Senior Consultant', 'Manager', 'Principal', 'Partner', 'Recruiter', 'Alum (other)'],
  SchoolConn: ['Alum', 'Same club', 'Same major', 'Professor intro', 'Friend intro', 'None'],
  Months: (function () {
    const out = [];
    for (let y = 2026; y <= 2028; y++) for (let m = 1; m <= 12; m++) out.push(y + '-' + (m < 10 ? '0' : '') + m);
    return out;
  })(),
};

const PLAN_COLORS = {
  'Class': '#cfe2f3', 'Study': '#d9d2e9', 'Homework': '#d9d2e9', 'Case Prep': '#ead1dc',
  'Recruiting / Networking': '#ead1dc', 'Gym': '#d9ead3', 'Meal': '#fff2cc', 'Club': '#fce5cd',
  'Work': '#f4cccc', 'Social': '#fce5cd', 'Errands': '#eeeeee', 'Commute': '#eeeeee', 'Rest': '#ffffff', 'Free': '#ffffff',
  'Office Hours': '#cfe2f3', 'Sleep': '#e6e6e6',
};
const CATEGORY_COLORS = {
  'Class': '#cfe2f3', 'Study': '#d9d2e9', 'Work': '#f4cccc', 'Gym': '#d9ead3', 'Club': '#fce5cd', 'Social': '#fce5cd',
  'Personal': '#fff2cc', 'Recruiting': '#ead1dc', 'Errand': '#eeeeee', 'Other': '#eeeeee',
};

// =====================================================================
// One-time setup
// =====================================================================

function setupInteractive() {
  const ss = SpreadsheetApp.getActive();
  // The imported sheet kept a different time zone from this script, which
  // shifted every time by hours when the script read it. Align them first.
  if (ss.getSpreadsheetTimeZone() !== Session.getScriptTimeZone()) {
    ss.setSpreadsheetTimeZone(Session.getScriptTimeZone());
    SpreadsheetApp.flush();
  }
  // Each step runs on its own so one Google hiccup doesn't stop the rest.
  const failed = [];
  const step = function (name, fn) {
    try { fn(); } catch (e) { failed.push(name + ': ' + e.message); console.error(name, e); }
  };
  step('Remove examples', function () { removeExamples_(ss); });
  step('Approved cuts', function () { removeApprovedCuts_(ss); });
  step('Lists', function () { addLists_(ss); });
  step('Done columns', function () { addDoneColumns_(ss); });
  step('Dropdowns', function () { upgradeTabs_(ss); });
  step('Relax dropdowns', function () { relaxValidations_(ss); });
  step('Brightspace dedupe', function () { dedupeBrightspace_(ss); });
  step('Brightspace sync defaults', function () { applyBrightspaceSyncDefaults_(ss); });
  step('Dashboard', function () { buildDashboard_(ss); });
  step('Today tab', function () { createToday_(ss); });
  step('Week tab', function () { createWeek_(ss); });
  step('Day Log', function () { createDayLog_(ss); });
  step('Archive tab', function () { createArchive_(ss); archiveDoneRows_(ss); });
  step('Triggers', function () {
    ScriptApp.getProjectTriggers().forEach(function (t) {
      if (['dailyRollover', 'onEditInstalled'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
    });
    ScriptApp.newTrigger('dailyRollover').timeBased().everyDays(1).atHour(4).create();
    ScriptApp.newTrigger('onEditInstalled').forSpreadsheet(ss).onEdit().create();
  });
  step('Fill Today', function () { buildToday(new Date()); });
  step('Fill Week', function () { renderWeek(mondayOf_(new Date())); });
  step('Habit streaks', function () { refreshDashboard(); });
  step('Hide helper columns', function () { hidePlumbing_(ss); });
  step('Tab order', function () { orderTabs_(ss); });
  step('How-to panels', function () { addHelpPanels_(ss); });
  step('Auto-sync', function () { turnOnAutoSync(); });
  step('Calendar sync', function () { syncAll(); });
  step('Menu', function () { onOpen(); });   // so new menu items show without a reload
  const log = ss.getSheetByName(LOG_TAB);
  if (log && !log.isSheetHidden()) { try { log.hideSheet(); } catch (e) { } }
  if (failed.length) {
    ss.setActiveSheet(ss.getSheetByName(TODAY_TAB));
    SpreadsheetApp.getUi().alert('Setup finished, but these steps hit an error. Run Set up / repair again; if one keeps failing, send Claude a screenshot of this box.\n\n' + failed.join('\n'));
    return;
  }
  ss.setActiveSheet(ss.getSheetByName(TODAY_TAB));
  ss.toast('Today tab, dropdowns and checkboxes are ready. Today rebuilds itself every morning around 4 AM.', 'Setup done', 10);
}

function addLists_(ss) {
  const sh = ss.getSheetByName('Lists');
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  Object.keys(NEW_LISTS).forEach(function (name) {
    let c = headers.indexOf(name) + 1;
    if (!c) { c = sh.getLastColumn() + 1; headers.push(name); }
    const vals = NEW_LISTS[name];
    sh.getRange(1, c).setValue(name).setFontWeight('bold');
    sh.getRange(2, c, 60, 1).clearContent();
    sh.getRange(2, c, vals.length, 1).setNumberFormat('@').setValues(vals.map(function (v) { return [v]; }));
  });
  sh.getRange('A20').setValue('');
  sh.getRange(1, 1).setNote('Edit any list to change its dropdown. ProjectList and Habits are yours to customize.');
}

function listRange_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName('Lists');
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const c = headers.indexOf(name) + 1;
  return sh.getRange(2, c, 120, 1);
}

/** Write values even if a cell's dropdown would reject them (script writes otherwise throw). */
function safeSet_(range, values) {
  const dv = range.getDataValidations();
  range.clearDataValidations();
  range.setValues(values);
  range.setDataValidations(dv);
  return range;
}

/** The template's "(example)" rows were only there to show the format. */
function removeExamples_(ss) {
  ['Daily Schedule', 'Courses', 'Assignments & Exams', 'Projects', 'Transactions'].forEach(function (tab) {
    const sh = ss.getSheetByName(tab);
    if (!sh || sh.getLastRow() < 2) return;
    const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues();
    for (let i = vals.length - 1; i >= 0; i--) {
      if (vals[i][0].indexOf('(example)') === 0 || vals[i][1].indexOf('(example)') === 0) sh.deleteRow(i + 2);
    }
  });
}

function ddRange_(range, allowOther) {
  return SpreadsheetApp.newDataValidation().requireValueInRange(range, true).setAllowInvalid(allowOther !== false).build();
}
function ddList_(name, allowOther) { return ddRange_(listRange_(name), allowOther); }
const DATE_RULE = function () {
  return SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(true)
    .setHelpText('Double-click to pick a date').build();
};

function upgradeTabs_(ss) {
  const firms = ss.getSheetByName('Recruiting Firms').getRange('A2:A100');
  const times = ddList_('Times', true);   // allow odd times like 9:05 AM from imports

  // tab -> {header: rule}
  const plan = {
    'Daily Schedule': { 'Date': 'date', 'Repeat Until': 'date', 'Start': 'time', 'End': 'time', 'Sync to Calendar?': 'check',
                        'Title': ddList_('WeekOptions'), 'Category': ddList_('EventCategory'), 'Location': ddList_('Locations'), 'Repeat': ddList_('Recurring') },
    'Courses': { 'Semester Start': 'date', 'Semester End': 'date', 'Start': 'time', 'End': 'time', 'Days': ddList_('DayPatterns', true),
                 'Location': ddList_('Locations'), 'Credits': ddList_('Credits'), 'Current Grade': ddList_('Grades') },
    'Assignments & Exams': { 'Date': 'date', 'Start': 'time', 'End': 'time', 'Sync to Calendar?': 'check',
                             'Course': ddRange_(ss.getSheetByName('Courses').getRange('A2:A100'), true),
                             'Type': ddList_('AssignType'), 'Status': ddList_('TaskStatus'), 'Weight %': 'pct:Weights', 'Grade': ddList_('Grades') },
    'Projects': { 'Date': 'date', 'Start': 'time', 'End': 'time', 'Project': ddList_('ProjectList'), 'Sync to Calendar?': 'check',
                  'Status': ddList_('TaskStatus'), 'Priority': ddList_('Priority'), '% Done': 'pct:PercentDone' },
    'Transactions': { 'Date': 'date', 'Description': ddList_('Merchants'), 'Category': ddList_('TxnCategory'), 'Type': ddList_('TxnType'), 'Payment Method': ddList_('Payment') },
    'Recruiting Firms': { 'App Opens': 'date', 'Deadline': 'date', 'Next Step Date': 'date', 'Tier': ddList_('FirmTier'), 'Status': ddList_('AppStatus'),
                          'Target Class Year': ddList_('ClassYears'), 'Offices of Interest': ddList_('Offices'), 'Next Step': ddList_('NextSteps') },
    'Recruiting Timeline': { 'Date': 'date', 'Start': 'time', 'End': 'time', 'Firm (if any)': ddRange_(firms, true), 'Sync to Calendar?': 'check',
                             'Phase': ddList_('Phase'), 'Status': ddList_('TaskStatus') },
    'Networking': { 'Date': 'date', 'Follow-up Date': 'date', 'Firm': ddRange_(firms, true), 'How We Met': ddList_('HowMet'), 'Thank-you Sent?': 'check',
                    'Title / Office': ddList_('Titles'), 'School Connection': ddList_('SchoolConn') },
  };

  Object.keys(plan).forEach(function (tab) {
    const sh = ss.getSheetByName(tab);
    if (!sh) return;
    const col = headerIndex_(sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]);
    Object.keys(plan[tab]).forEach(function (h) {
      if (col[h] === undefined) return;
      const rng = sh.getRange(2, col[h] + 1, MAXR - 1, 1);
      const rule = plan[tab][h];
      if (rule === 'date') {
        rng.setDataValidation(DATE_RULE());
      } else if (rule === 'check') {
        const vals = rng.getValues().map(function (r) { return [r[0] === true || String(r[0]).trim() === 'Yes']; });
        rng.clearDataValidations().insertCheckboxes();
        rng.setValues(vals);
      } else if (rule === 'time') {
        // Turn existing time values into the same text the dropdown uses.
        // Use what the cell shows (e.g. "7:00 am"), never the raw time value,
        // so time zone differences can't shift anything.
        const vals = rng.getDisplayValues().map(function (r) {
          const m = toMinutes_(r[0]);
          return [m === null ? '' : fmtTime_(m)];
        });
        rng.clearDataValidations().setNumberFormat('@').setValues(vals);
        rng.setDataValidation(times);
      } else if (typeof rule === 'string' && rule.indexOf('pct:') === 0) {
        // Percent dropdown: store the text ("10%") as a number so math still works.
        const vals = rng.getValues().map(function (r) {
          const v = r[0];
          if (v === '' || v === null) return [''];
          const n = typeof v === 'number' ? v : parseFloat(String(v)) / 100;
          return [isNaN(n) ? '' : Math.round(n * 100) + '%'];
        });
        rng.clearDataValidations().setNumberFormat('@').setValues(vals);
        rng.setDataValidation(ddList_(rule.slice(4)));
      } else {
        rng.setDataValidation(rule);
      }
    });
  });

  const bud = ss.getSheetByName('Budget');
  if (bud) bud.getRange('B2').setNumberFormat('@').setValue(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM'))
    .setDataValidation(ddList_('Months')).setNote('Pick a month to view.');

  const aq = ss.getSheetByName('Assignments & Exams');
  aq.getRange(1, 1, 1, aq.getLastColumn()).getValues()[0].forEach(function (h, i) {
    if (h === 'Status') aq.getRange(1, i + 1).setNote('Tip: check items off on the Today tab and this updates automatically.');
  });
}

// =====================================================================
// Today tab layout
// =====================================================================

function createToday_(ss) {
  let sh = ss.getSheetByName(TODAY_TAB);
  if (sh) ss.deleteSheet(sh);
  sh = ss.insertSheet(TODAY_TAB, 0);
  sh.setTabColor('#cc0000');
  sh.setHiddenGridlines(true);

  const widths = { 1: 80, 2: 230, 3: 170, 4: 20, 5: 20, 6: 40, 7: 250, 8: 120, 9: 110, 10: 110, 11: 70, 12: 20 };
  Object.keys(widths).forEach(function (c) { sh.setColumnWidth(Number(c), widths[c]); });

  sh.getRange('A1').setValue('TODAY').setFontSize(22).setFontWeight('bold').setFontColor('#1f3864');
  sh.getRange('B1').setFormula('=TEXT(B2,"dddd, mmmm d")').setFontSize(14).setFontColor('#666666').setVerticalAlignment('bottom');

  sh.getRange('A2').setValue('Showing:').setFontWeight('bold').setHorizontalAlignment('right');
  sh.getRange('B2').setDataValidation(DATE_RULE()).setNumberFormat('ddd mmm d, yyyy')
    .setBackground('#fff2cc').setFontWeight('bold').setNote('Double-click to jump to any date.');
  sh.getRange('C2').setValue('◀ Previous day').setHorizontalAlignment('right');
  sh.getRange('D2').insertCheckboxes();
  sh.getRange('F2').insertCheckboxes();
  sh.getRange('G2').setValue('Next day ▶');
  sh.getRange('H2').insertCheckboxes();
  sh.getRange('I2').setValue('Back to today');

  section_(sh, 'A4:C4', 'SCHEDULE');
  sh.getRange('A5:C5').setValues([['Time', 'Fixed (classes, deadlines)', 'Your blocks (pick)']]);
  sh.getRange('A5:C5').setFontWeight('bold').setBackground('#d9e2f3');
  sh.getRange('C5').setNote('Same as the Week tab: pick an activity and it goes on your calendar.');
  const times = [];
  for (let i = 0; i < N_SLOTS; i++) times.push([fmtTime_(SLOT_START + i * SLOT_MIN)]);
  sh.getRange(GRID_TOP, 1, N_SLOTS, 1).setNumberFormat('@').setValues(times).setFontColor('#666666');
  sh.getRange(GRID_TOP, 3, N_SLOTS, 1).setDataValidation(ddList_('WeekOptions'));
  sh.getRange(GRID_TOP, 1, N_SLOTS, 3).setBorder(null, null, true, null, null, true, '#e0e0e0', SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange(GRID_TOP, 2, N_SLOTS, 1).setWrap(true).setFontSize(9);

  // Plan colors
  const rules = [];
  Object.keys(PLAN_COLORS).forEach(function (k) {
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(k).setBackground(PLAN_COLORS[k])
      .setRanges([sh.getRange(GRID_TOP, 3, N_SLOTS, 1)]).build());
  });

  section_(sh, 'F4:K4', 'DUE SOON (next 3 days + overdue)  ✓ check to mark done');
  sh.getRange('F5:K5').setValues([['Done', 'Item', 'Due', 'From', 'Course / Firm', '']]).setFontWeight('bold').setBackground('#d9e2f3');
  sh.getRange(DUE_TOP, 7, DUE_ROWS, 1).setWrap(true);
  sh.getRange(DUE_TOP, 8, DUE_ROWS, 1).setNumberFormat('ddd m/d');
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($H6<>"",$H6<$B$2)')
    .setFontColor('#cc0000').setBold(true).setRanges([sh.getRange(DUE_TOP, 7, DUE_ROWS, 2)]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$H6=$B$2')
    .setBackground('#fce5cd').setRanges([sh.getRange(DUE_TOP, 7, DUE_ROWS, 2)]).build());

  section_(sh, 'F21:K21', 'QUICK ADD EXPENSE');
  sh.getRange('G22:K22').setValues([['Description', 'Category', 'Amount', 'Paid with', 'Log it ✓']]).setFontWeight('bold').setBackground('#d9e2f3');
  inputStyle_(sh.getRange('G23:J23'));
  sh.getRange('H23').setDataValidation(ddList_('TxnCategory'));
  sh.getRange('G23').setDataValidation(ddList_('Merchants'));
  sh.getRange('I23').setNumberFormat('"$"#,##0.00');
  sh.getRange('J23').setDataValidation(ddList_('Payment'));
  sh.getRange('K23').insertCheckboxes();

  section_(sh, 'F25:K25', 'QUICK ADD ASSIGNMENT / TASK');
  sh.getRange('G26:K26').setValues([['Title', 'Type', 'Course / Project / Firm', 'Due date', 'Add it ✓']]).setFontWeight('bold').setBackground('#d9e2f3');
  inputStyle_(sh.getRange('G27:J27'));
  sh.getRange('H27').setDataValidation(ddList_('QuickTypes'));
  sh.getRange('I27').setNote('Pick a course for schoolwork, a project for Project task, or type a firm for Recruiting task.');
  sh.getRange('J27').setDataValidation(DATE_RULE()).setNumberFormat('ddd m/d');
  sh.getRange('K27').insertCheckboxes();
  sh.getRange('I27').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInRange(ss.getSheetByName('Courses').getRange('A2:A50'), true).setAllowInvalid(true).build());

  section_(sh, 'F29:K29', 'HABITS');
  sh.getRange(HABIT_TOP, 6, HABIT_ROWS, 1).insertCheckboxes();
  sh.getRange(HABIT_TOP, 7, HABIT_ROWS, 1).setFormulas(
    Array.from({ length: HABIT_ROWS }, function (_, i) { return ['=Lists!' + colLetter_(listRange_('Habits').getColumn()) + (i + 2)]; }));
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$F' + HABIT_TOP + '=TRUE')
    .setFontColor('#38761d').setStrikethrough(true).setRanges([sh.getRange(HABIT_TOP, 7, HABIT_ROWS, 1)]).build());
  sh.getRange('G36').setValue('Habit streak data is saved in the Day Log tab.').setFontStyle('italic').setFontColor('#999999');

  section_(sh, 'F38:K38', 'MONEY');
  sh.getRange('G39').setValue('Spent on this day');
  sh.getRange('I39').setFormula('=SUMIFS(Transactions!E:E,Transactions!D:D,"Expense",Transactions!A:A,B2)').setNumberFormat('"$"#,##0.00');
  sh.getRange('G40').setValue('Left in this month\'s budget');
  sh.getRange('I40').setFormula('=SUM(Budget!B5:B18)-SUMIFS(Transactions!E:E,Transactions!D:D,"Expense",Transactions!A:A,">="&EOMONTH(TODAY(),-1)+1,Transactions!A:A,"<="&EOMONTH(TODAY(),0))').setNumberFormat('"$"#,##0.00;[Red]-"$"#,##0.00');

  sh.setConditionalFormatRules(rules);
  sh.setFrozenRows(2);
}

function section_(sh, a1, text) {
  const r = sh.getRange(a1);
  r.merge().setValue(text).setFontWeight('bold').setFontColor('#ffffff').setBackground('#1f3864');
}
function inputStyle_(r) { r.setBackground('#fff2cc').setBorder(true, true, true, true, true, true, '#bfbfbf', SpreadsheetApp.BorderStyle.SOLID); }

function createDayLog_(ss) {
  let sh = ss.getSheetByName(LOG_TAB);
  if (!sh) {
    sh = ss.insertSheet(LOG_TAB);
    sh.getRange('A1:E1').setValues([['Date', 'Plan', 'Notes', 'Habits done', 'Habits (JSON)']]).setFontWeight('bold');
    sh.setTabColor('#999999');
    sh.hideSheet();
  }
}

// =====================================================================
// Building a day
// =====================================================================

function dailyRollover() {
  try { if (PropertiesService.getDocumentProperties().getProperty('BRIGHTSPACE_ICS')) importBrightspace(); } catch (e) { }
  try { syncAll(); } catch (e) { }
  buildToday(new Date());
  try { renderWeek(mondayOf_(new Date())); } catch (e) { }
  try { updateHabitStreaks_(SpreadsheetApp.getActive()); } catch (e) { console.error('habit streaks', e); }
}

function buildToday(day) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(TODAY_TAB);
  if (!sh) return;
  day = new Date(day.getFullYear(), day.getMonth(), day.getDate());

  sh.getRange('B2').setValue(day);
  sh.getRange('D2').setValue(false); sh.getRange('F2').setValue(false); sh.getRange('H2').setValue(false);

  // ---- fixed schedule ----
  const events = eventsOn_(ss, day, true);
  const fixed = [], bg = [];
  for (let i = 0; i < N_SLOTS; i++) {
    const s = SLOT_START + i * SLOT_MIN, e = s + SLOT_MIN;
    const here = events.filter(function (ev) { return ev.start < e && ev.end > s; });
    fixed.push([here.map(function (ev) {
      return ev.start >= s ? ev.label + ' (' + fmtTime_(ev.start) + '–' + fmtTime_(ev.end) + ')' : '⋮ ' + ev.label;
    }).join('  /  ')]);
    bg.push([here.length ? (here[0].color || '#eeeeee') : null]);
  }
  sh.getRange(GRID_TOP, 2, N_SLOTS, 1).setValues(fixed).setBackgrounds(bg);

  // Your blocks (same rows the Week tab edits).
  const mine = rows_(ss, 'Daily Schedule').filter(function (r) {
    return String(r['Notes'] || '').indexOf(WEEK_TAG) >= 0 && r['Date'] instanceof Date && sameDay_(r['Date'], day);
  });
  const own = [];
  for (let i = 0; i < N_SLOTS; i++) {
    const s0 = SLOT_START + i * SLOT_MIN;
    const hit = mine.filter(function (r) { const a = toMinutes_(r['Start']), b = toMinutes_(r['End']); return a !== null && b !== null && a < s0 + SLOT_MIN && b > s0; })[0];
    own.push([hit ? String(hit['Title']) : '']);
  }
  safeSet_(sh.getRange(GRID_TOP, 3, N_SLOTS, 1), own);

  const allDay = events.filter(function (ev) { return ev.allDay; }).map(function (ev) { return ev.label; });
  sh.getRange('C1').setValue(allDay.length ? 'All day: ' + allDay.join(', ') : '').setFontColor('#1f3864').setFontStyle('italic');

  // ---- due soon ----
  const due = dueSoon_(ss, day).slice(0, DUE_ROWS);
  sh.getRange(DUE_TOP, 6, DUE_ROWS, 6).clearContent().clearDataValidations();
  sh.getRange(DUE_TOP, 12, DUE_ROWS, 1).clearContent();
  if (due.length) {
    sh.getRange(DUE_TOP, 6, due.length, 1).insertCheckboxes().setValue(false);
    sh.getRange(DUE_TOP, 7, due.length, 4).setValues(due.map(function (d) { return [d.title, d.date, d.from, d.ctx]; }));
    sh.getRange(DUE_TOP, 12, due.length, 1).setValues(due.map(function (d) { return [d.ref]; }));
  } else {
    sh.getRange(DUE_TOP, 7).setValue('Nothing due. Nice.');
  }
  sh.hideColumns(12);

  loadDay_(sh, day);
}

/** Timed and all-day items for a date: classes, Daily Schedule (with repeats), and timed deadlines. */
function eventsOn_(ss, day, skipWeekRows) {
  const out = [];
  const letter = 'UMTWRFS'.charAt(day.getDay());

  rows_(ss, 'Courses').forEach(function (r) {
    if (!r['Course Code'] || String(r['Course Name']).indexOf('(example)') === 0) return;
    if (String(r['Days'] || '').toUpperCase().indexOf(letter) < 0) return;
    if (r['Semester Start'] instanceof Date && day < dOnly_(r['Semester Start'])) return;
    if (r['Semester End'] instanceof Date && day > dOnly_(r['Semester End'])) return;
    const s = toMinutes_(r['Start']), e = toMinutes_(r['End']);
    if (s === null) return;
    out.push({ label: r['Course Code'] + (r['Location'] ? ' @ ' + r['Location'] : ''), start: s, end: e === null ? s + 50 : e, color: CATEGORY_COLORS['Class'] });
  });

  rows_(ss, 'Daily Schedule').forEach(function (r) {
    const t = String(r['Title'] || '');
    if (!t || t.indexOf('(example)') === 0 || !(r['Date'] instanceof Date)) return;
    if (skipWeekRows && String(r['Notes'] || '').indexOf(WEEK_TAG) >= 0 && sameDay_(r['Date'], day)) return;
    if (!occursOn_(dOnly_(r['Date']), String(r['Repeat'] || 'None'), r['Repeat Until'], day)) return;
    const s = toMinutes_(r['Start']), e = toMinutes_(r['End']);
    const label = t + (r['Location'] ? ' @ ' + r['Location'] : '');
    if (s === null) out.push({ label: label, allDay: true, start: -1, end: -1 });
    else out.push({ label: label, start: s, end: e === null || e <= s ? s + 60 : e, color: CATEGORY_COLORS[r['Category']] });
  });

  [['Assignments & Exams', 'Course'], ['Projects', 'Project'], ['Recruiting Timeline', 'Firm (if any)']].forEach(function (p) {
    rows_(ss, p[0]).forEach(function (r) {
      const t = String(r['Title'] || '');
      if (!t || t.charAt(0) === '(' || !(r['Date'] instanceof Date) || !sameDay_(r['Date'], day)) return;
      if (r['Done'] === true || r['Status'] === 'Done') return;
      const s = toMinutes_(r['Start']), e = toMinutes_(r['End']);
      if (s === null && e === null) return;   // untimed items show in Due Soon instead
      const st = s !== null ? s : e - 30, en = e !== null && e > st ? e : st + 60;
      const isExam = /Midterm|Final|Exam/.test(String(r['Type'] || ''));
      out.push({ label: (r[p[1]] ? '[' + r[p[1]] + '] ' : '') + (r['Type'] ? r['Type'] + ': ' : '') + t,
                 start: st, end: en, color: isExam ? '#f4cccc' : '#fff2cc' });
    });
  });

  out.sort(function (a, b) { return a.start - b.start; });
  return out;
}

/** Redraw the week and day currently shown (keeps whatever week/day you navigated to). */
function refreshViews_() {
  const ss = SpreadsheetApp.getActive();
  try {
    const wk = ss.getSheetByName(WEEK_TAB);
    const shown = wk && wk.getRange('B2').getValue();
    renderWeek(mondayOf_(shown instanceof Date ? shown : new Date()));
  } catch (err) { console.error('week refresh', err); }
  try {
    const td = ss.getSheetByName(TODAY_TAB);
    const day = td && td.getRange('B2').getValue();
    buildToday(day instanceof Date ? day : new Date());
  } catch (err) { console.error('today refresh', err); }
}

function occursOn_(start, repeat, until, day) {
  if (day < start) return false;
  if (until instanceof Date && day > dOnly_(until)) return false;
  const diff = Math.round((day - start) / 86400000);
  switch (repeat) {
    case 'Daily': return true;
    case 'Weekly': return diff % 7 === 0;
    case 'Biweekly': return diff % 14 === 0;
    case 'Monthly': return day.getDate() === start.getDate();
    default: return diff === 0;
  }
}

function dueSoon_(ss, day) {
  const horizon = new Date(day.getTime() + 3 * 86400000);
  const items = [];
  [['Assignments & Exams', 'Course'], ['Projects', 'Project'], ['Recruiting Timeline', 'Firm (if any)']].forEach(function (p) {
    rows_(ss, p[0]).forEach(function (r) {
      const t = String(r['Title'] || '');
      if (!t || t.charAt(0) === '(' || !(r['Date'] instanceof Date) || r['Status'] === 'Done') return;
      const d = dOnly_(r['Date']);
      if (d > horizon) return;
      items.push({ title: (r['Type'] ? r['Type'] + ': ' : '') + t, date: d, from: p[0], ctx: r[p[1]] || '', ref: p[0] + '|' + r._row });
    });
  });
  rows_(ss, 'Networking').forEach(function (r) {
    if (!r['Name'] || !(r['Follow-up Date'] instanceof Date)) return;
    const d = dOnly_(r['Follow-up Date']);
    if (d > horizon) return;
    items.push({ title: 'Follow up with ' + r['Name'], date: d, from: 'Networking', ctx: r['Firm'] || '', ref: 'Networking|' + r._row });
  });
  rows_(ss, 'Recruiting Firms').forEach(function (r) {
    if (!r['Firm'] || ['Rejected', 'Declined', 'Not applying', 'Offer'].indexOf(r['Status']) >= 0) return;
    if (r['Deadline'] instanceof Date && dOnly_(r['Deadline']) <= horizon && dOnly_(r['Deadline']) >= day)
      items.push({ title: 'Application deadline', date: dOnly_(r['Deadline']), from: 'Recruiting Firms', ctx: r['Firm'], ref: '' });
    if (r['Next Step Date'] instanceof Date && dOnly_(r['Next Step Date']) <= horizon && r['Next Step'])
      items.push({ title: String(r['Next Step']), date: dOnly_(r['Next Step Date']), from: 'Recruiting Firms', ctx: r['Firm'], ref: 'Recruiting Firms|' + r._row });
  });
  items.sort(function (a, b) { return a.date - b.date; });
  return items;
}

// =====================================================================
// Edits on the Today tab
// =====================================================================

/**
 * Runs on every edit (installed by setup so it may touch your calendar).
 * Today tab: navigation, check-offs, quick add. Other tabs: Done / Status /
 * Sync to Calendar? edits update the calendar right away.
 */
function onEditInstalled(e) { handleEdit_(e); }

function handleEdit_(e) {
  const sh = e.range.getSheet();
  if (sh.getName() === WEEK_TAB) return handleWeekEdit_(e);
  if (sh.getName() === INBOX_TAB) return handleInboxEdit_(e);
  if (sh.getName() === ARCHIVE_TAB) return handleArchiveEdit_(e);
  if (sh.getName() !== TODAY_TAB) return handleTabEdit_(e);
  const r = e.range.getRow(), c = e.range.getColumn();
  const cur = sh.getRange('B2').getValue();
  const checked = e.range.getValue() === true;

  if (r === 2 && c === 2 && cur instanceof Date) return buildToday(cur);
  if (r === 2 && checked && cur instanceof Date) {
    if (c === 4) return buildToday(new Date(cur.getTime() - 86400000));
    if (c === 6) return buildToday(new Date(cur.getTime() + 86400000));
    if (c === 8) return buildToday(new Date());
  }

  if (r >= GRID_TOP && r < GRID_TOP + N_SLOTS && c === 3 && cur instanceof Date) {
    const vals = sh.getRange(GRID_TOP, 3, N_SLOTS, 1).getValues().map(function (x) { return String(x[0] || '').trim(); });
    saveDayBlocks_(cur, vals, null);
    return buildToday(cur);
  }
  if (r >= HABIT_TOP && r < HABIT_TOP + HABIT_ROWS && c === 6) return saveDay_(sh);

  if (c === 6 && r >= DUE_TOP && r < DUE_TOP + DUE_ROWS && checked) {
    markDone_(SpreadsheetApp.getActive(), String(sh.getRange(r, 12).getValue()));
    return buildToday(cur);
  }
  if (r === EXP_ROW && c === 11 && checked) return quickExpense_(sh, cur);
  if (r === TASK_ROW && c === 11 && checked) return quickTask_(sh, cur);
}

function markDone_(ss, ref) {
  const parts = ref.split('|');
  if (parts.length !== 2) return;
  const sh = ss.getSheetByName(parts[0]);
  const row = Number(parts[1]);
  const col = headerIndex_(sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]);
  if (parts[0] === 'Networking') sh.getRange(row, col['Follow-up Date'] + 1).clearContent();
  else if (parts[0] === 'Recruiting Firms') sh.getRange(row, col['Next Step Date'] + 1).clearContent();
  else completeRow_(sh, row, col, true);
}

/**
 * Mark a row done (or not): ticks Done, sets Status, and takes it off / puts it back on the calendar.
 * Done rows on the task tabs then move to the Archive tab.
 */
function completeRow_(sh, row, col, done) {
  if (col['Done'] !== undefined) sh.getRange(row, col['Done'] + 1).setValue(done);
  if (col['Status'] !== undefined) {
    const st = sh.getRange(row, col['Status'] + 1);
    if (done) safeSet_(st, [['Done']]);
    else if (st.getValue() === 'Done') safeSet_(st, [['Not started']]);
  }
  try { syncOneRow_(sh, row); } catch (err) { /* calendar not authorized yet */ }
  if (done && ARCHIVE_FROM.indexOf(sh.getName()) >= 0) archiveRow_(sh, row, col);
}

function handleTabEdit_(e) {
  const sh = e.range.getSheet();
  const tab = sh.getName();
  if ((!SYNC_TABS[tab] && tab !== 'Courses') || e.range.getRow() < 2) return;
  const col = headerIndex_(sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]);
  const c0 = e.range.getColumn() - 1, nc = e.range.getNumColumns();
  const touches = function (h) { return col[h] !== undefined && col[h] >= c0 && col[h] < c0 + nc; };
  // Anything that changes what's on a day redraws the Week and Today views right away.
  const viewCols = ['Title', 'Date', 'Start', 'End', 'Done', 'Status', 'Repeat', 'Repeat Until', 'Days', 'Course Code',
    'Semester Start', 'Semester End', 'Location', 'Category', 'Type', 'Course', 'Project', 'Firm (if any)'];
  if (viewCols.some(touches)) refreshViews_();
  if (!SYNC_TABS[tab]) return;
  // Bottom-up, because a finished row moves to Archive and the rows below shift up.
  for (let r = e.range.getRow() + e.range.getNumRows() - 1; r >= e.range.getRow(); r--) {
    if (touches('Done')) {
      if (!sh.getRange(r, col['Title'] + 1).getValue()) continue;
      completeRow_(sh, r, col, sh.getRange(r, col['Done'] + 1).getValue() === true);
    } else if (touches('Status')) {
      completeRow_(sh, r, col, sh.getRange(r, col['Status'] + 1).getValue() === 'Done');
    } else if (touches('Sync to Calendar?')) {
      try { syncOneRow_(sh, r); } catch (err) { }
    }
  }
}

/** Adds a "Done" checkbox as the first column of the task tabs. */
function addDoneColumns_(ss) {
  ['Assignments & Exams', 'Projects', 'Recruiting Timeline'].forEach(function (tab) {
    const sh = ss.getSheetByName(tab);
    if (!sh) return;
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    if (headers.indexOf('Done') >= 0) return;
    sh.insertColumnBefore(1);
    sh.getRange(1, 2).copyTo(sh.getRange(1, 1), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    sh.getRange(1, 1).setValue('Done');
    sh.setColumnWidth(1, 50);
    const st = headerIndex_(sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0])['Status'];
    const n = MAXR - 1;
    const statuses = sh.getRange(2, st + 1, n, 1).getValues();
    sh.getRange(2, 1, n, 1).insertCheckboxes().setValues(statuses.map(function (r) { return [r[0] === 'Done']; }));
    sh.setFrozenColumns(0);
  });
}

/** Turn every dropdown into a suggestion: you can still type anything (shows a small warning corner). */
function relaxValidations_(ss) {
  ['Daily Schedule', 'Courses', 'Assignments & Exams', 'Projects', 'Transactions', 'Recruiting Firms', 'Recruiting Timeline', 'Networking'].forEach(function (tab) {
    const sh = ss.getSheetByName(tab);
    if (!sh) return;
    const rng = sh.getRange(2, 1, MAXR - 1, sh.getLastColumn());
    const dvs = rng.getDataValidations().map(function (row) {
      return row.map(function (dv) {
        if (!dv) return null;
        if (dv.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.CHECKBOX) return dv;
        return dv.copy().setAllowInvalid(true).build();
      });
    });
    rng.setDataValidations(dvs);
  });
}

/** Remove repeated Brightspace rows (same [bs:id]); keeps the first one. */
function dedupeBrightspace_(ss) {
  const sh = ss.getSheetByName('Assignments & Exams');
  if (!sh || sh.getLastRow() < 2) return 0;
  const col = headerIndex_(sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]);
  const notes = sh.getRange(2, col['Notes'] + 1, sh.getLastRow() - 1, 1).getValues();
  const ids = sh.getRange(2, col['Event ID'] + 1, sh.getLastRow() - 1, 1).getValues();
  const seen = {}, drop = [];
  notes.forEach(function (n, i) {
    const m = String(n[0]).match(/\[bs:([^\]]+)\]/);
    if (!m) return;
    if (seen[m[1]]) drop.push(i + 2); else seen[m[1]] = true;
  });
  let cal = null;
  for (let k = drop.length - 1; k >= 0; k--) {
    const id = String(ids[drop[k] - 2][0] || '');
    if (id) { try { cal = cal || getCalendar_(); deleteEvent_(cal, id); } catch (e) { } }
    sh.deleteRow(drop[k]);
  }
  return drop.length;
}

function quickExpense_(sh, day) {
  const v = sh.getRange('G23:J23').getValues()[0];
  const amt = Number(v[2]);
  if (!v[0] || !v[1] || !amt) {
    sh.getRange('K23').setValue(false);
    SpreadsheetApp.getActive().toast('Fill in description, category and amount first.', 'Quick add', 5);
    return;
  }
  const income = ['Paycheck', 'Family Support', 'Scholarship', 'Other Income'].indexOf(v[1]) >= 0;
  const tx = SpreadsheetApp.getActive().getSheetByName('Transactions');
  const row = firstEmptyRow_(tx);
  safeSet_(tx.getRange(row, 1, 1, 6), [[day instanceof Date ? day : new Date(), v[0], v[1], income ? 'Income' : 'Expense', amt, v[3] || '']]);
  sh.getRange('G23:J23').clearContent();
  sh.getRange('K23').setValue(false);
  SpreadsheetApp.getActive().toast('Logged $' + amt.toFixed(2) + ' for ' + v[0], 'Expense added', 4);
}

function quickTask_(sh, day) {
  const ss = SpreadsheetApp.getActive();
  const v = sh.getRange('G27:J27').getValues()[0];
  const title = v[0], type = v[1], ctx = v[2], due = v[3];
  if (!title || !type || !(due instanceof Date)) {
    sh.getRange('K27').setValue(false);
    ss.toast('Fill in title, type and due date first.', 'Quick add', 5);
    return;
  }
  let tab, values;
  if (type === 'Project task') {
    tab = 'Projects';
    values = { 'Title': title, 'Project': ctx, 'Date': due, 'Status': 'Not started', 'Priority': 'Medium', 'Sync to Calendar?': true };
  } else if (type === 'Recruiting task') {
    tab = 'Recruiting Timeline';
    values = { 'Title': title, 'Phase': 'Networking', 'Date': due, 'Firm (if any)': ctx, 'Status': 'Not started', 'Sync to Calendar?': true };
  } else {
    tab = 'Assignments & Exams';
    values = { 'Title': title, 'Course': ctx, 'Date': due, 'Type': type, 'Status': 'Not started', 'Sync to Calendar?': true };
  }
  const t = ss.getSheetByName(tab);
  const col = headerIndex_(t.getRange(1, 1, 1, t.getLastColumn()).getValues()[0]);
  const row = firstEmptyRow_(t);
  Object.keys(values).forEach(function (h) { if (col[h] !== undefined) safeSet_(t.getRange(row, col[h] + 1), [[values[h]]]); });
  sh.getRange('G27:J27').clearContent();
  sh.getRange('K27').setValue(false);
  try { syncOneRow_(t, row); } catch (err) { }
  ss.toast('Added to ' + tab + ' and your calendar.', 'Task added', 5);
  buildToday(day);
}

// =====================================================================
// Saving per-day plan, notes and habits (Day Log tab)
// =====================================================================

function dayKey_(d) { return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'); }

function saveDay_(sh) {
  const day = sh.getRange('B2').getValue();
  if (!(day instanceof Date)) return;
  const habits = sh.getRange(HABIT_TOP, 6, HABIT_ROWS, 2).getValues();
  const done = habits.filter(function (h) { return h[0] === true; }).map(function (h) { return h[1]; }).join(', ');
  const rowVals = [dayKey_(day), '', '', done, JSON.stringify(habits.map(function (h) { return h[0] === true; }))];

  const log = SpreadsheetApp.getActive().getSheetByName(LOG_TAB);
  const keys = log.getLastRow() > 1 ? log.getRange(2, 1, log.getLastRow() - 1, 1).getDisplayValues().map(function (k) { return k[0]; }) : [];
  const i = keys.indexOf(rowVals[0]);
  const row = i >= 0 ? i + 2 : log.getLastRow() + 1;
  log.getRange(row, 1).setNumberFormat('@');
  log.getRange(row, 1, 1, 5).setValues([rowVals]);
  // Update the Dashboard streaks right away instead of waiting for the hourly sync.
  try { updateHabitStreaks_(SpreadsheetApp.getActive()); } catch (e) { console.error('habit streaks', e); }
}

function loadDay_(sh, day) {
  const log = SpreadsheetApp.getActive().getSheetByName(LOG_TAB);
  let habits = null;
  if (log && log.getLastRow() > 1) {
    const data = log.getRange(2, 1, log.getLastRow() - 1, 5).getDisplayValues();
    const hit = data.filter(function (r) { return r[0] === dayKey_(day); })[0];
    if (hit) {
      try { habits = JSON.parse(hit[4]); } catch (e) { }
    }
  }
  sh.getRange(HABIT_TOP, 6, HABIT_ROWS, 1).setValues(Array.from({ length: HABIT_ROWS }, function (_, i) { return [!!(habits && habits[i])]; }));
}

// =====================================================================
// Helpers
// =====================================================================

function rows_(ss, tab) {
  const sh = ss.getSheetByName(tab);
  if (!sh || sh.getLastRow() < 2) return [];
  const data = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  const h = data[0];
  const out = [];
  for (let i = 1; i < data.length; i++) {
    const o = { _row: i + 1 };
    h.forEach(function (name, j) { o[String(name).trim()] = data[i][j]; });
    out.push(o);
  }
  return out;
}

function firstEmptyRow_(sh) {
  // A row counts as empty when every cell is blank or an unticked checkbox
  // (tabs with a Done column have FALSE in column A on every row).
  // Only look at the data columns, not the How-to panel off to the right.
  const headers = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0];
  let width = headers.indexOf('HOW TO USE');
  if (width < 0) width = headers.length;
  while (width > 1 && headers[width - 1] === '') width--;
  const a = sh.getRange(2, 1, Math.max(sh.getMaxRows() - 1, 1), Math.max(width, 1)).getValues();
  for (let i = 0; i < a.length; i++) {
    if (a[i].every(function (v) { return v === '' || v === null || v === false; })) return i + 2;
  }
  sh.insertRowAfter(sh.getMaxRows());
  return sh.getMaxRows();
}

/** Minutes after midnight from a Date (time cell) or text like "7:30 AM"; null if blank. */
function toMinutes_(v) {
  if (v instanceof Date) return v.getHours() * 60 + v.getMinutes();
  const m = String(v || '').trim().match(/^(\d{1,2}):(\d{2})\s*([AaPp][Mm])?$/);
  if (!m) return null;
  let h = Number(m[1]) % 12;
  if (!m[3]) h = Number(m[1]);
  else if (/p/i.test(m[3])) h += 12;
  return h * 60 + Number(m[2]);
}

function fmtTime_(mins) {
  const h = Math.floor(mins / 60) % 24, m = mins % 60;
  return ((h % 12) || 12) + ':' + (m < 10 ? '0' : '') + m + ' ' + (h < 12 ? 'AM' : 'PM');
}

function dOnly_(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
function sameDay_(a, b) { return a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth() && a.getDate() === b.getDate(); }
function colLetter_(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }

// =====================================================================
// Import classes from your existing Google Calendar
// =====================================================================

/**
 * Looks at the next 14 days on your own calendars (not "Master Schedule"),
 * finds repeating timed events, and adds each one to the Courses tab with
 * its days, times and location. Titles that look like a course code
 * (e.g. "ECON 201", "CS-1110") are treated as classes; other repeating
 * events go to Daily Schedule as weekly items so nothing is lost.
 */
function importClassesFromCalendar() {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const mins = function (d) { const p = Utilities.formatDate(d, tz, 'H:mm').split(':'); return Number(p[0]) * 60 + Number(p[1]); };
  const dayOf = function (d) { return 'UMTWRFS'.charAt(Number(Utilities.formatDate(d, tz, 'u')) % 7); };
  const start = new Date(); start.setHours(0, 0, 0, 0);
  const end = new Date(start.getTime() + 14 * 86400000);
  const groups = {};

  CalendarApp.getAllOwnedCalendars().forEach(function (cal) {
    if (cal.getName() === CALENDAR_NAME) return;
    cal.getEvents(start, end).forEach(function (ev) {
      if (ev.isAllDayEvent() || !ev.isRecurringEvent()) return;
      const title = ev.getTitle().trim();
      const s = ev.getStartTime(), e = ev.getEndTime();
      const key = title + '|' + mins(s);
      const g = groups[key] || (groups[key] = { title: title, sm: mins(s), em: mins(e), days: {}, location: ev.getLocation() || '' });
      const L = dayOf(s);
      if (!g.days[L] || s < g.days[L]) g.days[L] = s;   // first date seen on each weekday
    });
  });

  const order = 'MTWRFSU';
  const courseRe = /\b[A-Z]{2,5}\s?-?\d{2,4}[A-Z]?\b/;
  const courses = ss.getSheetByName('Courses'), daily = ss.getSheetByName('Daily Schedule');
  const cRows = rows_(ss, 'Courses');
  const haveD = rows_(ss, 'Daily Schedule').map(function (r) { return String(r['Title']); });
  let nC = 0, nU = 0, nD = 0;

  Object.keys(groups).forEach(function (k) {
    const g = groups[k];
    const days = order.split('').filter(function (d) { return g.days[d]; }).join('');
    const code = (g.title.toUpperCase().match(courseRe) || [])[0];
    if (code) {
      const hit = cRows.filter(function (r) { return String(r['Course Name']) === g.title; })[0];
      const row = hit ? hit._row : firstEmptyRow_(courses);
      safeSet_(courses.getRange(row, 1, 1, 7), [[code, g.title, hit ? hit['Professor'] : '', days, fmtTime_(g.sm), fmtTime_(g.em), g.location]]);
      hit ? nU++ : nC++;
    } else {
      if (haveD.indexOf(g.title) >= 0) return;
      // One weekly row per weekday so repeats land on the right days.
      Object.keys(g.days).forEach(function (L) {
        const row = firstEmptyRow_(daily);
        safeSet_(daily.getRange(row, 1, 1, 10), [[g.title, 'Other', dOnly_(g.days[L]), fmtTime_(g.sm), fmtTime_(g.em), g.location,
          'Weekly', '', 'Imported from Google Calendar', false]]);
        nD++;
      });
    }
  });

  buildToday(new Date());
  ss.toast(nC + ' classes added, ' + nU + ' updated in Courses; ' + nD + ' other repeating events added to Daily Schedule.', 'Calendar import', 10);
}

// =====================================================================
// Brightspace deadlines (via the Brightspace calendar's iCal feed)
// =====================================================================

/** Ask for the Brightspace calendar feed URL once, then import. */
function connectBrightspace() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('Connect Brightspace',
    'In Brightspace open Calendar, click Subscribe, and copy the feed URL (it ends in .ics). Paste it here:',
    ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const url = res.getResponseText().trim().replace(/^webcal:/i, 'https:');
  if (!/^https:\/\/.+/i.test(url)) { ui.alert('That does not look like a feed URL.'); return; }
  PropertiesService.getDocumentProperties().setProperty('BRIGHTSPACE_ICS', url);
  importBrightspace();
}

/** Pull deadlines from the saved feed into Assignments & Exams. Safe to run repeatedly. */
function importBrightspace() {
  const ss = SpreadsheetApp.getActive();
  const url = PropertiesService.getDocumentProperties().getProperty('BRIGHTSPACE_ICS');
  if (!url) { try { connectBrightspace(); } catch (e) { } return; }

  const text = UrlFetchApp.fetch(url, { muteHttpExceptions: true }).getContentText();
  if (text.indexOf('BEGIN:VCALENDAR') < 0) {
    ss.toast('Could not read the Brightspace feed. Re-run Connect Brightspace with a fresh link.', 'Brightspace', 10);
    return;
  }
  const events = parseIcs_(text);
  dedupeBrightspace_(ss);
  const sh = ss.getSheetByName('Assignments & Exams');
  const col = headerIndex_(sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]);
  const existing = {};
  rows_(ss, 'Assignments & Exams').forEach(function (r) {
    const m = String(r['Notes'] || '').match(/\[bs:([^\]]+)\]/);
    if (m) existing[m[1]] = r;
  });
  const archived = archivedTags_(ss);   // finished items stay finished
  const courses = rows_(ss, 'Courses').map(function (r) { return String(r['Course Code'] || ''); }).filter(String);
  const cutoff = new Date(Date.now() - 7 * 86400000);
  let added = 0, updated = 0;

  const newCourses = {};
  events.forEach(function (ev) {
    if (!ev.date || ev.date < cutoff) return;
    if (archived.indexOf('[bs:' + ev.uid + ']') >= 0) return;
    // "Availability Ends/Starts" entries are usually content windows, not deadlines,
    // unless they belong to a quiz or exam.
    if (/Availability (Starts|Ends)/i.test(ev.summary) && !/quiz|exam|midterm|final|test/i.test(ev.summary)) return;
    const hay = [ev.location, ev.summary, ev.description].join(' ').toUpperCase().replace(/[-_]/g, ' ');
    const course = courses.filter(function (c) { return hay.indexOf(c.toUpperCase().replace(/[-_]/g, ' ')) >= 0; })[0]
      || ((hay.match(/\b[A-Z]{2,5}\s?\d{2,4}[A-Z]?\b/) || [])[0] || '');
    // Brightspace locations look like "20263_12345 ECON-201: Intermediate Microeconomics".
    const lm = ev.location.match(/([A-Z]{2,5})[-\s]?(\d{2,4}[A-Z]?)\s*:\s*(.+)$/);
    if (lm && courses.indexOf(lm[1] + ' ' + lm[2]) < 0 && courses.indexOf(lm[1] + '-' + lm[2]) < 0) newCourses[lm[1] + ' ' + lm[2]] = lm[3].trim();
    const title = ev.summary.replace(/\s*-\s*(Due|Availability Ends|Ends|End Date)\s*$/i, '');
    const vals = {
      'Title': title, 'Course': course, 'Date': ev.date, 'End': ev.time === null ? '' : fmtTime_(ev.time),
      'Type': guessType_(ev.summary), 'Notes': 'From Brightspace [bs:' + ev.uid + ']',
    };
    const hit = existing[ev.uid];
    const row = hit ? hit._row : firstEmptyRow_(sh);
    if (!hit) { vals['Status'] = 'Not started'; vals['Sync to Calendar?'] = MAJOR_TYPES.indexOf(vals['Type']) >= 0; }
    Object.keys(vals).forEach(function (h) {
      if (col[h] === undefined) return;
      if (hit && h === 'Title' && hit['Title']) return;   // keep your renames
      safeSet_(sh.getRange(row, col[h] + 1), [[vals[h]]]);
    });
    if (!hit) existing[ev.uid] = { _row: row, 'Title': title };   // the feed can list an event twice
    hit ? updated++ : added++;
  });

  // Add any courses Brightspace knows about that the Courses tab doesn't yet.
  const ct = ss.getSheetByName('Courses');
  Object.keys(newCourses).forEach(function (code) {
    safeSet_(ct.getRange(firstEmptyRow_(ct), 1, 1, 2), [[code, newCourses[code]]]);
  });

  try { syncAll(); } catch (e) { }
  buildToday(new Date());
  ss.toast(added + ' new deadlines added, ' + updated + ' updated from Brightspace' +
    (Object.keys(newCourses).length ? '; added ' + Object.keys(newCourses).length + ' courses to Courses.' : '.'), 'Brightspace', 8);
}

// Only these Brightspace items get a calendar block by default; homework stays on Today/Assignments.
const MAJOR_TYPES = ['Quiz', 'Midterm', 'Final', 'Exam', 'Project', 'Paper', 'Presentation'];

/** One-time: take existing Brightspace homework off the calendar (approved change #4). */
function applyBrightspaceSyncDefaults_(ss) {
  const props = PropertiesService.getDocumentProperties();
  if (props.getProperty('BS_SYNC_DEFAULTS_DONE')) return;
  const sh = ss.getSheetByName('Assignments & Exams');
  const col = headerIndex_(sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]);
  rows_(ss, 'Assignments & Exams').forEach(function (r) {
    if (String(r['Notes'] || '').indexOf('[bs:') < 0 || MAJOR_TYPES.indexOf(r['Type']) >= 0) return;
    if (r['Sync to Calendar?'] === true) sh.getRange(r._row, col['Sync to Calendar?'] + 1).setValue(false);
  });
  props.setProperty('BS_SYNC_DEFAULTS_DONE', '1');
}

function guessType_(s) {
  const t = s.toLowerCase();
  if (/final exam|\bfinal\b/.test(t)) return 'Final';
  if (/midterm/.test(t)) return 'Midterm';
  if (/\bexam\b|\btest\b/.test(t)) return 'Exam';
  if (/quiz/.test(t)) return 'Quiz';
  if (/paper|essay/.test(t)) return 'Paper';
  if (/project/.test(t)) return 'Project';
  if (/present/.test(t)) return 'Presentation';
  if (/\blab\b/.test(t)) return 'Lab';
  if (/reading/.test(t)) return 'Reading';
  return 'Homework';
}

/** Minimal iCal parser: returns [{uid, summary, description, location, date, time}]. */
function parseIcs_(text) {
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const lines = text.replace(/\r\n[ \t]/g, '').replace(/\n[ \t]/g, '').split(/\r?\n/);
  const unesc = function (v) { return v.replace(/\\n/gi, ' ').replace(/\\([,;\\])/g, '$1').trim(); };
  const out = [];
  let cur = null;
  lines.forEach(function (line) {
    if (line === 'BEGIN:VEVENT') { cur = { summary: '', description: '', location: '', uid: '' }; return; }
    if (line === 'END:VEVENT') { if (cur && cur.uid) out.push(cur); cur = null; return; }
    if (!cur) return;
    const i = line.indexOf(':');
    if (i < 0) return;
    const key = line.slice(0, i), val = line.slice(i + 1);
    const name = key.split(';')[0].toUpperCase();
    if (name === 'UID') cur.uid = val.trim();
    else if (name === 'SUMMARY') cur.summary = unesc(val);
    else if (name === 'DESCRIPTION') cur.description = unesc(val).slice(0, 300);
    else if (name === 'LOCATION') cur.location = unesc(val);
    else if (name === 'DTEND' || (name === 'DTSTART' && !cur.date)) {
      const m = val.match(/^(\d{4})(\d{2})(\d{2})(?:T(\d{2})(\d{2})\d{2}(Z)?)?/);
      if (!m) return;
      let y = +m[1], mo = +m[2] - 1, d = +m[3], time = null;
      if (m[4] !== undefined) {
        if (m[6]) {
          // UTC: convert to your time zone.
          const local = Utilities.formatDate(new Date(Date.UTC(y, mo, d, +m[4], +m[5])), tz, 'yyyy-MM-dd-HH-mm').split('-').map(Number);
          y = local[0]; mo = local[1] - 1; d = local[2]; time = local[3] * 60 + local[4];
        } else {
          time = +m[4] * 60 + +m[5];
        }
      }
      // Midnight due times really mean "end of the previous day".
      if (time === 0) { const p = new Date(y, mo, d - 1); y = p.getFullYear(); mo = p.getMonth(); d = p.getDate(); time = 23 * 60 + 59; }
      cur.date = new Date(y, mo, d);
      cur.time = time;
    }
  });
  return out;
}

// =====================================================================
// Week tab: a Google Calendar-style grid you fill with dropdowns
// =====================================================================

const WEEK_TAB = 'Week';
const WEEK_TAG = '[week]';
const WK_TOP = 6;          // first time-slot row
const WK_REPEAT_ROW = 5;   // "Repeat weekly" checkboxes
const WK_DAY_COL = 2;      // Monday column (B); Sunday is H

const WEEK_CATEGORY = {
  'Study': 'Study', 'Homework': 'Study', 'Case Prep': 'Recruiting', 'Recruiting / Networking': 'Recruiting',
  'Office Hours': 'Class', 'Gym': 'Gym', 'Meal': 'Personal', 'Club': 'Club', 'Work': 'Work', 'Social': 'Social',
  'Errands': 'Errand', 'Commute': 'Errand', 'Rest': 'Personal', 'Sleep': 'Personal',
};

function mondayOf_(d) {
  const x = new Date(d.getFullYear(), d.getMonth(), d.getDate());
  x.setDate(x.getDate() - ((x.getDay() + 6) % 7));
  return x;
}

function createWeek_(ss) {
  let sh = ss.getSheetByName(WEEK_TAB);
  if (sh) ss.deleteSheet(sh);
  sh = ss.insertSheet(WEEK_TAB, 1);
  sh.setTabColor('#e69138');
  sh.setHiddenGridlines(true);
  sh.setColumnWidth(1, 75);
  for (let c = WK_DAY_COL; c < WK_DAY_COL + 7; c++) sh.setColumnWidth(c, 135);
  sh.setColumnWidth(9, 20); sh.setColumnWidth(10, 260);

  sh.getRange('A1').setValue('WEEK').setFontSize(22).setFontWeight('bold').setFontColor('#1f3864');
  sh.getRange('A2').setValue('Week of').setFontWeight('bold').setHorizontalAlignment('right');
  sh.getRange('B2').setDataValidation(DATE_RULE()).setNumberFormat('mmm d, yyyy').setBackground('#fff2cc').setFontWeight('bold')
    .setNote('Double-click to jump to any week.');
  sh.getRange('C2').setValue('◀ Prev week').setHorizontalAlignment('right');
  sh.getRange('D2').insertCheckboxes();
  sh.getRange('E2').insertCheckboxes();
  sh.getRange('F2').setValue('Next week ▶');
  sh.getRange('G2').insertCheckboxes();
  sh.getRange('H2').setValue('This week');

  sh.getRange(4, 1).setValue('Time');
  sh.getRange(4, 1, 1, 8).setFontWeight('bold').setBackground('#1f3864').setFontColor('#ffffff').setHorizontalAlignment('center');
  sh.getRange(WK_REPEAT_ROW, 1).setValue('Repeat weekly').setFontSize(8).setFontColor('#666666');
  sh.getRange(WK_REPEAT_ROW, WK_DAY_COL, 1, 7).insertCheckboxes().setBackground('#f3f3f3');

  const times = [];
  for (let i = 0; i < N_SLOTS; i++) times.push([fmtTime_(SLOT_START + i * SLOT_MIN)]);
  sh.getRange(WK_TOP, 1, N_SLOTS, 1).setNumberFormat('@').setValues(times).setFontColor('#666666').setFontSize(9);
  const grid = sh.getRange(WK_TOP, WK_DAY_COL, N_SLOTS, 7);
  grid.setDataValidation(ddList_('WeekOptions')).setFontSize(9).setWrap(false)
    .setBorder(true, true, true, true, true, true, '#e0e0e0', SpreadsheetApp.BorderStyle.SOLID);

  const rules = Object.keys(PLAN_COLORS).map(function (k) {
    return SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(k).setBackground(PLAN_COLORS[k]).setRanges([grid]).build();
  });
  sh.setConditionalFormatRules(rules);

  sh.setFrozenRows(5);
  sh.setFrozenColumns(1);
}

function renderWeek(monday) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(WEEK_TAB);
  if (!sh) return;
  monday = mondayOf_(monday);
  sh.getRange('B2').setValue(monday);
  sh.getRange('D2').setValue(false); sh.getRange('E2').setValue(false); sh.getRange('G2').setValue(false);
  sh.getRange('B1').setValue('Week of ' + Utilities.formatDate(monday, Session.getScriptTimeZone(), 'MMMM d'))
    .setFontSize(14).setFontColor('#666666');

  const weekRows = rows_(ss, 'Daily Schedule').filter(function (r) {
    return String(r['Notes'] || '').indexOf(WEEK_TAG) >= 0 && r['Date'] instanceof Date;
  });
  const today = dOnly_(new Date());
  const headers = [], repeat = [];
  const vals = [], notes = [], bgs = [];
  for (let i = 0; i < N_SLOTS; i++) { vals.push([]); notes.push([]); bgs.push([]); }

  for (let d = 0; d < 7; d++) {
    const day = new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() + d);
    headers.push(Utilities.formatDate(day, Session.getScriptTimeZone(), 'EEE M/d'));
    const mine = weekRows.filter(function (r) { return sameDay_(r['Date'], day); });
    repeat.push(mine.length > 0 && mine.every(function (r) { return r['Repeat'] === 'Weekly'; }));
    const fixed = eventsOn_(ss, day, true).filter(function (ev) { return !ev.allDay; });

    for (let i = 0; i < N_SLOTS; i++) {
      const s = SLOT_START + i * SLOT_MIN, e = s + SLOT_MIN;
      const own = mine.filter(function (r) {
        const a = toMinutes_(r['Start']), b = toMinutes_(r['End']);
        return a !== null && b !== null && a < e && b > s;
      })[0];
      const fx = fixed.filter(function (ev) { return ev.start < e && ev.end > s; })[0];
      if (own) { vals[i].push(String(own['Title'])); notes[i].push(''); bgs[i].push(null); }
      else if (fx) {
        vals[i].push(fx.start >= s ? fx.label : '⋮ ' + fx.label);
        notes[i].push('fixed');
        bgs[i].push('#d9d9d9');
      } else { vals[i].push(''); notes[i].push(''); bgs[i].push(sameDay_(day, today) ? '#fffdf0' : null); }
    }
  }
  sh.getRange(4, WK_DAY_COL, 1, 7).setValues([headers]);
  sh.getRange(WK_REPEAT_ROW, WK_DAY_COL, 1, 7).setValues([repeat]);
  const grid = sh.getRange(WK_TOP, WK_DAY_COL, N_SLOTS, 7);
  safeSet_(grid, vals);
  // Fixed items get gray text so they read as "edit these elsewhere".
  grid.setNotes(notes).setBackgrounds(bgs)
    .setFontColors(notes.map(function (row) { return row.map(function (n) { return n === 'fixed' ? '#555555' : '#000000'; }); }));
}

function handleWeekEdit_(e) {
  const sh = e.range.getSheet();
  const r = e.range.getRow(), c = e.range.getColumn();
  let monday = sh.getRange('B2').getValue();
  if (!(monday instanceof Date)) monday = mondayOf_(new Date());
  const checked = e.range.getValue() === true;

  if (r === 2 && c === 2) return renderWeek(monday);
  if (r === 2 && checked) {
    if (c === 4) return renderWeek(new Date(monday.getTime() - 7 * 86400000));
    if (c === 5) return renderWeek(new Date(monday.getTime() + 7 * 86400000));
    if (c === 7) return renderWeek(new Date());
  }

  const lastRow = r + e.range.getNumRows() - 1, lastCol = c + e.range.getNumColumns() - 1;
  const days = [];
  for (let col = Math.max(c, WK_DAY_COL); col <= Math.min(lastCol, WK_DAY_COL + 6); col++) days.push(col - WK_DAY_COL);
  if (!days.length) return;
  if (r === WK_REPEAT_ROW || (lastRow >= WK_TOP && r < WK_TOP + N_SLOTS)) {
    days.forEach(function (d) { saveWeekDay_(sh, monday, d); });
    renderWeek(monday);
  }
}

/** Make Daily Schedule match one day column of the Week grid, then sync those rows to Calendar. */
function saveWeekDay_(sh, monday, d) {
  const ss = SpreadsheetApp.getActive();
  const day = new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() + d);
  const col = WK_DAY_COL + d;
  const vals = sh.getRange(WK_TOP, col, N_SLOTS, 1).getValues().map(function (x) { return String(x[0] || '').trim(); });
  const notes = sh.getRange(WK_TOP, col, N_SLOTS, 1).getNotes().map(function (x) { return x[0]; });
  const repeat = sh.getRange(WK_REPEAT_ROW, col).getValue() === true;
  saveDayBlocks_(day, vals.map(function (v, i) { return notes[i] === 'fixed' ? '' : v; }), repeat);
}

/**
 * Make Daily Schedule's [week] rows for one date match a column of half-hour
 * values (used by both the Week and Today grids). repeat: true/false, or null
 * to keep whatever the day already had.
 */
function saveDayBlocks_(day, vals, repeat) {
  const ss = SpreadsheetApp.getActive();
  day = dOnly_(day);
  if (repeat === null) {
    const mine = rows_(ss, 'Daily Schedule').filter(function (r) {
      return String(r['Notes'] || '').indexOf(WEEK_TAG) >= 0 && r['Date'] instanceof Date && sameDay_(r['Date'], day);
    });
    repeat = mine.length > 0 && mine.every(function (r) { return r['Repeat'] === 'Weekly'; });
  }

  // Blocks you drew: consecutive cells with the same activity.
  const want = [];
  for (let i = 0; i < N_SLOTS; i++) {
    if (!vals[i]) continue;
    const s = SLOT_START + i * SLOT_MIN;
    const last = want[want.length - 1];
    if (last && last.title === vals[i] && last.end === s) last.end = s + SLOT_MIN;
    else want.push({ title: vals[i], start: s, end: s + SLOT_MIN });
  }

  const ds = ss.getSheetByName('Daily Schedule');
  const dcol = headerIndex_(ds.getRange(1, 1, 1, ds.getLastColumn()).getValues()[0]);
  const have = rows_(ss, 'Daily Schedule').filter(function (r) {
    return String(r['Notes'] || '').indexOf(WEEK_TAG) >= 0 && r['Date'] instanceof Date && sameDay_(r['Date'], day);
  });
  const key = function (t, a, b) { return t + '|' + a + '|' + b; };
  const wantKeys = want.map(function (w) { return key(w.title, w.start, w.end); });
  const until = semesterEnd_(ss);
  let cal = null;

  // Remove blocks that are gone (bottom-up so row numbers stay valid).
  have.filter(function (h) { return wantKeys.indexOf(key(h['Title'], toMinutes_(h['Start']), toMinutes_(h['End']))) < 0; })
    .sort(function (a, b) { return b._row - a._row; })
    .forEach(function (h) {
      if (h['Event ID']) { try { cal = cal || getCalendar_(); deleteEvent_(cal, String(h['Event ID'])); } catch (err) { } }
      ds.deleteRow(h._row);
    });

  // Refresh what's left and add new blocks.
  const left = rows_(ss, 'Daily Schedule').filter(function (r) {
    return String(r['Notes'] || '').indexOf(WEEK_TAG) >= 0 && r['Date'] instanceof Date && sameDay_(r['Date'], day);
  });
  const leftKeys = left.map(function (h) { return key(h['Title'], toMinutes_(h['Start']), toMinutes_(h['End'])); });
  left.forEach(function (h) {
    const rep = repeat ? 'Weekly' : 'None';
    if (h['Repeat'] !== rep) {
      safeSet_(ds.getRange(h._row, dcol['Repeat'] + 1), [[rep]]);
      safeSet_(ds.getRange(h._row, dcol['Repeat Until'] + 1), [[repeat ? until : '']]);
      try { syncOneRow_(ds, h._row); } catch (err) { }
    }
  });
  want.forEach(function (w) {
    if (leftKeys.indexOf(key(w.title, w.start, w.end)) >= 0) return;
    const row = firstEmptyRow_(ds);
    const v = {
      'Title': w.title, 'Category': WEEK_CATEGORY[w.title] || 'Other', 'Date': day, 'Start': fmtTime_(w.start), 'End': fmtTime_(w.end),
      'Repeat': repeat ? 'Weekly' : 'None', 'Repeat Until': repeat ? until : '', 'Notes': 'Added from Week tab ' + WEEK_TAG, 'Sync to Calendar?': true,
    };
    Object.keys(v).forEach(function (h) { if (dcol[h] !== undefined) safeSet_(ds.getRange(row, dcol[h] + 1), [[v[h]]]); });
    try { syncOneRow_(ds, row); } catch (err) { }
  });
}

function semesterEnd_(ss) {
  let end = null;
  rows_(ss, 'Courses').forEach(function (r) { if (r['Semester End'] instanceof Date && (!end || r['Semester End'] > end)) end = r['Semester End']; });
  return end || new Date(new Date().getFullYear(), 11, 15);
}


// =====================================================================
// Tidy-ups: help panels, hidden plumbing columns, tab order
// =====================================================================

const HELP = {
  'Archive': ['Everything you\'ve finished, newest first.',
    '• Ticking Done on Assignments, Projects or Recruiting Timeline moves the row here.',
    '• Tick Restore to send it back to its tab (and calendar).',
    '• Brightspace and syllabus imports won\'t re-add archived items.'],
  'Inbox': ['Dump anything here and Claude files it for you.',
    '• Paste an email, a syllabus line, or plans like "gym tue/thu 7am".',
    '• Tick Sort it. In ~20 seconds each piece lands in the right tab.',
    '• Events and deadlines also go on your calendar.',
    '• The log below shows where each item went; fix anything by hand there.',
    '• First time: Master Schedule > Connect Claude (needs an API key).'],
  'Today': ['Your day at a glance. Rebuilds itself every morning.',
    '• Fixed: classes and deadlines with a time.',
    '• Your blocks: pick an activity and it goes on your calendar (same as Week).',
    '• Due Soon: tick a box when it\'s done. It leaves your calendar.',
    '• Quick add: fill the yellow cells, then tick the box.',
    '• Habits: tick what you did today.',
    '• Arrows or the date box show other days.'],
  'Week': ['Plan your week like Google Calendar.',
    '• Pick an activity in any half-hour cell.',
    '• Same activity in back-to-back cells = one longer block.',
    '• Clear a cell (Delete) to remove that time.',
    '• Every block goes onto your calendar automatically.',
    '• Tick "Repeat weekly" under a day to repeat it all semester.',
    '• Gray cells are classes/fixed items (edit in Courses).',
    '• Change the activities in Lists > WeekOptions.'],
  'Dashboard': ['Big-picture numbers. Everything updates on its own.',
    '• School: what\'s due, what\'s overdue, next exam.',
    '• Recruiting: pipeline, chats and follow-ups.',
    '• Habit streaks: tick habits on Today to grow them.',
    '• Money lives on Budget (and Today\'s Money box).'],
  'Daily Schedule': ['Every timed block in your life. The Week tab writes here for you.',
    '• Easiest: plan in the Week tab instead of typing here.',
    '• One-offs far ahead: pick Title, Date (double-click), Start, End.',
    '• Repeat + Repeat Until for things like a weekly club meeting.',
    '• Sync to Calendar puts it on Google Calendar.',
    '• Rows noted [week] are managed by the Week tab.'],
  'Courses': ['One row per class.',
    '• Days: pick a pattern (R = Thursday).',
    '• Pick Start/End and the class shows on Today and Week.',
    '• Semester Start/End keep classes off breaks.',
    '• Menu > Import classes from my Google Calendar fills this.'],
  'Assignments & Exams': ['Every deadline and exam. Brightspace refreshes this each morning.',
    '• Done ✓ when finished: it grays out and leaves your calendar.',
    '• Days Left turns orange at 3 days, red when overdue.',
    '• Sync = a 30-min calendar block before the due time.',
    '• Brightspace syncs quizzes, exams, projects, papers; tick Sync for any homework.',
    '• Add your own here or with Quick add on Today.'],
  'Projects': ['Multi-step work: case comps, group projects, club tasks.',
    '• One row per task. Project groups them (Lists > ProjectList).',
    '• Date = due date. Add Start/End only if it\'s a meeting.',
    '• Done ✓ removes it from your calendar.'],
  'Transactions': ['One row per purchase or payment.',
    '• Fastest: Quick add expense on the Today tab.',
    '• Pick Description, Category, Type, Payment; type only the amount.',
    '• Budget totals update automatically.'],
  'Budget': ['Monthly budget by category.',
    '• Pick the month in the yellow box.',
    '• Type a monthly limit in each yellow cell.',
    '• Spent and Remaining fill in from Transactions.',
    '• Orange = 80% used, red = over budget.'],
  'Recruiting Firms': ['Your consulting pipeline, one row per firm.',
    '• Move Status along as you progress.',
    '• Next Step + Next Step Date show on Today when due.',
    '• Deadline shows on Today 3 days before.',
    '• Contacts counts your Networking rows for that firm.'],
  'Recruiting Timeline': ['Your sophomore-to-offer plan.',
    '• (est.) dates are estimates; confirm on firm sites.',
    '• Done ✓ when finished.',
    '• Quick add on Today > Recruiting task adds rows here.'],
  'Networking': ['Every coffee chat and contact.',
    '• Pick Firm, Title and How We Met from the dropdowns.',
    '• Set a Follow-up Date and it shows on Today when due.',
    '• Tick Thank-you Sent within 24 hours.'],
  'Lists': ['Every dropdown in the sheet reads from these columns.',
    '• Add, rename or remove options and dropdowns update.',
    '• Don\'t rename the headers in row 1.'],
};
// Where each panel goes when it isn't simply "right of the data": [row, column]
const HELP_AT = { 'Inbox': [4, 5], 'Today': [4, 13], 'Week': [6, 10], 'Dashboard': [4, 4], 'Budget': [4, 7] };

function addHelpPanels_(ss) {
  const failed = [];
  Object.keys(HELP).forEach(function (tab) {
    try { addHelpPanel_(ss, tab); } catch (e) { failed.push(tab); console.error('help ' + tab, e); }
  });
  if (failed.length) throw new Error('could not draw on ' + failed.join(', '));
}

function addHelpPanel_(ss, tab) {
  const sh = ss.getSheetByName(tab);
  if (!sh) return;
  let row = 1, col;
  if (HELP_AT[tab]) { row = HELP_AT[tab][0]; col = HELP_AT[tab][1]; }
  else {
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    let last = headers.length;
    while (last > 0 && (headers[last - 1] === '' || headers[last - 1] === 'HOW TO USE')) last--;
    col = last + 2;
  }
  // Older versions merged the panel into one tall cell. Break any merge that touches
  // this area as a whole (breaking part of a merge is what made Google throw).
  const area = sh.getRange(1, col, Math.max(row + 16, 20), 1);
  area.getMergedRanges().forEach(function (m) { m.breakApart(); });
  area.clearContent().clearFormat().clearDataValidations();
  // One line per cell, no merging, so frozen rows and later edits can't break it.
  const lines = HELP[tab];
  sh.setColumnWidth(col, 340);
  sh.getRange(row, col).setValue('HOW TO USE').setFontWeight('bold').setFontColor('#ffffff').setBackground('#1f3864');
  sh.getRange(row + 1, col, lines.length, 1).setValues(lines.map(function (l) { return [l]; }))
    .setFontSize(9).setBackground('#f3f6fc').setWrap(false)
    .setBorder(true, true, true, true, null, null, '#c9d3e8', SpreadsheetApp.BorderStyle.SOLID);
}

/** Hide columns only the scripts use. */
function hidePlumbing_(ss) {
  [['Daily Schedule', 'Event ID'], ['Assignments & Exams', 'Event ID'], ['Projects', 'Event ID'],
   ['Recruiting Timeline', 'Event ID'], ['Transactions', 'Month']].forEach(function (p) {
    const sh = ss.getSheetByName(p[0]);
    if (!sh) return;
    const c = headerIndex_(sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0])[p[1]];
    if (c !== undefined) sh.hideColumns(c + 1);
  });
}

/** Views first, then the tabs you edit, then data and settings. */
function orderTabs_(ss) {
  ['Today', 'Week', 'Dashboard', 'Assignments & Exams', 'Budget', 'Transactions', 'Recruiting Firms',
   'Recruiting Timeline', 'Networking', 'Projects', 'Courses', 'Daily Schedule', 'Archive', 'Lists', 'Day Log'].forEach(function (name, i) {
    const sh = ss.getSheetByName(name);
    // Activating a hidden tab (Day Log) unhides it and can make Google throw
    // "Service Spreadsheets failed", so hidden tabs stay where they are.
    if (!sh || sh.isSheetHidden()) return;
    ss.setActiveSheet(sh);
    ss.moveActiveSheet(i + 1);
  });
}


// =====================================================================
// Approved cuts (Oct 22): Projects Start Date, YesNo list, slimmer Dashboard
// =====================================================================

function removeApprovedCuts_(ss) {
  const pj = ss.getSheetByName('Projects');
  if (pj) {
    const c = headerIndex_(pj.getRange(1, 1, 1, pj.getLastColumn()).getValues()[0])['Start Date'];
    if (c !== undefined) pj.deleteColumn(c + 1);
  }
  const ls = ss.getSheetByName('Lists');
  if (ls) {
    const c = ls.getRange(1, 1, 1, ls.getLastColumn()).getValues()[0].indexOf('YesNo');
    if (c >= 0) ls.deleteColumn(c + 1);
  }
}

/** Dashboard = school, recruiting and habit numbers only (money lives on Budget and Today). */
function buildDashboard_(ss) {
  const sh = ss.getSheetByName('Dashboard');
  if (!sh) return;
  sh.getRange(1, 1, Math.max(sh.getMaxRows(), 1), Math.max(sh.getMaxColumns(), 1)).breakApart();
  sh.clear();
  sh.clearConditionalFormatRules();
  sh.setColumnWidth(1, 300); sh.setColumnWidth(2, 140);
  const L = function (tab, header) {
    const t = ss.getSheetByName(tab);
    const c = headerIndex_(t.getRange(1, 1, 1, t.getLastColumn()).getValues()[0])[header];
    const letter = colLetter_(c + 1);
    return "'" + tab + "'!$" + letter + '$2:$' + letter;
  };
  const A = function (h) { return L('Assignments & Exams', h); };
  sh.getRange('A1').setValue('DASHBOARD').setFontSize(20).setFontWeight('bold').setFontColor('#1f3864');
  sh.getRange('A2').setFormula('=TEXT(TODAY(),"dddd, mmmm d, yyyy")').setFontStyle('italic').setFontColor('#808080');

  const rows = [
    ['SCHOOL', null],
    ['Assignments due in the next 7 days', '=COUNTIFS(' + A('Date') + ',">="&TODAY(),' + A('Date') + ',"<="&TODAY()+7,' + A('Done') + ',FALSE)'],
    ['Overdue (not done)', '=COUNTIFS(' + A('Date') + ',"<"&TODAY(),' + A('Done') + ',FALSE,' + A('Title') + ',"<>")'],
    ['Next exam', '=IFERROR(TEXT(MIN(FILTER(' + A('Date') + ',(' + A('Type') + '="Midterm")+(' + A('Type') + '="Final")+(' + A('Type') + '="Exam"),' + A('Date') + '>=TODAY())),"ddd mmm d"),"none")'],
    ['Exams in the next 30 days', '=IFERROR(ROWS(FILTER(' + A('Date') + ',(' + A('Type') + '="Midterm")+(' + A('Type') + '="Final")+(' + A('Type') + '="Exam"),' + A('Date') + '>=TODAY(),' + A('Date') + '<=TODAY()+30)),0)'],
    ['', null],
    ['RECRUITING', null],
    ['Firms in an active process', '=SUMPRODUCT(--ISNUMBER(MATCH(' + L('Recruiting Firms', 'Status') + ',{"Networking","Applied","Online Test","First Round","Final Round"},0)))'],
    ['Networking chats logged', '=COUNTA(' + L('Networking', 'Name') + ')'],
    ['Follow-ups due in the next 7 days', '=COUNTIFS(' + L('Networking', 'Follow-up Date') + ',">="&TODAY(),' + L('Networking', 'Follow-up Date') + ',"<="&TODAY()+7)'],
    ['Milestones in the next 30 days', '=COUNTIFS(' + L('Recruiting Timeline', 'Date') + ',">="&TODAY(),' + L('Recruiting Timeline', 'Date') + ',"<="&TODAY()+30,' + L('Recruiting Timeline', 'Done') + ',FALSE)'],
    ['', null],
    ['HABIT STREAKS (days in a row)', null],
  ];
  rows.forEach(function (r, i) {
    const row = 4 + i;
    if (r[1] === null && r[0]) {
      sh.getRange(row, 1, 1, 2).setBackground('#1f3864').setFontColor('#ffffff').setFontWeight('bold');
      sh.getRange(row, 1).setValue(r[0]);
    } else if (r[0]) {
      sh.getRange(row, 1).setValue(r[0]);
      // Explicit format: the old Dashboard left $ and date formats on these cells.
      sh.getRange(row, 2).setFormula(r[1]).setHorizontalAlignment('right').setNumberFormat('0');
      sh.getRange(row, 1, 1, 2).setBorder(null, null, true, null, null, null, '#e0e0e0', SpreadsheetApp.BorderStyle.SOLID);
    }
  });
  updateHabitStreaks_(ss);
}

const STREAK_TOP = 17;   // first habit row on the Dashboard (row after "HABIT STREAKS")

function updateHabitStreaks_(ss) {
  const sh = ss.getSheetByName('Dashboard'), log = ss.getSheetByName(LOG_TAB);
  if (!sh || !log) return;
  const habits = listRange_('Habits').getValues().map(function (r) { return String(r[0]); }).filter(String).slice(0, HABIT_ROWS);
  const byDay = {};
  if (log.getLastRow() > 1) {
    // Column A may hold text ('2026-10-23') or a real date if it was typed by hand, so read both ways.
    log.getRange(2, 1, log.getLastRow() - 1, 5).getValues().forEach(function (r) {
      const key = r[0] instanceof Date ? dayKey_(r[0]) : String(r[0]).trim();
      try { byDay[key] = JSON.parse(String(r[4])); } catch (e) { }
    });
  }
  const out = habits.map(function (h, i) {
    let streak = 0;
    const d = dOnly_(new Date());
    // Today counts if ticked; otherwise start from yesterday so an unticked morning doesn't reset it.
    if (!(byDay[dayKey_(d)] || [])[i]) d.setDate(d.getDate() - 1);
    while ((byDay[dayKey_(d)] || [])[i]) { streak++; d.setDate(d.getDate() - 1); }
    return [h, streak];
  });
  sh.getRange(STREAK_TOP, 1, HABIT_ROWS, 2).clearContent();
  sh.getRange(STREAK_TOP, 2, HABIT_ROWS, 1).setNumberFormat('0').setHorizontalAlignment('right');
  if (out.length) sh.getRange(STREAK_TOP, 1, out.length, 2).setValues(out);
}


// =====================================================================
// Inbox: paste anything (an email, a syllabus line, "gym tue/thu 7am"),
// tick Sort it, and Claude files each piece into the right tab.
// Needs an Anthropic API key (Master Schedule > Connect Claude).
// Off by default: it needs a paid Anthropic API key.
// To enable later: add createInbox_ to setupInteractive, 'Inbox' to orderTabs_,
// and the Connect Claude menu item.
// =====================================================================

const INBOX_TAB = 'Inbox';
const INBOX_INPUT = 'A5';
const INBOX_GO = 'B5';
const INBOX_STATUS = 'C5';
const INBOX_LOG_TOP = 9;
const CLAUDE_MODEL = 'claude-opus-5-5';

// Tabs Claude may add rows to, and the columns it should leave alone.
const INBOX_TABS = ['Assignments & Exams', 'Recruiting Timeline', 'Daily Schedule', 'Projects',
  'Transactions', 'Networking', 'Recruiting Firms'];
const INBOX_SKIP_COLS = ['Done', 'Event ID', 'Days Left', 'Month', 'Contacts', 'HOW TO USE', ''];

function connectClaude() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('Connect Claude',
    'Paste your Anthropic API key (from console.anthropic.com > API keys). It is saved only for your Google account.',
    ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const key = res.getResponseText().trim();
  if (!/^sk-ant-/.test(key)) { ui.alert('That does not look like an Anthropic API key (it starts with sk-ant-).'); return; }
  PropertiesService.getUserProperties().setProperty('ANTHROPIC_API_KEY', key);
  ui.alert('Connected. Paste anything into the Inbox tab and tick "Sort it".');
}

function createInbox_(ss) {
  let sh = ss.getSheetByName(INBOX_TAB);
  if (!sh) sh = ss.insertSheet(INBOX_TAB, 1);
  sh.setTabColor('#6aa84f');
  sh.setHiddenGridlines(true);
  sh.setColumnWidth(1, 460); sh.setColumnWidth(2, 90); sh.setColumnWidth(3, 420);
  sh.getRange('A1').setValue('INBOX').setFontSize(22).setFontWeight('bold').setFontColor('#1f3864');
  sh.getRange('A2').setValue('Paste anything below, then tick Sort it. Claude puts each piece in the right tab and on your calendar.')
    .setFontStyle('italic').setFontColor('#666666');
  sh.getRange('A4:C4').setValues([['Paste here (email, syllabus line, plans...)', 'Sort it', 'Status']])
    .setFontWeight('bold').setBackground('#d9e2f3');
  sh.getRange(INBOX_INPUT).setWrap(true).setVerticalAlignment('top').setBackground('#fff2cc')
    .setBorder(true, true, true, true, null, null, '#bf9000', SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeight(5, 160);
  sh.getRange(INBOX_GO).insertCheckboxes().setHorizontalAlignment('center').setVerticalAlignment('top');
  sh.getRange(INBOX_STATUS).setWrap(true).setVerticalAlignment('top').setFontColor('#666666');
  sh.getRange(INBOX_LOG_TOP - 1, 1, 1, 3).setValues([['Recently added (newest first)', 'When', 'Where it went']])
    .setFontWeight('bold').setBackground('#d9e2f3');
  sh.setFrozenRows(0);
}

function handleInboxEdit_(e) {
  const sh = e.range.getSheet();
  if (e.range.getRow() !== 5 || e.range.getColumn() !== 2 || e.range.getValue() !== true) return;   // the Sort it box (B5)
  const text = String(sh.getRange(INBOX_INPUT).getValue() || '').trim();
  const status = sh.getRange(INBOX_STATUS);
  if (!text) { status.setValue('Paste something into the yellow box first.'); sh.getRange(INBOX_GO).setValue(false); return; }
  status.setValue('Sorting… (about 10–30 seconds)');
  SpreadsheetApp.flush();
  try {
    const added = sortInbox_(text);
    sh.insertRowsAfter(INBOX_LOG_TOP - 1, added.length);
    sh.getRange(INBOX_LOG_TOP, 1, added.length, 3).setValues(added.map(function (a) {
      return [a.title, Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMM d, h:mm a'), a.where];
    })).setFontWeight('normal').setBackground(null).setWrap(true);
    sh.getRange(INBOX_INPUT).clearContent();
    status.setValue('Added ' + added.length + ' item' + (added.length === 1 ? '' : 's') + '. See below.');
    try { buildToday(new Date()); renderWeek(mondayOf_(new Date())); } catch (err) { }
  } catch (err) {
    status.setValue('Not sorted: ' + err.message + ' (your text is still in the box).');
  }
  sh.getRange(INBOX_GO).setValue(false);
}

/** Ask Claude where each piece goes, then write the rows. Returns [{title, where}]. */
function sortInbox_(text) {
  const key = PropertiesService.getUserProperties().getProperty('ANTHROPIC_API_KEY');
  if (!key) throw new Error('connect Claude first (Master Schedule menu > Connect Claude)');
  const ss = SpreadsheetApp.getActive();
  const tz = Session.getScriptTimeZone();
  const today = Utilities.formatDate(new Date(), tz, 'EEEE yyyy-MM-dd');

  // Describe the sheet as it is right now, so new columns and list options are picked up.
  const tabs = INBOX_TABS.filter(function (t) { return ss.getSheetByName(t); }).map(function (t) {
    const sh = ss.getSheetByName(t);
    const cols = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String)
      .filter(function (h) { return INBOX_SKIP_COLS.indexOf(h) < 0; });
    return '- ' + t + ': ' + cols.join(' | ');
  }).join('\n');
  const lists = ss.getSheetByName('Lists');
  const lv = lists.getRange(1, 1, Math.min(lists.getLastRow(), 121), lists.getLastColumn()).getDisplayValues();
  const options = lv[0].map(function (h, c) {
    const vals = lv.slice(1).map(function (r) { return r[c]; }).filter(String);
    return h && vals.length ? '- ' + h + ': ' + vals.join(', ') : '';
  }).filter(String).join('\n');
  const courses = rows_(ss, 'Courses').map(function (r) { return r['Course Code']; }).filter(String).join(', ');

  const system = [
    'You file a college student\'s incoming info into their Google Sheet planner. The student is recruiting for consulting (MBB, Big 4, boutiques).',
    'Today is ' + today + ' (time zone ' + tz + '). Resolve relative dates ("this Friday") from today.',
    'Split the input into separate items and choose the best tab for each:',
    '- Assignments & Exams: coursework, exams, and personal to-dos with a deadline (use Type "Other" for non-class to-dos, e.g. "reply to email by Thu 5 PM").',
    '- Recruiting Timeline: career events, company tours, info sessions, coffee chats on a date, application milestones.',
    '- Daily Schedule: personal time blocks (gym, club meetings, meals), including repeating ones.',
    '- Projects: steps of a multi-step project (case comp, group project).',
    '- Transactions: money spent or received.',
    '- Networking: a person the student met or talked to.',
    '- Recruiting Firms: a firm/program to track (application window, deadline).',
    'Tabs and their columns (use these exact column names):', tabs,
    'Dropdown options from the Lists tab (prefer these exact values where a column matches):', options,
    'Course codes: ' + (courses || 'none listed'),
    'Value formats: dates as YYYY-MM-DD; times as "h:mm AM/PM" on a 15-minute boundary; checkboxes as "true"/"false"; amounts as plain numbers.',
    'For anything with a time, fill Start and End. For an event with travel or a meeting point, start at the departure time and put the meeting point, address and what to bring in Notes.',
    'Set "Sync to Calendar?" to "true" for events and deadlines, and Status to "Not started" where that column exists.',
    'Also add a separate item for any action the student must take by a deadline (RSVP, reply, cancel by).',
    'Leave out columns you have no value for. Do not invent facts that are not in the input.',
  ].join('\n');

  const schema = {
    type: 'object',
    properties: {
      items: {
        type: 'array',
        items: {
          type: 'object',
          properties: {
            tab: { type: 'string', enum: INBOX_TABS },
            summary: { type: 'string', description: 'Short label for the log, e.g. "Firm office tour, Fri 11:30 AM"' },
            fields: {
              type: 'array',
              items: {
                type: 'object',
                properties: { column: { type: 'string' }, value: { type: 'string' } },
                required: ['column', 'value'], additionalProperties: false,
              },
            },
          },
          required: ['tab', 'summary', 'fields'], additionalProperties: false,
        },
      },
    },
    required: ['items'], additionalProperties: false,
  };

  const call = function (withFallback) {
    const payload = {
      model: CLAUDE_MODEL,
      max_tokens: 16000,
      output_config: { effort: 'medium', format: { type: 'json_schema', schema: schema } },
      system: system,
      messages: [{ role: 'user', content: text }],
    };
    const headers = { 'x-api-key': key, 'anthropic-version': '2026-10-21' };
    if (withFallback) {
      // If a safety check declines the request, retry it on a fallback model instead of failing.
      payload.fallbacks = 'default';
      headers['anthropic-beta'] = 'server-side-fallback-2026-07-01';
    }
    return UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: headers, payload: JSON.stringify(payload),
    });
  };
  let res = call(true);
  if (res.getResponseCode() === 400 && /fallback/i.test(res.getContentText())) res = call(false);
  const code = res.getResponseCode();
  const body = JSON.parse(res.getContentText() || '{}');
  if (code === 401) throw new Error('your API key was rejected; run Connect Claude again');
  if (code === 429) throw new Error('Claude is busy or your API credit ran out; try again in a minute');
  if (code !== 200) throw new Error('Claude returned an error (' + code + '): ' + ((body.error && body.error.message) || 'unknown'));
  if (body.stop_reason === 'refusal') throw new Error('Claude declined this one; add it by hand');
  if (body.stop_reason === 'max_tokens') throw new Error('that was too long to sort in one go; paste it in parts');
  const out = (body.content || []).filter(function (b) { return b.type === 'text'; }).map(function (b) { return b.text; }).join('');
  const items = JSON.parse(out).items || [];
  if (!items.length) throw new Error('Claude found nothing to add');

  return items.map(function (it) { return { title: it.summary, where: writeInboxItem_(ss, it) }; });
}

/** Write one item as a new row, converting dates/checkboxes/amounts. Returns where it went. */
function writeInboxItem_(ss, it) {
  const sh = ss.getSheetByName(it.tab);
  const col = headerIndex_(sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]);
  const row = firstEmptyRow_(sh);
  const skipped = [];
  it.fields.forEach(function (f) {
    const name = String(f.column).trim();
    if (col[name] === undefined || INBOX_SKIP_COLS.indexOf(name) >= 0) { skipped.push(name); return; }
    let v = String(f.value).trim();
    if (v === '') return;
    const m = v.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (m) v = new Date(+m[1], +m[2] - 1, +m[3]);
    else if (v === 'true' || v === 'false') v = v === 'true';
    else if (name === 'Amount' && !isNaN(Number(v.replace(/[$,]/g, '')))) v = Number(v.replace(/[$,]/g, ''));
    safeSet_(sh.getRange(row, col[name] + 1), [[v]]);
  });
  try { syncOneRow_(sh, row); } catch (err) { }
  return it.tab + ' (row ' + row + ')' + (skipped.length ? ' · skipped unknown column ' + skipped.join(', ') : '');
}


// =====================================================================
// Syllabus dates (read from the Fall 2026 syllabi on Oct 22). Menu:
// Master Schedule > Add syllabus dates. Safe to re-run: rows are tagged
// [syl:id], and anything Brightspace already has (same course, date and
// type) is skipped.
// =====================================================================

// [id, course, 'yyyy-mm-dd', start, end, type, weight, title, notes]
const SYLLABUS_ITEMS = [
  // Sample rows. Replace with the dates from your own syllabi.
  ['econ-ps4', 'ECON 201', '2027-02-10', '', '11:59 PM', 'Homework', '', 'Problem Set 4', 'Submit on the course site.'],
  ['econ-mt1', 'ECON 201', '2027-02-24', '10:00 AM', '11:20 AM', 'Midterm', '25%', 'Midterm 1', 'In class. Chapters 1-5.'],
  ['econ-fin', 'ECON 201', '2027-05-06', '8:00 AM', '10:00 AM', 'Final', '35%', 'Final Exam', 'Cumulative.'],
  ['stat-p1',  'STAT 150', '2027-03-03', '', '11:59 PM', 'Project', '10%', 'Project #1', 'Groups of up to 4.'],
  ['stat-ex2', 'STAT 150', '2027-04-07', '3:30 PM', '4:50 PM', 'Exam', '20%', 'Exam 2', 'Paper exam, no computers.'],
];

function importSyllabusDates() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName('Assignments & Exams');
  const col = headerIndex_(sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]);
  const exam = function (t) { return /Midterm|Final|Exam|Quiz/.test(String(t)); };
  const existing = rows_(ss, 'Assignments & Exams');
  const archived = archivedTags_(ss);
  const today = dOnly_(new Date());
  let added = 0, skipped = 0;
  SYLLABUS_ITEMS.forEach(function (it) {
    const id = it[0], course = it[1], p = it[2].split('-'), type = it[5];
    const date = new Date(+p[0], +p[1] - 1, +p[2]);
    if (date < today || archived.indexOf('[syl:' + id + ']') >= 0) return;
    const dup = existing.filter(function (r) {
      if (String(r['Notes'] || '').indexOf('[syl:' + id + ']') >= 0) return true;
      return r['Course'] === course && r['Date'] instanceof Date && sameDay_(r['Date'], date) &&
        (r['Type'] === type || (exam(r['Type']) && exam(type)));
    })[0];
    if (dup) {
      // Brightspace often lists exams without a time; fill it in from the syllabus.
      if (dup._row && it[3] && !dup['Start']) {
        safeSet_(sh.getRange(dup._row, col['Start'] + 1), [[it[3]]]);
        safeSet_(sh.getRange(dup._row, col['End'] + 1), [[it[4]]]);
        try { syncOneRow_(sh, dup._row); } catch (err) { }
      }
      skipped++;
      return;
    }
    const row = firstEmptyRow_(sh);
    const v = {
      'Title': it[7], 'Course': course, 'Date': date, 'Start': it[3], 'End': it[4], 'Type': type,
      'Status': 'Not started', 'Weight %': it[6], 'Notes': (it[8] ? it[8] + ' ' : '') + 'From syllabus [syl:' + id + ']',
      'Sync to Calendar?': MAJOR_TYPES.indexOf(type) >= 0,
    };
    Object.keys(v).forEach(function (h) { if (col[h] !== undefined && v[h] !== '') safeSet_(sh.getRange(row, col[h] + 1), [[v[h]]]); });
    try { syncOneRow_(sh, row); } catch (err) { }
    existing.push({ 'Course': course, 'Date': date, 'Type': type, 'Notes': '[syl:' + id + ']' });
    added++;
  });
  refreshViews_();
  ss.toast(added + ' syllabus dates added, ' + skipped + ' already in the sheet (e.g. from Brightspace).', 'Syllabus import', 10);
}


// =====================================================================
// Archive: finished rows move here instead of cluttering the task tabs.
// =====================================================================

const ARCHIVE_TAB = 'Archive';
const ARCHIVE_FROM = ['Assignments & Exams', 'Projects', 'Recruiting Timeline'];
const ARCHIVE_HEADERS = ['Restore', 'Archived On', 'From Tab', 'Title', 'Date', 'Course / Project / Firm', 'Type / Phase', 'Notes', 'Row Data'];

function createArchive_(ss) {
  let sh = ss.getSheetByName(ARCHIVE_TAB);
  if (sh) return sh;
  sh = ss.insertSheet(ARCHIVE_TAB);
  sh.setTabColor('#999999');
  sh.getRange(1, 1, 1, ARCHIVE_HEADERS.length).setValues([ARCHIVE_HEADERS])
    .setFontWeight('bold').setFontColor('#ffffff').setBackground('#1f3864');
  sh.setFrozenRows(1);
  [70, 110, 150, 300, 100, 170, 110, 300].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.hideColumns(ARCHIVE_HEADERS.length);   // Row Data: the original row, used by Restore
  return sh;
}

/** Copy a row to the top of Archive, then delete it from its tab. */
function archiveRow_(sh, row, col) {
  const ss = SpreadsheetApp.getActive();
  const ar = createArchive_(ss);
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const vals = sh.getRange(row, 1, 1, headers.length).getValues()[0];
  const data = {};
  headers.forEach(function (h, i) {
    h = String(h);
    if (!h || h === 'HOW TO USE' || h === 'Event ID' || h === 'Days Left') return;
    data[h] = vals[i] instanceof Date ? { d: vals[i].getTime() } : vals[i];
  });
  const pick = function (names) { for (let i = 0; i < names.length; i++) if (data[names[i]]) return data[names[i]]; return ''; };
  const date = data['Date'] && data['Date'].d ? new Date(data['Date'].d) : '';
  ar.insertRowAfter(1);
  ar.getRange(2, 1, 1, ARCHIVE_HEADERS.length).setValues([[false, new Date(), sh.getName(), data['Title'] || '', date,
    pick(['Course', 'Project', 'Firm (if any)']), pick(['Type', 'Phase']), data['Notes'] || '', JSON.stringify(data)]])
    .setFontWeight('normal').setFontColor('#000000').setBackground(null);
  ar.getRange(2, 1).insertCheckboxes();
  ar.getRange(2, 2).setNumberFormat('mmm d, h:mm am/pm');
  ar.getRange(2, 5).setNumberFormat('ddd m/d/yy');
  sh.deleteRow(row);
}

/** One-time sweep: move rows already marked Done into Archive. */
function archiveDoneRows_(ss) {
  ARCHIVE_FROM.forEach(function (tab) {
    const sh = ss.getSheetByName(tab);
    if (!sh) return;
    const col = headerIndex_(sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]);
    rows_(ss, tab).filter(function (r) { return r['Title'] && (r['Done'] === true || r['Status'] === 'Done'); })
      .sort(function (a, b) { return b._row - a._row; })
      .forEach(function (r) {
        if (r['Event ID']) { try { syncOneRow_(sh, r._row); } catch (err) { } }
        archiveRow_(sh, r._row, col);
      });
  });
}

function handleArchiveEdit_(e) {
  const sh = e.range.getSheet();
  if (e.range.getColumn() !== 1 || e.range.getRow() < 2 || e.range.getValue() !== true) return;
  const row = e.range.getRow();
  const v = sh.getRange(row, 1, 1, ARCHIVE_HEADERS.length).getValues()[0];
  const ss = SpreadsheetApp.getActive();
  const dest = ss.getSheetByName(String(v[2]));
  let data;
  try { data = JSON.parse(v[ARCHIVE_HEADERS.length - 1]); } catch (err) { data = null; }
  if (!dest || !data) { sh.getRange(row, 1).setValue(false); ss.toast('Could not restore this row.', 'Archive', 5); return; }
  const col = headerIndex_(dest.getRange(1, 1, 1, dest.getLastColumn()).getValues()[0]);
  const r = firstEmptyRow_(dest);
  data['Done'] = false;
  if (data['Status'] === 'Done') data['Status'] = 'In progress';
  Object.keys(data).forEach(function (h) {
    if (col[h] === undefined || data[h] === '' || data[h] === null) return;
    const val = data[h] && typeof data[h] === 'object' && data[h].d !== undefined ? new Date(data[h].d) : data[h];
    safeSet_(dest.getRange(r, col[h] + 1), [[val]]);
  });
  try { syncOneRow_(dest, r); } catch (err) { }
  sh.deleteRow(row);
  refreshViews_();
  ss.toast('Restored to ' + dest.getName() + '.', 'Archive', 5);
}

/** Every [bs:...] / [syl:...] tag in the Archive, so imports don't bring finished items back. */
function archivedTags_(ss) {
  const sh = ss.getSheetByName(ARCHIVE_TAB);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 8, sh.getLastRow() - 1, 1).getValues().map(function (r) {
    return (String(r[0]).match(/\[(bs|syl):[^\]]+\]/g) || []).join(' ');
  }).join(' ').split(' ').filter(String);
}
