/**
 * Master Schedule -> Google Calendar sync (one way: Sheet to Calendar).
 *
 * Paste this into Extensions > Apps Script, save, then reload the sheet.
 * A "Master Schedule" menu appears with:
 *   - Sync to Calendar now: pushes every row whose "Sync to Calendar?" box is checked
 *     (this also runs every hour on its own once setup has run)
 *   - Brightspace and class imports, and Set up / repair
 *
 * Events go to a separate calendar called "Master Schedule", so they never
 * mix with (or overwrite) your existing events. Each synced row stores its
 * Event ID so later syncs update the event instead of duplicating it.
 * Unticking Sync, ticking Done, or deleting the title removes the event.
 */

const CALENDAR_NAME = 'Master Schedule';
const TIMEZONE = Session.getScriptTimeZone();

// Tabs that can create calendar events, and the column used as a title prefix.
const SYNC_TABS = {
  'Daily Schedule': { prefix: null },
  'Assignments & Exams': { prefix: 'Course' },
  'Projects': { prefix: 'Project' },
  'Recruiting Timeline': { prefix: 'Recruiting' },
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Master Schedule')
    .addItem('Sync to Calendar now', 'syncAll')
    .addItem('Pull deadlines from Brightspace', 'importBrightspace')
    .addItem('Add syllabus dates', 'importSyllabusDates')
    .addItem('Import classes from my Google Calendar', 'importClassesFromCalendar')
    .addItem('Connect / change Brightspace feed', 'connectBrightspace')
    .addSeparator()
    .addItem('Set up / repair (safe to re-run)', 'setupInteractive')
    .addToUi();
}

function syncAll() {
  const cal = getCalendar_();
  const ss = SpreadsheetApp.getActive();
  let created = 0, updated = 0, removed = 0, skipped = 0;

  Object.keys(SYNC_TABS).forEach(function (tab) {
    const sh = ss.getSheetByName(tab);
    if (!sh || sh.getLastRow() < 2) return;
    const data = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
    const col = headerIndex_(data[0]);
    if (col['Event ID'] === undefined || col['Sync to Calendar?'] === undefined) return;

    for (let r = 1; r < data.length; r++) {
      const res = syncRow_(cal, sh, tab, r + 1, data[r], col);
      if (res === 'created') created++;
      else if (res === 'updated') updated++;
      else if (res === 'removed') removed++;
      else if (res === 'skipped') skipped++;
    }
  });

  refreshDashboard();
  try {
    ss.toast(created + ' created, ' + updated + ' updated, ' + removed + ' removed' +
      (skipped ? ', ' + skipped + ' skipped (no valid date)' : ''), 'Calendar sync', 8);
  } catch (e) { /* no UI when run by the hourly trigger */ }
}

/**
 * Create, update or remove the calendar event for one row.
 * A row is on the calendar only while "Sync to Calendar?" is checked and it isn't Done.
 */
function syncRow_(cal, sh, tab, rowNum, row, col) {
  const title = String(row[col['Title']] || '').trim();
  const sv = row[col['Sync to Calendar?']];
  const sync = sv === true || String(sv).trim() === 'Yes';
  const done = row[col['Done']] === true || row[col['Status']] === 'Done';
  const id = String(row[col['Event ID']] || '').trim();
  const idCell = sh.getRange(rowNum, col['Event ID'] + 1);

  if (!sync || done || !title || title.indexOf('(example)') === 0) {
    if (id) { deleteEvent_(cal, id); idCell.clearContent(); return 'removed'; }
    return null;
  }
  const date = row[col['Date']];
  if (!(date instanceof Date)) return 'skipped';

  const ev = buildEvent_(tab, row, col, title, date);
  const existing = id ? findEvent_(cal, id) : null;
  if (existing) { updateEvent_(cal, existing, ev, idCell); return 'updated'; }
  idCell.setValue(createEvent_(cal, ev));
  return 'created';
}

/** Re-sync a single row by sheet and row number (used when you edit a row). */
function syncOneRow_(sh, rowNum) {
  const tab = sh.getName();
  if (!SYNC_TABS[tab]) return;
  const width = sh.getLastColumn();
  const col = headerIndex_(sh.getRange(1, 1, 1, width).getValues()[0]);
  if (col['Event ID'] === undefined) return;
  syncRow_(getCalendar_(), sh, tab, rowNum, sh.getRange(rowNum, 1, 1, width).getValues()[0], col);
}

// ---------- event building ----------

function buildEvent_(tab, row, col, title, date) {
  const cfg = SYNC_TABS[tab];
  let prefix = '';
  if (cfg.prefix === 'Recruiting') prefix = 'Recruiting';
  else if (cfg.prefix && col[cfg.prefix] !== undefined && row[col[cfg.prefix]]) prefix = row[col[cfg.prefix]];
  if (tab === 'Assignments & Exams' && row[col['Type']]) title = row[col['Type']] + ': ' + title;

  // Start/End may be time values or dropdown text like "7:30 AM".
  const sm = toMinutes_(row[col['Start']]), em = toMinutes_(row[col['End']]);
  const ev = {
    title: (prefix ? '[' + prefix + '] ' : '') + title,
    allDay: false,
    location: col['Location'] !== undefined ? String(row[col['Location']] || '') : '',
    description: 'From Master Schedule > ' + tab +
      (col['Notes'] !== undefined && row[col['Notes']] ? '\n\n' + row[col['Notes']] : ''),
    repeat: col['Repeat'] !== undefined ? String(row[col['Repeat']] || 'None') : 'None',
    until: col['Repeat Until'] !== undefined ? row[col['Repeat Until']] : '',
  };

  if (sm !== null) {
    ev.start = at_(date, sm);
    ev.end = em !== null ? at_(date, em) : new Date(ev.start.getTime() + 60 * 60000);
    if (ev.end <= ev.start) ev.end = new Date(ev.start.getTime() + 60 * 60000);
  } else if (em !== null) {
    // A due time only (e.g. 11:59 PM): make a 30-minute block ending at the due time.
    ev.end = at_(date, em);
    ev.start = new Date(ev.end.getTime() - 30 * 60000);
  } else {
    ev.allDay = true;
    ev.start = new Date(date.getFullYear(), date.getMonth(), date.getDate());
  }
  return ev;
}

function at_(day, mins) {
  return new Date(day.getFullYear(), day.getMonth(), day.getDate(), Math.floor(mins / 60), mins % 60);
}

function rebuildTodayNow() { buildToday(new Date()); }

function recurrence_(ev) {
  if (!ev.repeat || ev.repeat === 'None') return null;
  const rec = CalendarApp.newRecurrence();
  let rule;
  if (ev.repeat === 'Daily') rule = rec.addDailyRule();
  else if (ev.repeat === 'Weekly') rule = rec.addWeeklyRule();
  else if (ev.repeat === 'Biweekly') rule = rec.addWeeklyRule().interval(2);
  else if (ev.repeat === 'Monthly') rule = rec.addMonthlyRule();
  else return null;
  if (ev.until instanceof Date) {
    rule.until(new Date(ev.until.getFullYear(), ev.until.getMonth(), ev.until.getDate(), 23, 59));
  }
  return rec;
}

function createEvent_(cal, ev) {
  const rec = recurrence_(ev);
  const opts = { description: ev.description, location: ev.location };
  let created;
  if (rec) {
    created = ev.allDay ? cal.createAllDayEventSeries(ev.title, ev.start, rec, opts)
                        : cal.createEventSeries(ev.title, ev.start, ev.end, rec, opts);
  } else {
    created = ev.allDay ? cal.createAllDayEvent(ev.title, ev.start, opts)
                        : cal.createEvent(ev.title, ev.start, ev.end, opts);
  }
  return created.getId();
}

function updateEvent_(cal, existing, ev, idCell) {
  const rec = recurrence_(ev);
  const isSeries = existing.isSeries;
  // Switching between one-off and repeating is simplest as delete + recreate.
  if (Boolean(rec) !== isSeries) {
    existing.obj.deleteEventSeries ? existing.obj.deleteEventSeries() : existing.obj.deleteEvent();
    idCell.setValue(createEvent_(cal, ev));
    return;
  }
  const e = existing.obj;
  e.setTitle(ev.title);
  e.setDescription(ev.description);
  e.setLocation(ev.location);
  if (isSeries) {
    ev.allDay ? e.setRecurrence(rec, ev.start) : e.setRecurrence(rec, ev.start, ev.end);
  } else if (ev.allDay) {
    e.setAllDayDate(ev.start);
  } else {
    e.setTime(ev.start, ev.end);
  }
}

function findEvent_(cal, id) {
  try {
    const series = cal.getEventSeriesById(id);
    if (series) {
      // getEventSeriesById also returns one-off events; tell them apart.
      const one = cal.getEventById(id);
      const isSeries = one ? one.isRecurringEvent() : true;
      return { obj: isSeries ? series : one, isSeries: isSeries };
    }
  } catch (e) { /* event was deleted in Calendar */ }
  return null;
}

function deleteEvent_(cal, id) {
  const found = findEvent_(cal, id);
  if (!found) return;
  try {
    found.isSeries ? found.obj.deleteEventSeries() : found.obj.deleteEvent();
  } catch (e) { /* already gone */ }
}

function getCalendar_() {
  const cals = CalendarApp.getCalendarsByName(CALENDAR_NAME);
  return cals.length ? cals[0] : CalendarApp.createCalendar(CALENDAR_NAME, { color: CalendarApp.Color.BLUE });
}

function headerIndex_(headers) {
  const m = {};
  headers.forEach(function (h, i) { m[String(h).trim()] = i; });
  return m;
}

// ---------- dashboard ----------

function refreshDashboard() {
  // The Dashboard's numbers are live formulas; only habit streaks need a refresh.
  try { updateHabitStreaks_(SpreadsheetApp.getActive()); } catch (e) { console.error('habit streaks', e); }
}

// ---------- auto-sync ----------

function turnOnAutoSync() {
  turnOffAutoSync();
  ScriptApp.newTrigger('syncAll').timeBased().everyHours(1).create();
  SpreadsheetApp.getActive().toast('Calendar will sync every hour.', 'Auto-sync on', 5);
}

function turnOffAutoSync() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'syncAll') ScriptApp.deleteTrigger(t);
  });
}
