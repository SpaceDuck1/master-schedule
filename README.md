# Master Schedule

A personal operating system for a college student, built on Google Sheets and Google Apps Script. One spreadsheet holds classes, assignments and exams, daily time blocks, a transaction-level budget, project timelines, and a consulting recruiting pipeline. An Apps Script layer turns the sheet into an app: it syncs events to Google Calendar, imports deadlines from the school's LMS (Brightspace) calendar feed, rebuilds a "Today" view every morning, and replaces almost all typing with dropdowns and checkboxes so it works well from a phone.

~2,200 lines of Apps Script (JavaScript) plus a Python generator for the spreadsheet template.

## Why I built it

My schedule lived in five places: Brightspace for deadlines, Google Calendar for classes, a notes app for recruiting, a banking app for spending, and my head for everything else. I wanted one source of truth that I could edit quickly (including on my phone between classes) and that would push the parts that matter onto my calendar automatically.

## Features

| Area | What it does |
|---|---|
| **Calendar sync** | One-way sync from four tabs (Daily Schedule, Assignments & Exams, Projects, Recruiting Timeline) to a dedicated Google Calendar. Creates, updates and deletes events, including daily/weekly/biweekly/monthly recurring series. Runs hourly and instantly on edit. |
| **LMS import** | Pulls the Brightspace iCal (.ics) feed every morning, parses it, guesses the item type (homework, quiz, midterm…), matches it to a course, and upserts rows without duplicating them. |
| **Class import** | Scans Google Calendar for repeating timed events, infers day patterns (e.g. `MWF`, `TR`) and times, and fills the Courses tab. |
| **Today view** | Rebuilt daily at ~4 AM: a half-hour time grid merging classes and planned blocks, a "Due Soon" list across all deadline sources with Done checkboxes, quick-add expense/task rows, and habit check-ins. |
| **Week view** | A Google Calendar-style 7 x 34 grid of dropdowns. Edits are diffed into Daily Schedule rows and synced; a per-day "Repeat weekly" box repeats blocks until the semester ends. |
| **Budget** | Transaction ledger feeding monthly category budgets with live `SUMIFS` formulas. |
| **Recruiting** | Firm pipeline (MBB, Big 4, boutiques) with status, next step and deadlines; a networking log that feeds per-firm contact counts; a milestone timeline. |
| **Dashboard** | Live formulas for spending, upcoming work and recruiting, plus habit streaks computed from a hidden log. |
| **Archive** | Ticking Done removes an item from the calendar and moves it to an Archive tab, where it can be restored with one checkbox. |
| **Study planner** | Loads a dated study plan into Projects as calendar blocks (idempotent, re-runnable). |
| **AI inbox (optional, off by default)** | Paste free text (an email, a syllabus snippet) and the Claude API splits it into items and files each into the right tab and column, using structured JSON output (a JSON schema that restricts each item to a valid tab), with the sheet's current headers and dropdown options given to the model so new columns are picked up automatically. |

## Architecture

```
            Brightspace .ics feed          Google Calendar (existing classes)
                     │                                  │
       importBrightspace() (daily)        importClassesFromCalendar()
                     ▼                                  ▼
 ┌─────────────────────────── Google Sheet (source of truth) ──────────────────────────┐
 │  Data tabs:  Courses · Assignments & Exams · Daily Schedule · Projects ·            │
 │              Transactions · Budget · Recruiting Firms · Recruiting Timeline ·       │
 │              Networking · Lists (all dropdown options) · Archive · Day Log (hidden) │
 │  Views:      Today (rebuilt daily) · Week (editable grid) · Dashboard (formulas)    │
 └──────────────────────────────────────────────────────────────────────────────────────┘
        │ installable onEdit trigger           │ hourly time trigger
        ▼ handleEdit_() routes by tab           ▼ syncAll()
   Week diff / Done / quick-add          syncRow_(): create · update · delete
        └───────────────┬──────────────────────┘
                        ▼
           "Master Schedule" Google Calendar (one-way, never touches other calendars)
```

| File | Role |
|---|---|
| `src/Code.gs` | Calendar sync engine, menu, recurrence rules, auto-sync trigger |
| `src/Interactive.gs` | Setup, Today/Week views, edit router, LMS and class importers, dashboard, archive, optional AI inbox |
| `src/StudyPlan.gs` | Study-plan loader (sample data) |
| `scripts/build_template.py` | openpyxl script that generates the starting `.xlsx` with formulas, validations and conditional formatting |

## Technical decisions

- **Sheets as the database, Calendar as a view.** Sync is deliberately one-way. Every synced row stores its Calendar event ID in a hidden column, so a sync is an idempotent upsert: create if no ID, update if the event exists, delete when the row is unticked, marked Done, or cleared. Events go to a separate calendar so the script can never overwrite personal events.
- **Recurring events.** Changing a row between one-off and repeating can't be done in place with `CalendarApp`, so the sync deletes and recreates the event and stores the new ID. `getEventSeriesById` also returns one-off events, so the code checks `isRecurringEvent()` to tell them apart.
- **Installable triggers instead of simple ones.** Simple `onEdit` can't call authorized services like `CalendarApp`, so setup installs an `onEdit` trigger plus hourly and daily time triggers. One router (`handleEdit_`) dispatches by tab and cell region.
- **Idempotent imports.** LMS rows carry a `[bs:UID]` tag from the iCal `UID`, syllabus rows a `[syl:id]` tag, and study blocks a `[plan:id]` tag. Re-running any importer updates rather than duplicates, and items already archived are skipped.
- **A hand-written iCal parser.** Handles line unfolding, escaped characters, UTC vs. floating times, and LMS quirks (a midnight due time means 11:59 PM the previous day; "availability" windows are ignored unless they belong to an exam).
- **Time-zone bug fix.** An imported sheet kept a different time zone from the script, which shifted every time value by hours. Setup aligns the two, and time cells are stored as text from dropdowns (`"7:30 AM"`) and parsed to minutes, which avoids Sheets' date-serial edge cases.
- **Dropdowns over typing.** All option lists live in one `Lists` tab, so changing an option is a data edit, not a code change. Validations are set to warn rather than reject, and a `safeSet_` helper writes values that a strict validation would otherwise block.
- **Fault-tolerant setup.** `setupInteractive()` runs about 20 steps, each in its own try/catch, and reports which ones failed. It's safe to re-run as a repair.
- **Usability testing.** I audited the system by walking through a simulated week of real use (logging a purchase from my phone, an LMS posting new homework, a coffee chat) and fixed the friction I found, such as phone users not having the custom menu (solved with hourly auto-sync and instant sync on edit).

## Setup

1. Generate the template: `pip install openpyxl && python scripts/build_template.py "Master Schedule.xlsx"`, then upload it to Google Drive and open it with Google Sheets.
2. In the sheet, open **Extensions > Apps Script**. Create three script files and paste in `src/Code.gs`, `src/Interactive.gs` and `src/StudyPlan.gs`. Save.
3. Reload the sheet. Run **Master Schedule > Set up / repair** and approve the permissions (Sheets, Calendar, external fetch for the iCal feed).
4. Optional: **Connect / change Brightspace feed** (paste your calendar subscription URL) and **Import classes from my Google Calendar**.

The feed URL and the optional API key are stored in Apps Script `PropertiesService`, never in the code.

## Tech

Google Apps Script (V8 JavaScript) · SpreadsheetApp · CalendarApp · UrlFetchApp · PropertiesService · time-driven and installable triggers · iCalendar (RFC 5545) parsing · Python / openpyxl · Anthropic Messages API (optional)

## Development

Designed and iterated by me over a semester of daily use, with AI pair-programming (Claude) for much of the code.

## License

MIT
