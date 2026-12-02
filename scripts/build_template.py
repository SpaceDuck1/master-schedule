import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.utils import get_column_letter as L

N = 300  # rows covered by formulas/validation
NAVY = "1F3864"; LIGHT = "D9E2F3"; GRAY = "808080"
hdr_font = Font(bold=True, color="FFFFFF"); hdr_fill = PatternFill("solid", fgColor=NAVY)
ex_font = Font(italic=True, color=GRAY)
thin = Side(style="thin", color="BFBFBF")

wb = Workbook()
wb.remove(wb.active)

LISTS = {
    "YesNo": ["Yes", "No"],
    "EventCategory": ["Class", "Study", "Work", "Gym", "Club", "Social", "Personal", "Recruiting", "Errand", "Other"],
    "Recurring": ["None", "Daily", "Weekly", "Biweekly", "Monthly"],
    "AssignType": ["Homework", "Reading", "Quiz", "Midterm", "Final", "Exam", "Paper", "Project", "Presentation", "Lab"],
    "TaskStatus": ["Not started", "In progress", "Done", "Blocked"],
    "TxnType": ["Expense", "Income"],
    "TxnCategory": ["Rent/Housing", "Groceries", "Dining Out", "Coffee", "Transport", "Subscriptions", "School Supplies",
                    "Entertainment", "Clothing", "Health", "Travel", "Recruiting (attire, travel)", "Gifts", "Other",
                    "Paycheck", "Family Support", "Scholarship", "Other Income"],
    "Payment": ["Debit", "Credit", "Cash", "Venmo", "Zelle", "Apple Pay", "Meal Plan", "Other"],
    "FirmTier": ["MBB", "Big 4", "Boutique", "Other"],
    "AppStatus": ["Researching", "Networking", "Applied", "Online Test", "First Round", "Final Round", "Offer", "Rejected", "Declined", "Not applying"],
    "Phase": ["Foundation", "Networking", "Applications", "Case Prep", "Interviews", "Decision"],
    "Priority": ["High", "Medium", "Low"],
}

def header(ws, row, cols, widths=None):
    for i, c in enumerate(cols, 1):
        cell = ws.cell(row=row, column=i, value=c)
        cell.font = hdr_font; cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 30
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[L(i)].width = w
    ws.freeze_panes = ws.cell(row=row + 1, column=1)

def dv_list(ws, listname, col, start=2):
    idx = list(LISTS).index(listname) + 1
    rng = f"Lists!${L(idx)}$2:${L(idx)}${len(LISTS[listname]) + 1}"
    dv = DataValidation(type="list", formula1=f"={rng}", allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"{col}{start}:{col}{N}")

def fmt(ws, col, numfmt, start=2, rows=100):
    for r in range(start, rows + 1):
        ws[f"{col}{r}"].number_format = numfmt

def example(ws, row, values):
    for i, v in enumerate(values, 1):
        c = ws.cell(row=row, column=i, value=v)
        if not (isinstance(v, str) and v.startswith("=")):
            c.font = ex_font

from datetime import date, time
D = lambda m, d, y=2026: date(y, m, d)

# ---------------- Dashboard ----------------
ws = wb.create_sheet("Dashboard")
ws["A1"] = "MASTER SCHEDULE"; ws["A1"].font = Font(bold=True, size=20, color=NAVY)
ws["A2"] = '=TEXT(TODAY(),"dddd, mmmm d, yyyy")'; ws["A2"].font = Font(italic=True, color=GRAY)
ws.column_dimensions["A"].width = 38; ws.column_dimensions["B"].width = 20
ws.column_dimensions["C"].width = 4
for c, w in zip("DEFG", [14, 40, 22, 14]): ws.column_dimensions[c].width = w

def section(ws, cell, text):
    ws[cell] = text; ws[cell].font = Font(bold=True, size=12, color="FFFFFF"); ws[cell].fill = hdr_fill

section(ws, "A4", "THIS MONTH'S MONEY"); ws["B4"].fill = hdr_fill
mstart = "EOMONTH(TODAY(),-1)+1"; mend = "EOMONTH(TODAY(),0)"
money = [
    ("Spent this month", f'=SUMIFS(Transactions!$E:$E,Transactions!$D:$D,"Expense",Transactions!$A:$A,">="&{mstart},Transactions!$A:$A,"<="&{mend})'),
    ("Income this month", f'=SUMIFS(Transactions!$E:$E,Transactions!$D:$D,"Income",Transactions!$A:$A,">="&{mstart},Transactions!$A:$A,"<="&{mend})'),
    ("Net this month", "=B6-B5"),
    ("Monthly budget (all categories)", "=Budget!$B$19"),
    ("Budget left this month", "=B8-B5"),
]
for i, (k, f) in enumerate(money, 5):
    ws[f"A{i}"] = k; ws[f"B{i}"] = f; ws[f"B{i}"].number_format = '"$"#,##0.00;[Red]-"$"#,##0.00'

section(ws, "A11", "SCHOOL"); ws["B11"].fill = hdr_fill
school = [
    ("Assignments due in next 7 days", '=COUNTIFS(\'Assignments & Exams\'!$C:$C,">="&TODAY(),\'Assignments & Exams\'!$C:$C,"<="&TODAY()+7,\'Assignments & Exams\'!$H:$H,"<>Done")'),
    ("Overdue (not marked Done)", '=COUNTIFS(\'Assignments & Exams\'!$C:$C,"<"&TODAY(),\'Assignments & Exams\'!$H:$H,"<>Done")'),
    ("Next exam date", '=IF(MIN(IF(_xlfn.MINIFS(\'Assignments & Exams\'!$C:$C,\'Assignments & Exams\'!$G:$G,"Midterm",\'Assignments & Exams\'!$C:$C,">="&TODAY())=0,99999,_xlfn.MINIFS(\'Assignments & Exams\'!$C:$C,\'Assignments & Exams\'!$G:$G,"Midterm",\'Assignments & Exams\'!$C:$C,">="&TODAY())),IF(_xlfn.MINIFS(\'Assignments & Exams\'!$C:$C,\'Assignments & Exams\'!$G:$G,"Final",\'Assignments & Exams\'!$C:$C,">="&TODAY())=0,99999,_xlfn.MINIFS(\'Assignments & Exams\'!$C:$C,\'Assignments & Exams\'!$G:$G,"Final",\'Assignments & Exams\'!$C:$C,">="&TODAY())),IF(_xlfn.MINIFS(\'Assignments & Exams\'!$C:$C,\'Assignments & Exams\'!$G:$G,"Exam",\'Assignments & Exams\'!$C:$C,">="&TODAY())=0,99999,_xlfn.MINIFS(\'Assignments & Exams\'!$C:$C,\'Assignments & Exams\'!$G:$G,"Exam",\'Assignments & Exams\'!$C:$C,">="&TODAY())))=99999,"none",MIN(IF(_xlfn.MINIFS(\'Assignments & Exams\'!$C:$C,\'Assignments & Exams\'!$G:$G,"Midterm",\'Assignments & Exams\'!$C:$C,">="&TODAY())=0,99999,_xlfn.MINIFS(\'Assignments & Exams\'!$C:$C,\'Assignments & Exams\'!$G:$G,"Midterm",\'Assignments & Exams\'!$C:$C,">="&TODAY())),IF(_xlfn.MINIFS(\'Assignments & Exams\'!$C:$C,\'Assignments & Exams\'!$G:$G,"Final",\'Assignments & Exams\'!$C:$C,">="&TODAY())=0,99999,_xlfn.MINIFS(\'Assignments & Exams\'!$C:$C,\'Assignments & Exams\'!$G:$G,"Final",\'Assignments & Exams\'!$C:$C,">="&TODAY())),IF(_xlfn.MINIFS(\'Assignments & Exams\'!$C:$C,\'Assignments & Exams\'!$G:$G,"Exam",\'Assignments & Exams\'!$C:$C,">="&TODAY())=0,99999,_xlfn.MINIFS(\'Assignments & Exams\'!$C:$C,\'Assignments & Exams\'!$G:$G,"Exam",\'Assignments & Exams\'!$C:$C,">="&TODAY()))))'),
    ("Exams in next 30 days", '=COUNTIFS(\'Assignments & Exams\'!$G:$G,"Midterm",\'Assignments & Exams\'!$C:$C,">="&TODAY(),\'Assignments & Exams\'!$C:$C,"<="&TODAY()+30)+COUNTIFS(\'Assignments & Exams\'!$G:$G,"Final",\'Assignments & Exams\'!$C:$C,">="&TODAY(),\'Assignments & Exams\'!$C:$C,"<="&TODAY()+30)+COUNTIFS(\'Assignments & Exams\'!$G:$G,"Exam",\'Assignments & Exams\'!$C:$C,">="&TODAY(),\'Assignments & Exams\'!$C:$C,"<="&TODAY()+30)'),
]
for i, (k, f) in enumerate(school, 12):
    ws[f"A{i}"] = k; ws[f"B{i}"] = f
ws["B14"].number_format = "ddd mmm d"

section(ws, "A17", "PROJECTS & RECRUITING"); ws["B17"].fill = hdr_fill
pr = [
    ("Project tasks due in next 7 days", '=COUNTIFS(Projects!$C:$C,">="&TODAY(),Projects!$C:$C,"<="&TODAY()+7,Projects!$H:$H,"<>Done")'),
    ("Firms in active process", '=COUNTIF(\'Recruiting Firms\'!$H:$H,"Networking")+COUNTIF(\'Recruiting Firms\'!$H:$H,"Applied")+COUNTIF(\'Recruiting Firms\'!$H:$H,"Online Test")+COUNTIF(\'Recruiting Firms\'!$H:$H,"First Round")+COUNTIF(\'Recruiting Firms\'!$H:$H,"Final Round")'),
    ("Networking chats logged", "=COUNTA(Networking!$A$2:$A$1000)"),
    ("Follow-ups due in next 7 days", '=COUNTIFS(Networking!$H:$H,">="&TODAY(),Networking!$H:$H,"<="&TODAY()+7)'),
    ("Recruiting milestones in next 30 days", '=COUNTIFS(\'Recruiting Timeline\'!$C:$C,">="&TODAY(),\'Recruiting Timeline\'!$C:$C,"<="&TODAY()+30)'),
]
for i, (k, f) in enumerate(pr, 18):
    ws[f"A{i}"] = k; ws[f"B{i}"] = f

section(ws, "D4", "NEXT 14 DAYS (everything with a date)")
for c in "EFG": ws[f"{c}4"].fill = hdr_fill
for i, h in enumerate(["Date", "What", "Where it lives", "Start"]):
    c = ws.cell(row=5, column=4 + i, value=h); c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor=LIGHT)
ws["D5"].value = "Date"
ws["D6"] = "(This list is filled in automatically; see the note in step 3.)"
ws["D6"].font = ex_font
for r in range(6, 41):
    ws[f"D{r}"].number_format = "ddd mmm d"; ws[f"G{r}"].number_format = "h:mm AM/PM"

for r in range(5, 23):
    ws[f"A{r}"].border = Border(bottom=thin)

# ---------------- Daily Schedule ----------------
ws = wb.create_sheet("Daily Schedule")
cols = ["Title", "Category", "Date", "Start", "End", "Location", "Repeat", "Repeat Until", "Notes", "Sync to Calendar?", "Event ID"]
header(ws, 1, cols, [30, 14, 13, 11, 11, 20, 11, 13, 32, 12, 18])
dv_list(ws, "EventCategory", "B"); dv_list(ws, "Recurring", "G"); dv_list(ws, "YesNo", "J")
fmt(ws, "C", "ddd mm/dd/yy"); fmt(ws, "H", "mm/dd/yy"); fmt(ws, "D", "h:mm AM/PM"); fmt(ws, "E", "h:mm AM/PM")
example(ws, 2, ["(example) Gym", "Gym", D(10, 22), time(7, 0), time(8, 0), "Rec Center", "Weekly", D(12, 15), "Delete this row", "No", ""])

# ---------------- Courses ----------------
ws = wb.create_sheet("Courses")
cols = ["Course Code", "Course Name", "Professor", "Days", "Start", "End", "Location", "Semester Start", "Semester End", "Credits", "Current Grade", "Office Hours", "Notes"]
header(ws, 1, cols, [12, 30, 18, 10, 11, 11, 18, 13, 13, 8, 12, 24, 30])
fmt(ws, "E", "h:mm AM/PM"); fmt(ws, "F", "h:mm AM/PM"); fmt(ws, "H", "mm/dd/yy"); fmt(ws, "I", "mm/dd/yy")
example(ws, 2, ["ECON 201", "(example) Intermediate Micro", "Prof. Smith", "MWF", time(10, 0), time(10, 50), "Hall 101", D(8, 26), D(12, 12), 3, "", "Tue 2-4pm", "Delete this row"])
ws["A4"] = "Days: use letters M T W R F S U (R = Thursday). Class meetings can be synced to Calendar as weekly repeats in step 3."
ws["A4"].font = ex_font

# ---------------- Assignments & Exams ----------------
ws = wb.create_sheet("Assignments & Exams")
cols = ["Title", "Course", "Date", "Start", "End", "Days Left", "Type", "Status", "Weight %", "Grade", "Notes", "Sync to Calendar?", "Event ID"]
header(ws, 1, cols, [30, 12, 13, 11, 11, 10, 12, 12, 9, 8, 30, 12, 18])
dv_list(ws, "AssignType", "G"); dv_list(ws, "TaskStatus", "H"); dv_list(ws, "YesNo", "L")
cdv = DataValidation(type="list", formula1="=Courses!$A$2:$A$50", allow_blank=True); ws.add_data_validation(cdv); cdv.add(f"B2:B{N}")
fmt(ws, "C", "ddd mm/dd/yy"); fmt(ws, "D", "h:mm AM/PM"); fmt(ws, "E", "h:mm AM/PM"); fmt(ws, "I", "0%")
for r in range(2, N + 1):
    ws[f"F{r}"] = f'=IF(OR(C{r}="",H{r}="Done"),"",C{r}-TODAY())'
example(ws, 2, ["(example) Problem Set 4", "ECON 201", D(10, 28), None, time(23, 59), f'=IF(OR(C2="",H2="Done"),"",C2-TODAY())', "Homework", "Not started", 0.05, "", "Delete this row", "Yes", ""])
ws.conditional_formatting.add(f"A2:M{N}", FormulaRule(formula=['$H2="Done"'], font=Font(color=GRAY, strike=True)))
ws.conditional_formatting.add(f"F2:F{N}", CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", fgColor="F4CCCC")))
ws.conditional_formatting.add(f"F2:F{N}", CellIsRule(operator="between", formula=["0", "3"], fill=PatternFill("solid", fgColor="FCE5CD")))
ws.conditional_formatting.add(f"G2:G{N}", FormulaRule(formula=['OR($G2="Midterm",$G2="Final",$G2="Exam")'], font=Font(bold=True, color="C00000")))

# ---------------- Projects ----------------
ws = wb.create_sheet("Projects")
cols = ["Title", "Project", "Date", "Start", "End", "Start Date", "Days Left", "Status", "% Done", "Priority", "Notes", "Sync to Calendar?", "Event ID"]
header(ws, 1, cols, [30, 20, 13, 11, 11, 13, 10, 12, 9, 10, 30, 12, 18])
dv_list(ws, "TaskStatus", "H"); dv_list(ws, "Priority", "J"); dv_list(ws, "YesNo", "L")
fmt(ws, "C", "ddd mm/dd/yy"); fmt(ws, "F", "mm/dd/yy"); fmt(ws, "D", "h:mm AM/PM"); fmt(ws, "E", "h:mm AM/PM"); fmt(ws, "I", "0%")
for r in range(2, N + 1):
    ws[f"G{r}"] = f'=IF(OR(C{r}="",H{r}="Done"),"",C{r}-TODAY())'
example(ws, 2, ["(example) Draft slide deck", "Case Comp", D(11, 5), None, None, D(10, 25), None, "In progress", 0.3, "High", "Date = due date. Delete this row", "Yes", ""])
ws["G2"] = '=IF(OR(C2="",H2="Done"),"",C2-TODAY())'
ws.conditional_formatting.add(f"A2:M{N}", FormulaRule(formula=['$H2="Done"'], font=Font(color=GRAY, strike=True)))
ws.conditional_formatting.add(f"G2:G{N}", CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", fgColor="F4CCCC")))

# ---------------- Transactions ----------------
ws = wb.create_sheet("Transactions")
cols = ["Date", "Description", "Category", "Type", "Amount", "Payment Method", "Month", "Notes"]
header(ws, 1, cols, [13, 30, 24, 10, 12, 15, 10, 30])
dv_list(ws, "TxnCategory", "C"); dv_list(ws, "TxnType", "D"); dv_list(ws, "Payment", "F")
fmt(ws, "A", "mm/dd/yy"); fmt(ws, "E", '"$"#,##0.00')
for r in range(2, N + 1):
    ws[f"G{r}"] = f'=IF(A{r}="","",TEXT(A{r},"yyyy-mm"))'
example(ws, 2, [D(10, 21), "(example) Chipotle", "Dining Out", "Expense", 14.25, "Debit", '=IF(A2="","",TEXT(A2,"yyyy-mm"))', "Delete this row"])
ws.conditional_formatting.add(f"E2:E{N}", FormulaRule(formula=['$D2="Income"'], font=Font(color="38761D")))

# ---------------- Budget ----------------
ws = wb.create_sheet("Budget")
ws["A1"] = "MONTHLY BUDGET"; ws["A1"].font = Font(bold=True, size=16, color=NAVY)
ws["A2"] = "Month (YYYY-MM):"; ws["B2"] = '=TEXT(TODAY(),"yyyy-mm")'
ws["C2"] = "Type a month like 2026-11 here to view another month."; ws["C2"].font = ex_font
ws["B2"].fill = PatternFill("solid", fgColor="FFF2CC"); ws["B2"].font = Font(bold=True)
cols = ["Category", "Monthly Budget", "Spent", "Remaining", "% Used"]
for i, c in enumerate(cols, 1):
    cell = ws.cell(row=4, column=i, value=c); cell.font = hdr_font; cell.fill = hdr_fill
for c, w in zip("ABCDE", [28, 15, 13, 13, 10]): ws.column_dimensions[c].width = w
exp = [c for c in LISTS["TxnCategory"] if c not in ("Paycheck", "Family Support", "Scholarship", "Other Income")]
for i, cat in enumerate(exp, 5):
    ws[f"A{i}"] = cat
    ws[f"C{i}"] = f'=SUMIFS(Transactions!$E:$E,Transactions!$C:$C,A{i},Transactions!$D:$D,"Expense",Transactions!$G:$G,$B$2)'
    ws[f"D{i}"] = f"=B{i}-C{i}"
    ws[f"E{i}"] = f'=IF(B{i}=0,"",C{i}/B{i})'
    for c in "BCD": ws[f"{c}{i}"].number_format = '"$"#,##0.00;[Red]-"$"#,##0.00'
    ws[f"E{i}"].number_format = "0%"
    ws[f"B{i}"].fill = PatternFill("solid", fgColor="FFF2CC")
last = 4 + len(exp); t = last + 1
assert t == 19, t
ws[f"A{t}"] = "TOTAL"; ws[f"A{t}"].font = Font(bold=True)
for c in "BCD":
    ws[f"{c}{t}"] = f"=SUM({c}5:{c}{last})"; ws[f"{c}{t}"].font = Font(bold=True); ws[f"{c}{t}"].number_format = '"$"#,##0.00;[Red]-"$"#,##0.00'
ws[f"E{t}"] = f'=IF(B{t}=0,"",C{t}/B{t})'; ws[f"E{t}"].number_format = "0%"
ws.conditional_formatting.add(f"E5:E{t}", CellIsRule(operator="greaterThan", formula=["1"], fill=PatternFill("solid", fgColor="F4CCCC")))
ws.conditional_formatting.add(f"E5:E{t}", CellIsRule(operator="between", formula=["0.8", "1"], fill=PatternFill("solid", fgColor="FCE5CD")))
ws[f"A{t+2}"] = "Income this month"; ws[f"B{t+2}"] = '=SUMIFS(Transactions!$E:$E,Transactions!$D:$D,"Income",Transactions!$G:$G,$B$2)'
ws[f"A{t+3}"] = "Net (income - spent)"; ws[f"B{t+3}"] = f"=B{t+2}-C{t}"
for r in (t + 2, t + 3): ws[f"B{r}"].number_format = '"$"#,##0.00;[Red]-"$"#,##0.00'
ws[f"A{t+5}"] = "Fill in the yellow Monthly Budget cells. Spending is pulled from the Transactions tab automatically."
ws[f"A{t+5}"].font = ex_font
ws.freeze_panes = "A5"

# ---------------- Recruiting Firms ----------------
ws = wb.create_sheet("Recruiting Firms")
cols = ["Firm", "Tier", "Program / Role", "Target Class Year", "App Opens", "Deadline", "Offices of Interest", "Status", "Contacts", "Next Step", "Next Step Date", "Link", "Notes"]
header(ws, 1, cols, [22, 10, 28, 12, 12, 12, 18, 13, 9, 28, 13, 26, 30])
dv_list(ws, "FirmTier", "B"); dv_list(ws, "AppStatus", "H")
for c in "EFK": fmt(ws, c, "mm/dd/yy")
firms = [("McKinsey & Company", "MBB"), ("Boston Consulting Group", "MBB"), ("Bain & Company", "MBB"),
         ("Deloitte (Consulting / Monitor)", "Big 4"), ("PwC (Strategy&)", "Big 4"), ("EY-Parthenon", "Big 4"), ("KPMG", "Big 4"),
         ("Oliver Wyman", "Boutique"), ("L.E.K. Consulting", "Boutique"), ("Kearney", "Boutique"), ("Roland Berger", "Boutique"),
         ("Simon-Kucher", "Boutique"), ("ZS Associates", "Boutique"), ("Putnam Associates", "Boutique"), ("Alvarez & Marsal", "Boutique"),
         ("Accenture Strategy", "Other")]
for i, (f, tier) in enumerate(firms, 2):
    ws[f"A{i}"] = f; ws[f"B{i}"] = tier; ws[f"H{i}"] = "Researching"
    prog = {"McKinsey & Company": ("Sophomore Summer BA / Connect with McKinsey; then Summer 2028 BA Intern", "Submit Connect with McKinsey profile", D(11,20)),
            "Boston Consulting Group": ("Growing Future Leaders (soph); then Summer 2028 Associate Intern", "Check early program dates", D(1,15,2027)),
            "Bain & Company": ("BEL / First Forward / CREW (soph); then Summer 2028 AC Intern", "Check eligibility + apply by 11/30 (est.)", D(10,28))}.get(f)
    if prog:
        ws[f"C{i}"], ws[f"J{i}"], ws[f"K{i}"] = prog
    ws[f"D{i}"] = "Summer 2028"
    ws[f"I{i}"] = f'=COUNTIF(Networking!$C:$C,"*"&LEFT(A{i},FIND(" ",A{i}&" ")-1)&"*")'
ws.conditional_formatting.add(f"A2:M{N}", FormulaRule(formula=['$H2="Offer"'], fill=PatternFill("solid", fgColor="D9EAD3")))
ws.conditional_formatting.add(f"A2:M{N}", FormulaRule(formula=['OR($H2="Rejected",$H2="Not applying")'], font=Font(color=GRAY)))

# ---------------- Recruiting Timeline ----------------
ws = wb.create_sheet("Recruiting Timeline")
cols = ["Title", "Phase", "Date", "Start", "End", "Firm (if any)", "Status", "Notes", "Sync to Calendar?", "Event ID"]
header(ws, 1, cols, [40, 14, 13, 11, 11, 20, 12, 40, 12, 18])
dv_list(ws, "Phase", "B"); dv_list(ws, "TaskStatus", "G"); dv_list(ws, "YesNo", "I")
fmt(ws, "C", "ddd mm/dd/yy"); fmt(ws, "D", "h:mm AM/PM"); fmt(ws, "E", "h:mm AM/PM")
TL = [
 # title, phase, date, firm, notes, sync
 ("Check eligibility for Bain sophomore programs (BEL, First Forward, CREW)", "Foundation", D(10,28), "Bain & Company", "Programs target sophomores graduating winter 2028 to spring 2029; some are for specific groups. Confirm on Bain's site.", "Yes"),
 ("Resume v1 reviewed at career center", "Foundation", D(11,6), "", "One page, impact bullets with numbers. You'll need this for every early program.", "Yes"),
 ("Join consulting club / sign up for a case competition", "Foundation", D(11,13), "", "Clubs run case workshops and alumni events, which is where most early networking happens.", "No"),
 ("Submit Connect with McKinsey profile", "Foundation", D(11,20), "McKinsey & Company", "Open to North American undergrads interested in 2028 internships; open through 6/30/27. Also ask the career center about McKinsey's Sophomore Summer BA program.", "Yes"),
 ("DEADLINE: Bain sophomore programs (est.)", "Applications", D(11,30), "Bain & Company", "Estimated from recent cycles (Nov 30). Verify the exact date on Bain's careers page.", "Yes"),
 ("Research Big 4 sophomore programs (Deloitte Discovery, PwC Start/Elevate, EY Summer Leadership, KPMG)", "Foundation", D(12,4), "", "These usually open in late fall or winter. Add each one to Recruiting Firms with its real deadline once it's posted.", "Yes"),
 ("Build target alumni list (30 names across MBB, Big 4, boutiques)", "Networking", D(1,15,2027), "", "Use LinkedIn alumni search plus the club directory. Log every chat in the Networking tab.", "Yes"),
 ("Apply to Big 4 / BCG early programs that are open (est.)", "Applications", D(1,31,2027), "", "Many sophomore programs close Jan to Mar. Confirm each deadline.", "Yes"),
 ("Networking cadence: 2 coffee chats per week", "Networking", D(2,1,2027), "", "Runs Feb through May. Send a thank-you within 24 hours and set a follow-up date.", "No"),
 ("Start case prep (frameworks + 2-3 cases/week)", "Case Prep", D(3,1,2027), "", "You need at least 6 to 8 weeks of prep before the June MBB deadlines. Practice mental math every day.", "Yes"),
 ("Resume final for summer 2028 apps + ask for referrals", "Applications", D(4,15,2027), "", "Ask the alumni you've built relationships with for referrals before applications open.", "Yes"),
 ("Mock interviews: 20+ live cases done", "Case Prep", D(5,31,2027), "", "Use club partners and alumni mocks. Track your weak spots.", "Yes"),
 ("BCG summer 2028 internship priority deadline (est.)", "Applications", D(6,1,2027), "Boston Consulting Group", "Historically early June. Watch BCG careers from May on.", "Yes"),
 ("Prep online assessments (McKinsey Solve, BCG Casey, Bain test)", "Case Prep", D(6,15,2027), "", "Firms send these right after you apply.", "No"),
 ("Bain Round 1 / McKinsey priority deadline (est.)", "Applications", D(7,15,2027), "", "Historically July. Apply in Round 1, since your odds are best there.", "Yes"),
 ("MBB first-round interviews (est.)", "Interviews", D(8,30,2027), "", "Roughly Aug to Sep. Block out time on your calendar.", "No"),
 ("Big 4 strategy apps submitted (EY-Parthenon, Strategy&, Deloitte S&O)", "Applications", D(10,1,2027), "", "Rolling Sep to Nov, and cohorts fill early, so aim to submit by early October.", "Yes"),
 ("Boutique apps submitted (OW, L.E.K., Kearney, etc.)", "Applications", D(11,1,2027), "", "Typically Oct to Dec 2027.", "Yes"),
 ("Offer decisions for summer 2028", "Decision", D(12,15,2027), "", "Compare offers and check exploding-offer deadlines.", "No"),
]
for i, (t, ph, d, firm, notes, sync) in enumerate(TL, 2):
    for j, v in enumerate([t, ph, d, None, None, firm, "Not started", notes, sync], 1):
        ws.cell(row=i, column=j, value=v)
ws.conditional_formatting.add(f"A2:J{N}", FormulaRule(formula=['$G2="Done"'], font=Font(color=GRAY, strike=True)))
ws.conditional_formatting.add(f"A2:A{N}", FormulaRule(formula=['LEFT($A2,8)="DEADLINE"'], font=Font(bold=True, color="C00000")))
ws[f"A{len(TL)+3}"] = "(est.) = estimated from recent cycles. Confirm the real dates on firm career pages and with your career center."
ws[f"A{len(TL)+3}"].font = ex_font

# ---------------- Networking ----------------
ws = wb.create_sheet("Networking")
cols = ["Date", "Name", "Firm", "Title / Office", "School Connection", "How We Met", "Takeaways", "Follow-up Date", "Thank-you Sent?", "Email / LinkedIn"]
header(ws, 1, cols, [13, 20, 22, 20, 16, 18, 40, 13, 12, 28])
dv_list(ws, "YesNo", "I")
fmt(ws, "A", "mm/dd/yy"); fmt(ws, "H", "mm/dd/yy")
ws.conditional_formatting.add(f"H2:H{N}", FormulaRule(formula=['AND($H2<>"",$H2<=TODAY())'], fill=PatternFill("solid", fgColor="FCE5CD")))

# ---------------- Lists ----------------
ws = wb.create_sheet("Lists")
for i, (k, vals) in enumerate(LISTS.items(), 1):
    ws.cell(row=1, column=i, value=k).font = Font(bold=True)
    for j, v in enumerate(vals, 2): ws.cell(row=j, column=i, value=v)
    ws.column_dimensions[L(i)].width = max(12, max(len(v) for v in vals) + 2)
ws["A20"] = "Edit these lists to change the dropdown options across the sheet."; ws["A20"].font = ex_font

# tab colors
for name, color in [("Dashboard", NAVY), ("Daily Schedule", "6AA84F"), ("Courses", "3D85C6"), ("Assignments & Exams", "3D85C6"),
                    ("Projects", "E69138"), ("Transactions", "38761D"), ("Budget", "38761D"), ("Recruiting Firms", "674EA7"),
                    ("Recruiting Timeline", "674EA7"), ("Networking", "674EA7"), ("Lists", "999999")]:
    wb[name].sheet_properties.tabColor = color

wb.save(sys.argv[1])
