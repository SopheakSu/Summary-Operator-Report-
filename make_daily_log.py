"""Creates Operator_Daily_Activity_Log.xlsx - form for operators to note important cases."""
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.utils import get_column_letter as L
from openpyxl.comments import Comment

OUT = "Operator_Daily_Activity_Log.xlsx"
N = 1000  # rows ready to fill
F = "Arial"
NAVY, INPUT, GREY = "1F3864", "FFF9E5", "F2F2F2"
thin = Side(style="thin", color="BFBFBF")
B = Border(left=thin, right=thin, top=thin, bottom=thin)
hdr_font = Font(name=F, bold=True, color="FFFFFF", size=10)
hdr_fill = PatternFill("solid", fgColor=NAVY)
in_fill = PatternFill("solid", fgColor=INPUT)
calc_fill = PatternFill("solid", fgColor=GREY)
base = Font(name=F, size=10)
wrap = Alignment(wrap_text=True, vertical="top")
center = Alignment(horizontal="center", vertical="center", wrap_text=True)

OPERATORS = ["Mr. Channrith", "Mr. Chantha", "Mr. Davin", "Mr. Kakada", "Mr. Kimhour", "Mr. Lideat",
             "Mr. Marady", "Mr. Puthea", "Mr. Ratik", "Mr. Rithy", "Mr. Sopheak", "Mr. Theary"]
LISTS = {
    "Operator": OPERATORS,
    "Shift": ["Morning (07-15)", "Afternoon (15-23)", "Night (23-07)"],
    "Case type": ["Problem solving with customer", "Important / urgent case", "Customer complaint",
                  "Customer request", "Real alarm (intruder/fire)", "Follow-up old case",
                  "Escalate to IT / Sale / Manager", "Help team / extra work", "Other"],
    "Signal": ["Intruder", "Fire", "Power Down", "Emergency", "Gas", "IP Line Break", "Patrol Customer",
               "Recover", "No signal (phone/request)", "Other"],
    "Contacted": ["Customer", "Customer + Security", "Response Team", "IT Team", "Sale Team",
                  "Manager", "Police / Fire dept", "Other"],
    "Yes/No": ["Yes", "No"],
    "Result": ["Solved", "Pending", "Escalated", "Cannot solve"],
    "Feedback": ["Satisfied", "Neutral", "Not satisfied", "No feedback"],
    "Priority": ["High", "Medium", "Low"],
}

wb = Workbook()

# ------------------------------------------------------------------ Lists
ls = wb.active
ls.title = "Lists"
for j, (name, vals) in enumerate(LISTS.items(), start=1):
    c = ls.cell(1, j, name)
    c.font, c.fill, c.alignment = hdr_font, hdr_fill, center
    for i, v in enumerate(vals, start=2):
        x = ls.cell(i, j, v)
        x.font = base
        if name == "Operator":
            x.fill = in_fill
    ls.column_dimensions[L(j)].width = 30
ls.cell(len(OPERATORS) + 4, 1, "Add new operator names in yellow cells (up to row 40).").font = Font(name=F, italic=True, color="595959")
for i in range(len(OPERATORS) + 2, 41):
    ls.cell(i, 1).fill = in_fill
ls.freeze_panes = "A2"


def rng(name, last=None):
    j = list(LISTS).index(name) + 1
    last = last or len(LISTS[name]) + 1
    return f"=Lists!${L(j)}$2:${L(j)}${last}"


# ------------------------------------------------------------------ Daily Log
lg = wb.create_sheet("Daily Log", 0)
cols = [
    ("No", 5, "calc"), ("Date", 11, "in"), ("Shift", 15, "in"), ("Operator", 15, "in"),
    ("Time start", 9, "in"), ("Customer ID", 10, "in"), ("Customer name", 24, "in"),
    ("Case type", 24, "in"), ("Signal type", 14, "in"), ("Priority", 9, "in"),
    ("Problem / what happened", 40, "in"), ("Action by operator (what you did)", 44, "in"),
    ("Contacted", 16, "in"), ("RT sent?", 8, "in"), ("Result", 11, "in"),
    ("Time finish", 9, "in"), ("Duration (min)", 10, "calc"), ("Customer feedback", 13, "in"),
    ("Follow-up needed?", 10, "in"), ("Note / lesson learned", 30, "in"),
    ("Supervisor check", 11, "sup"), ("Supervisor comment", 26, "sup"),
]
lg["A1"] = "OPERATOR DAILY ACTIVITY LOG - important cases & problem solving with customer"
lg["A1"].font = Font(name=F, bold=True, size=14, color=NAVY)
lg["A2"] = ("Write only cases that the daily report does not explain well: problems solved with customers, "
            "complaints, urgent / real alarms, escalations. Yellow = you fill  |  Grey = automatic  |  "
            "Green = supervisor only.  Row 5 is an EXAMPLE - delete it or type over it.")
lg["A2"].font = Font(name=F, italic=True, size=9, color="595959")
lg.merge_cells("A2:V2")
lg.row_dimensions[2].height = 28
lg["A2"].alignment = Alignment(wrap_text=True, vertical="center")
H = 4
sup_fill = PatternFill("solid", fgColor="E2EFDA")
for j, (name, w, kind) in enumerate(cols, start=1):
    c = lg.cell(H, j, name)
    c.font, c.fill, c.alignment, c.border = hdr_font, hdr_fill, center, B
    if kind == "sup":
        c.fill = PatternFill("solid", fgColor="375623")
    lg.column_dimensions[L(j)].width = w
lg.row_dimensions[H].height = 36

first, last = H + 1, H + N
for r in range(first, last + 1):
    for j, (name, w, kind) in enumerate(cols, start=1):
        c = lg.cell(r, j)
        c.font, c.border = base, B
        c.alignment = wrap if w >= 24 else Alignment(vertical="top", horizontal="center", wrap_text=True)
        c.fill = in_fill if kind == "in" else (calc_fill if kind == "calc" else sup_fill)
    lg.cell(r, 1).value = f'=IF(B{r}="","",ROW()-{H})'
    lg.cell(r, 2).number_format = "dd-mmm-yyyy"
    lg.cell(r, 5).number_format = "hh:mm"
    lg.cell(r, 16).number_format = "hh:mm"
    lg.cell(r, 17).value = f'=IF(OR(E{r}="",P{r}=""),"",ROUND(MOD(P{r}-E{r},1)*1440,0))'
    lg.cell(r, 17).number_format = "0"

# example row
ex = [None, dt.date(2026, 12, 4), "Night (23-07)", "Mr. Kakada", dt.time(1, 20), 1990, "Villa Mr. Chhay",
      "Problem solving with customer", "Intruder", "High",
      "Door sensor 2F alerted 3 times in 20 min. Customer worried and called back angry.",
      "Called customer, guided him to check CCTV on phone, nothing strange. Sent RT to check outside. "
      "Bypassed zone with customer approval and passed to IT to check magnet next day.",
      "Customer", "Yes", "Solved", dt.time(1, 55), None, "Satisfied", "Yes",
      "Explain bypass clearly; customer calmer when we stayed on the phone.", None, None]
for j, v in enumerate(ex, start=1):
    if v is not None:
        lg.cell(first, j).value = v
        lg.cell(first, j).font = Font(name=F, size=10, italic=True, color="7F7F7F")
lg.row_dimensions[first].height = 60

dvs = [("Shift", "C"), ("Operator", "D"), ("Case type", "H"), ("Signal", "I"), ("Priority", "J"),
       ("Contacted", "M"), ("Yes/No", "N"), ("Result", "O"), ("Feedback", "R"), ("Yes/No", "S")]
for name, col in dvs:
    dv = DataValidation(type="list", formula1=rng(name, 40 if name == "Operator" else None), allow_blank=True)
    dv.error, dv.errorTitle = "Please choose from the list", "Invalid value"
    lg.add_data_validation(dv)
    dv.add(f"{col}{first}:{col}{last}")
dvd = DataValidation(type="date", operator="between", formula1="DATE(2025,1,1)", formula2="DATE(2035,12,31)", allow_blank=True)
dvd.error = "Type a date like 04/12/2026"
lg.add_data_validation(dvd)
dvd.add(f"B{first}:B{last}")
dvt = DataValidation(type="time", operator="between", formula1="0", formula2="0.999988", allow_blank=True)
dvt.error = "Type time like 13:45"
lg.add_data_validation(dvt)
dvt.add(f"E{first}:E{last}")
dvt.add(f"P{first}:P{last}")
dvs2 = DataValidation(type="list", formula1='"OK,Need improve,Excellent"', allow_blank=True)
lg.add_data_validation(dvs2)
dvs2.add(f"U{first}:U{last}")

red = PatternFill("solid", fgColor="F8CBAD")
green = PatternFill("solid", fgColor="C6EFCE")
lg.conditional_formatting.add(f"O{first}:O{last}", CellIsRule(operator="equal", formula=['"Pending"'], fill=red))
lg.conditional_formatting.add(f"O{first}:O{last}", CellIsRule(operator="equal", formula=['"Solved"'], fill=green))
lg.conditional_formatting.add(f"J{first}:J{last}", CellIsRule(operator="equal", formula=['"High"'], font=Font(bold=True, color="C00000")))
lg.freeze_panes = lg.cell(first, 5)
lg.auto_filter.ref = f"A{H}:V{last}"
lg.cell(H, 17).comment = Comment("Automatic: Time finish - Time start (works across midnight).", "Form")
lg.cell(H, 12).comment = Comment("Write the steps YOU took: who you called, what you explained, why you sent / did not send RT.", "Form")
lg.print_title_rows = f"{H}:{H}"
lg.page_setup.orientation = "landscape"
lg.page_setup.fitToWidth = 1
lg.page_setup.fitToHeight = 0
lg.sheet_properties.pageSetUpPr.fitToPage = True

# ------------------------------------------------------------------ Shift Summary
sh = wb.create_sheet("Shift Summary", 1)
sh["A1"] = "SHIFT SUMMARY & HANDOVER - one row per operator per shift"
sh["A1"].font = Font(name=F, bold=True, size=14, color=NAVY)
sh["A2"] = "Fill at the end of every shift. Busy level: 1 = quiet, 5 = very busy."
sh["A2"].font = Font(name=F, italic=True, size=9, color="595959")
scol = [("Date", 12), ("Shift", 16), ("Operator", 15), ("Busy level (1-5)", 10),
        ("Phone calls to customers (approx.)", 12), ("Customers who called in (approx.)", 12),
        ("Important cases written in Daily Log", 12), ("Pending cases handed over", 38),
        ("System / device problem seen", 32), ("Request / idea to improve", 32), ("Received by (next shift)", 15)]
for j, (n, w) in enumerate(scol, start=1):
    c = sh.cell(4, j, n)
    c.font, c.fill, c.alignment, c.border = hdr_font, hdr_fill, center, B
    sh.column_dimensions[L(j)].width = w
sh.row_dimensions[4].height = 48
for r in range(5, 5 + 1100):
    for j in range(1, len(scol) + 1):
        c = sh.cell(r, j)
        c.font, c.border = base, B
        c.fill = calc_fill if j == 7 else in_fill
        c.alignment = wrap if scol[j - 1][1] >= 30 else Alignment(horizontal="center", vertical="top")
    sh.cell(r, 1).number_format = "dd-mmm-yyyy"
    sh.cell(r, 7).value = (f"=IF(OR(A{r}=\"\",C{r}=\"\"),\"\",COUNTIFS('Daily Log'!$B${first}:$B${last},A{r},"
                           f"'Daily Log'!$D${first}:$D${last},C{r},'Daily Log'!$C${first}:$C${last},B{r}))")
ex2 = [dt.date(2026, 12, 4), "Night (23-07)", "Mr. Kakada", 4, 18, 6, None,
       "Villa Mr. Chhay - IT to check magnet 2F today.", "Camera at Heng Home warehouse offline since 03:00.",
       "Need second phone line at night when many alerts at same time.", "Mr. Davin"]
for j, v in enumerate(ex2, start=1):
    if v is not None:
        sh.cell(5, j).value = v
        sh.cell(5, j).font = Font(name=F, size=10, italic=True, color="7F7F7F")
for name, col in [("Shift", "B"), ("Operator", "C"), ("Operator", "K")]:
    dv = DataValidation(type="list", formula1=rng(name, 40 if name == "Operator" else None), allow_blank=True)
    sh.add_data_validation(dv)
    dv.add(f"{col}5:{col}1104")
dvb = DataValidation(type="whole", operator="between", formula1="1", formula2="5", allow_blank=True)
dvb.error = "Busy level must be 1 to 5"
sh.add_data_validation(dvb)
dvb.add("D5:D1104")
sh.freeze_panes = "D5"
sh.auto_filter.ref = "A4:K1104"

# ------------------------------------------------------------------ Monthly Summary
ms = wb.create_sheet("Monthly Summary", 2)
ms["A1"] = "MONTHLY SUMMARY BY OPERATOR (automatic)"
ms["A1"].font = Font(name=F, bold=True, size=14, color=NAVY)
ms["A3"], ms["A4"] = "Month start:", "Month end:"
ms["B3"] = dt.date(2026, 12, 1)
ms["B4"] = "=EOMONTH(B3,0)"
for a in ("A3", "A4"):
    ms[a].font = Font(name=F, bold=True)
ms["B3"].fill = in_fill
ms["B3"].number_format = ms["B4"].number_format = "dd-mmm-yyyy"
ms["B3"].font = Font(name=F, color="0000FF", bold=True)
ms["B4"].font = Font(name=F)
ms["C3"] = "<- change the first day of the month you want to see"
ms["C3"].font = Font(name=F, italic=True, color="595959")
mcols = ["Operator", "Cases logged", "Problem solving with customer", "Important / urgent",
         "Complaints", "Escalated", "Solved", "Pending", "Solved %", "Avg duration (min)",
         "Customer satisfied", "High priority", "Shifts reported", "Avg busy level"]
R0 = 6
for j, n in enumerate(mcols, start=1):
    c = ms.cell(R0, j, n)
    c.font, c.fill, c.alignment, c.border = hdr_font, hdr_fill, center, B
    ms.column_dimensions[L(j)].width = 14 if j > 1 else 18
ms.row_dimensions[R0].height = 42
DL = "'Daily Log'!"
rngB, rngD = f"{DL}$B${first}:$B${last}", f"{DL}$D${first}:$D${last}"
def cnt(r, col=None, val=None):
    base_ = f"{rngB},\">=\"&$B$3,{rngB},\"<=\"&$B$4,{rngD},$A{r}"
    if col:
        base_ += f",{DL}${col}${first}:${col}${last},\"{val}\""
    return f"COUNTIFS({base_})"
nops = 30
for i in range(nops):
    r = R0 + 1 + i
    ms.cell(r, 1).value = f'=IF(Lists!A{i+2}="","",Lists!A{i+2})'
    f = {
        2: cnt(r), 3: cnt(r, "H", "Problem solving with customer"), 4: cnt(r, "H", "Important / urgent case"),
        5: cnt(r, "H", "Customer complaint"), 6: cnt(r, "O", "Escalated"), 7: cnt(r, "O", "Solved"),
        8: cnt(r, "O", "Pending"), 11: cnt(r, "R", "Satisfied"), 12: cnt(r, "J", "High"),
    }
    for j, fx in f.items():
        ms.cell(r, j).value = f'=IF($A{r}="","",{fx})'
    ms.cell(r, 9).value = f'=IF(OR($A{r}="",N(B{r})=0),"",G{r}/B{r})'
    ms.cell(r, 9).number_format = "0.0%"
    ms.cell(r, 10).value = (f'=IF($A{r}="","",IFERROR(AVERAGEIFS({DL}$Q${first}:$Q${last},{rngB},">="&$B$3,'
                            f'{rngB},"<="&$B$4,{rngD},$A{r}),""))')
    ms.cell(r, 10).number_format = "0.0"
    SA, SC, SD = "'Shift Summary'!$A$5:$A$1104", "'Shift Summary'!$C$5:$C$1104", "'Shift Summary'!$D$5:$D$1104"
    ms.cell(r, 13).value = f'=IF($A{r}="","",COUNTIFS({SA},">="&$B$3,{SA},"<="&$B$4,{SC},$A{r}))'
    ms.cell(r, 14).value = f'=IF($A{r}="","",IFERROR(AVERAGEIFS({SD},{SA},">="&$B$3,{SA},"<="&$B$4,{SC},$A{r}),""))'
    ms.cell(r, 14).number_format = "0.0"
    for j in range(1, len(mcols) + 1):
        ms.cell(r, j).font, ms.cell(r, j).border = base, B
        if j > 1:
            ms.cell(r, j).alignment = Alignment(horizontal="center")
tr = R0 + 1 + nops
ms.cell(tr, 1, "TOTAL").font = Font(name=F, bold=True)
for j in range(2, len(mcols) + 1):
    colL = L(j)
    if j in (9,):
        ms.cell(tr, j).value = f'=IF(N(B{tr})=0,"",G{tr}/B{tr})'
        ms.cell(tr, j).number_format = "0.0%"
    elif j in (10, 14):
        ms.cell(tr, j).value = f'=IFERROR(AVERAGE({colL}{R0+1}:{colL}{tr-1}),"")'
        ms.cell(tr, j).number_format = "0.0"
    else:
        ms.cell(tr, j).value = f"=SUM({colL}{R0+1}:{colL}{tr-1})"
    ms.cell(tr, j).font = Font(name=F, bold=True)
    ms.cell(tr, j).alignment = Alignment(horizontal="center")
for j in range(1, len(mcols) + 1):
    ms.cell(tr, j).fill = PatternFill("solid", fgColor="DDEBF7")
    ms.cell(tr, j).border = B
ms.freeze_panes = ms.cell(R0 + 1, 2)

# ------------------------------------------------------------------ Guide
gd = wb.create_sheet("Guide", 0)
gd.column_dimensions["A"].width = 4
gd.column_dimensions["B"].width = 110
lines = [
    ("HOW TO USE THIS FORM", "t"),
    ("", ""),
    ("Why: the daily report (OP_RT_IT Report) shows numbers, but not the details of difficult cases. "
     "This form lets each operator record important cases and how they solved problems with customers, "
     "so the evaluation is based on real work, not only numbers.", ""),
    ("", ""),
    ("1. Daily Log - write one row for each important case during your shift:", "b"),
    ("   - problem solved with a customer (angry customer, false alarms many times, bypass, guidance on the phone)", ""),
    ("   - customer complaint, real alarm, urgent case, case escalated to IT / Sale / Manager", ""),
    ("   - choose Shift, Operator, Case type, Contacted, Result... from the drop-down lists", ""),
    ("   - 'Action by operator' is the most important column: write the steps YOU took", ""),
    ("2. Shift Summary - one row at the end of every shift (busy level, calls, pending handover).", "b"),
    ("3. Monthly Summary - automatic. Change the month start date in cell B3 to see another month.", "b"),
    ("4. Lists - the supervisor can add new operator names in the yellow cells.", "b"),
    ("", ""),
    ("COLOURS", "b"),
    ("   Yellow cell = operator fills   |   Grey cell = automatic formula, do not type   |   Green = supervisor only", ""),
    ("", ""),
    ("RULES", "b"),
    ("   - Fill on the same day, before the end of your shift.", ""),
    ("   - Use the same Customer ID as in the daily report, so the cases can be matched.", ""),
    ("   - Write facts: time, who you called, what you said, what happened. No need for long text.", ""),
    ("   - Each operator can keep his own copy (e.g. Daily_Log_Kakada_2026-12.xlsx) or the team can use one shared file.", ""),
    ("   - The first row in Daily Log and Shift Summary is an example (grey italic). Type over it or delete it.", ""),
]
for i, (t, k) in enumerate(lines, start=1):
    c = gd.cell(i, 2, t)
    c.font = Font(name=F, size=16 if k == "t" else 11, bold=k in ("t", "b"), color=NAVY if k == "t" else "000000")
    c.alignment = Alignment(wrap_text=True, vertical="top")
gd.row_dimensions[3].height = 45
gd.sheet_view.showGridLines = False

wb.active = 1
wb.save(OUT)
print("saved", OUT)
