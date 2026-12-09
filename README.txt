OPERATOR EVALUATION SYSTEM - ESS Customer Care
=============================================

WHAT'S NEW (version 4)
- Grade tab: simple A-D grade per operator (like the Response team sheet):
  Signal alerts handled, Send during signal alert, Send <= 5 min VS > 5 min, Final grade.
- Settings > Grade ranges: change A/B/C limits, minimum sends, per-month scaling.
- Excel export: new "Grade" sheet (yellow/orange layout + breakdown ranges) and "Grade by month".
UPDATE ON GITHUB: replace app.py, engine.py, export_excel.py, README.txt.

VERSION 3
- Daily report, Weekly report, Monthly report tabs for any date range.
  Weeks restart each month: 1-7, 8-14, 15-21, 22-28, 29-end.
- Each report: all metrics list, or one metric as operators x periods grid.
- Excel export now has: Summary, Daily/Weekly/Monthly report, and Daily/Weekly/Monthly by metric.
UPDATE ON GITHUB: replace app.py, engine.py, export_excel.py, README.txt.

VERSION 2
- Settings... button: choose signal types, response teams, "customer called only",
  Send RT categories, delay limit, which numbers (metrics) to show, and score weights.
- Send RT split into 3: Signal alert / Patrol / Other reason. Sends with no despatch time
  and no arrival time count as Patrol (if signal = Patrol) or Other reason.
- Profiles: "Boss default" (Intruder, Fire, Emergency, IP Line Break | ESS_RT, GPA, RSJS, Solid |
  customer called only | Signal alert sends only | delayed send > 5 min). Save your own with
  "Save as profile...".

UPDATE ON GITHUB: replace app.py, engine.py, export_excel.py (and README.txt) in the repository.
The workflow builds a new exe automatically - download it from the Actions tab.

WHAT IT DOES
Reads the daily report (.xlsb / .xlsx), sheet "OP_RT_IT Report(2026)", and shows real numbers
for each operator: signal alerts, RT / GPA / Solid / CESS / RSJS sends, send during alert,
delayed send (your own minute limit + total/average delay), problem solving with customer,
cases passed to IT, and an overall score with weights you can change.
Filter by date-to-date and operator (or All). Results show as tables, charts, and Excel export.

MAKE THE .EXE (only once)
Option A - on any Windows PC:
  1. Install Python 3.12 from https://www.python.org  (tick "Add python.exe to PATH")
  2. Unzip this folder, double-click  build_exe.bat
  3. Wait 2-5 minutes. The program is  dist\OperatorEvaluation.exe
  4. Copy OperatorEvaluation.exe to any PC - Python is NOT needed on those PCs.
Option B - on GitHub (no Python on your PC):
  Upload this folder to a GitHub repository, open Actions > "Build Windows exe" > Run workflow,
  then download "OperatorEvaluation-exe" from the run page.

TEST WITHOUT BUILDING
  pip install -r requirements.txt
  python app.py

HOW TO USE
  1. Browse... choose the daily report file  -> Sheet is selected automatically -> Load data
     (a 12 MB file takes about 10-30 seconds)
  2. Choose From / To date (or This month, Last month ...), Operator, delay limit (minutes)
  3. Show result -> look at the tabs. "Swap rows / columns" turns any table around.
  4. Export to Excel -> full report with all tables + charts.
  5. "How it works" tab explains every number.

FILES
  app.py             the program window
  engine.py          reads the report and calculates every number
  export_excel.py    Excel export
  make_daily_log.py  creates the operator daily activity log form
  build_exe.bat      builds the .exe on Windows
