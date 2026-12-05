"""
engine.py - reads the ESS Customer Care daily report (sheet "OP_RT_IT Report(2026)")
and calculates evaluation numbers for each Operator.

Works with .xlsb, .xlsx, .xlsm files.
"""
import re
import datetime as dt
import numpy as np
import pandas as pd

DEFAULT_SHEET_HINT = "OP_RT_IT Report(2026)"

# Header text -> internal name. Columns are found by their header text so the
# program still works if somebody inserts a column in the report.
HEADER_MAP = {
    "no": "No",
    "date": "Date",
    "time signal alert": "AlertTime",
    "customer id": "CustomerID",
    "customer name": "CustomerName",
    "contact person": "ContactPerson",
    "channel id": "ChannelID",
    "sensor name": "SensorName",
    "signal alert": "Signal",
    "total alert": "TotalAlert",
    "detail problem": "DetailProblem",
    "source of requests": "Source",
    "requester name": "Operator",
    "respond_team": "RespondTeam",
    "respond_name": "RespondName",
    "number of sent": "NumSent",
    "1st send rt to site": "Send1",
    "2nd send rt to site": "Send2",
    "time to action at customer": "TimeAtCustomer",
    "time to action from alert": "TimeFromAlert",
    "reason >25min": "ReasonOver25",
    "detail action by ess rt/rsjs": "RTDetail",
    "special note": "SpecialNote",
    "pass to": "PassTo",
    "status": "ITStatus",
}

# Fallback column positions (0-based) found in the 2026 report.
FALLBACK_COLS = {
    "No": 0, "Date": 1, "AlertTime": 2, "CustomerID": 3, "CustomerName": 4,
    "ContactPerson": 5, "ChannelID": 7, "SensorName": 8, "Signal": 9,
    "TotalAlert": 10, "DetailProblem": 16, "Source": 17, "Operator": 18,
    "RespondTeam": 20, "RespondName": 21, "NumSent": 22, "DespatchTime": 23,
    "ArrivalTime": 24, "Despatch2": 25, "Arrival2": 26, "TimeAtCustomer": 29,
    "TimeFromAlert": 30, "ReasonOver25": 31, "RTDetail": 32, "SpecialNote": 33,
    "PassTo": 34, "ITStatus": 40,
}

SIGNAL_TYPES = ["Intruder", "Fire", "Power Down", "Emergency", "Gas",
                "IP Line Break", "Recover", "Operation Check", "Other"]
TEAMS = ["ESS_RT", "GPA (Siem Reap)", "Solid (SHV)", "CESS", "RSJS", "Other team"]

# Detail Problem -> how the operator handled / closed the case
OUTCOME_RULES = [
    ("Customer verified (mistake / disarm late / opened door / armed)",
     r"customer\s*(mistake|disarm|open|arm|release|make)|disarm late|mistake|staff|worker|cleaner|open the door"),
    ("Checked by CCTV", r"cctv|camera"),
    ("Security / guard checked", r"security|guard"),
    ("Power / electric issue", r"electric|power|battery|ac fail"),
    ("Customer not answer phone -> send RT", r"not pick|no answer|not answer|can.?t call|cannot call|no one answer|phone off"),
    ("Nobody on site -> send RT", r"no one stay|nobody|have no one"),
    ("Device / false alarm (detect something, nothing happen)", r"detect|nothing happen|after arm|insect|animal|rat|technician|device"),
    ("Patrol", r"patrol"),
    ("Internet / IP problem", r"internet|ip |line break|network"),
]


# --------------------------------------------------------------------------- reading
def list_sheets(path):
    if str(path).lower().endswith(".xlsb"):
        from pyxlsb import open_workbook
        with open_workbook(path) as wb:
            return list(wb.sheets)
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True)
    names = wb.sheetnames
    wb.close()
    return names


def guess_sheet(sheets):
    for s in sheets:
        if s.strip().lower() == DEFAULT_SHEET_HINT.lower():
            return s
    cands = [s for s in sheets if "op_rt" in s.lower() and "20" in s]
    return cands[0] if cands else sheets[0]


def _read_rows(path, sheet, max_cols=45, progress=None):
    """Return list of row lists. Stops after a long run of empty date cells."""
    rows = []
    if str(path).lower().endswith(".xlsb"):
        from pyxlsb import open_workbook
        with open_workbook(path) as wb:
            with wb.get_sheet(sheet) as sh:
                empty_run, started = 0, False
                for i, r in enumerate(sh.rows(sparse=False)):
                    vals = [c.v for c in r[:max_cols]]
                    vals += [None] * (max_cols - len(vals))
                    rows.append(vals)
                    if progress and i % 5000 == 0:
                        progress(i)
                    if i > 40:
                        has = vals[1] not in (None, "", " ") or vals[4] not in (None, "", " ")
                        if has:
                            started, empty_run = True, 0
                        else:
                            empty_run += 1
                        if started and empty_run > 3000:
                            break
    else:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb[sheet]
        empty_run, started = 0, False
        for i, r in enumerate(ws.iter_rows(max_col=max_cols, values_only=True)):
            vals = list(r) + [None] * (max_cols - len(r))
            rows.append(vals)
            if progress and i % 5000 == 0:
                progress(i)
            if i > 40:
                has = vals[1] not in (None, "", " ") or vals[4] not in (None, "", " ")
                if has:
                    started, empty_run = True, 0
                else:
                    empty_run += 1
                if started and empty_run > 3000:
                    break
        wb.close()
    return rows


def _norm(s):
    return re.sub(r"\s+", " ", str(s).replace("\n", " ")).strip().lower()


def _find_columns(rows):
    """Locate header row (contains 'Requester Name') and map columns."""
    cols = dict(FALLBACK_COLS)
    header_row = None
    for i, r in enumerate(rows[:60]):
        if any(_norm(v) == "requester name" for v in r if v is not None):
            header_row = i
            break
    if header_row is None:
        return cols, 25
    found = {}
    for i in range(max(0, header_row - 2), header_row + 1):
        for j, v in enumerate(rows[i]):
            if v is None:
                continue
            key = _norm(v)
            if key in HEADER_MAP:
                # 'Date' and 'Status' also appear in IT area - keep the left-most one
                name = HEADER_MAP[key]
                if name not in found or j < found[name]:
                    found[name] = j
    cols.update(found)
    # despatch/arrival sit under the "1st send RT" header
    if "Send1" in found:
        cols["DespatchTime"] = found["Send1"]
        cols["ArrivalTime"] = found["Send1"] + 1
    if "Send2" in found:
        cols["Despatch2"] = found["Send2"]
        cols["Arrival2"] = found["Send2"] + 1
    # first data row: first row after header whose Date column is a number
    start = header_row + 1
    for k in range(header_row + 1, min(len(rows), header_row + 15)):
        v = rows[k][cols["Date"]]
        if isinstance(v, (int, float)) and v > 30000:
            start = k
            break
    return cols, start


# --------------------------------------------------------------------------- cleaning
_time_re = re.compile(r"(\d{1,2})\s*[:;.\"]+\s*\"?(\d{1,3})\s*(?::\s*\w*)?\s*([ap]\.?\s*m?)?", re.I)


def parse_time(v):
    """Excel time -> minutes after midnight (float). Returns NaN if unusable."""
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return np.nan
    if isinstance(v, (dt.datetime, dt.time)):
        return v.hour * 60 + v.minute + v.second / 60
    if isinstance(v, (int, float)):
        if v == 0:
            return np.nan            # empty / not typed
        if 0 < v < 1:
            return round(v * 1440, 2)
        if 1 <= v < 2 and float(v) != int(v):   # sometimes date+time
            return round((v % 1) * 1440, 2)
        return np.nan                # numbers like 1430 = typing mistake
    s = str(v).strip()
    m = _time_re.search(s)
    if not m:
        return np.nan
    h, mi = int(m.group(1)), int(m.group(2)[:2])
    ap = (m.group(3) or "").lower()
    if ap.startswith("p") and h < 12:
        h += 12
    if ap.startswith("a") and h == 12:
        h = 0
    if h > 23 or mi > 59:
        return np.nan
    return h * 60 + mi


def norm_operator(v):
    if v is None or str(v).strip() in ("", "nan"):
        return "(blank)"
    s = re.sub(r"\s+", " ", str(v)).strip()
    s = re.sub(r"^mr\.?\s*", "Mr. ", s, flags=re.I)
    s = re.sub(r"^ms\.?\s*", "Ms. ", s, flags=re.I)
    parts = s.split(" ", 1)
    if len(parts) == 2:
        s = parts[0] + " " + parts[1].title()
    return s


def norm_signal(v):
    s = _norm(v) if v is not None else ""
    if not s or s == "nan":
        return "(blank)"
    if "patrol" in s:
        return "Patrol Customer"
    if "intrud" in s:
        return "Intruder"
    if "fire" in s or "smoke" in s and "recover" not in s:
        return "Fire"
    if "recover" in s:
        return "Recover"
    if "power" in s:
        return "Power Down"
    if "emerg" in s:
        return "Emergency"
    if s == "gas":
        return "Gas"
    if "ip" in s and ("line" in s or "network" in s):
        return "IP Line Break"
    if "operation check" in s:
        return "Operation Check"
    return "Other"


def norm_team(v):
    s = _norm(v) if v is not None else ""
    if not s or s == "nan":
        return None
    if "gpa" in s:
        return "GPA (Siem Reap)"
    if "solid" in s:
        return "Solid (SHV)"
    if "rsjs" in s:
        return "RSJS"
    if s == "cess":
        return "CESS"
    if "ess" in s and "rt" in s:
        return "ESS_RT"
    return "Other team"


def outcome_of(detail):
    s = _norm(detail) if detail is not None else ""
    if not s or s == "nan":
        return "(no detail)"
    for name, pat in OUTCOME_RULES:
        if re.search(pat, s):
            return name
    return "Other detail"


def _filled(v):
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return False
    return str(v).strip().lower() not in ("", "nan", "0", "-")


def _num(v):
    try:
        if v is None or (isinstance(v, str) and not v.strip()):
            return np.nan
        return float(v)
    except Exception:
        return np.nan


def load_report(path, sheet=None, progress=None):
    """Read file and return a clean DataFrame, one row per record."""
    if sheet is None:
        sheet = guess_sheet(list_sheets(path))
    rows = _read_rows(path, sheet, progress=progress)
    cols, start = _find_columns(rows)
    data = rows[start:]
    get = lambda name: [r[cols[name]] if cols.get(name) is not None and cols[name] < len(r) else None for r in data]

    df = pd.DataFrame({k: get(k) for k in cols})
    datev = pd.to_numeric(df["Date"], errors="coerce")
    df = df[datev.between(36526, 73051)].copy()          # 2000-2099
    df["Date"] = pd.to_datetime(pd.to_numeric(df["Date"]), unit="D", origin="1899-12-30").dt.normalize()

    df["Operator"] = df["Operator"].map(norm_operator)
    df["SignalType"] = df["Signal"].map(norm_signal)
    df["Team"] = df["RespondTeam"].map(norm_team)
    df["Outcome"] = df["DetailProblem"].map(outcome_of)
    df["TotalAlert"] = df["TotalAlert"].map(_num).fillna(0)
    df.loc[df["TotalAlert"] > 500, "TotalAlert"] = 1          # typing mistakes
    ns = df["NumSent"].map(_num)
    df["Sent"] = df["Team"].notna()
    df["NumSent"] = np.where(df["Sent"], ns.fillna(1).clip(1, 5), 0)
    df["IsPatrol"] = df["SignalType"].eq("Patrol Customer")
    df["IsSignal"] = ~df["IsPatrol"] & df["SignalType"].ne("(blank)")
    df["SentDuringAlert"] = df["Sent"] & ~df["IsPatrol"]
    df["SentPatrol"] = df["Sent"] & df["IsPatrol"]

    df["AlertMin"] = df["AlertTime"].map(parse_time)
    df["DespatchMin"] = df["DespatchTime"].map(parse_time)
    df["ArrivalMin"] = df["ArrivalTime"].map(parse_time)
    df["Hour"] = (df["AlertMin"] // 60)
    df["TimeInvalid"] = df["AlertTime"].notna() & df["AlertTime"].map(lambda v: v not in (0, " ", "")) & df["AlertMin"].isna()

    # Delay to send RT = despatch time - signal alert time (minutes)
    delay = df["DespatchMin"] - df["AlertMin"]
    delay = np.where(delay < -720, delay + 1440, delay)       # crosses midnight
    delay = pd.Series(delay, index=df.index)
    delay = delay.where(delay >= -15)                          # impossible -> unknown
    delay = delay.clip(lower=0)
    delay = delay.where(delay <= 240)                         # > 4 hours = typing mistake
    df["SendDelay"] = np.where(df["SentDuringAlert"], delay, np.nan)

    tfa = df["TimeFromAlert"].map(_num)
    tfa = tfa.where((tfa >= 0) & (tfa <= 1440))
    df["TimeFromAlert"] = np.where(df["SentDuringAlert"], tfa, np.nan)
    df["Over25"] = df["TimeFromAlert"] > 25
    df["ReasonFilled"] = df["ReasonOver25"].map(_filled)
    df["DetailFilled"] = df["DetailProblem"].map(_filled)
    df["NoteFilled"] = df["SpecialNote"].map(_filled)
    df["PassedIT"] = df["PassTo"].map(lambda v: v is not None and "it" in str(v).lower())
    df["ITDone"] = df["PassedIT"] & df["ITStatus"].map(lambda v: str(v).strip().lower() == "done")
    df["SecondSend"] = df["NumSent"] >= 2
    df["Month"] = df["Date"].dt.to_period("M").astype(str)
    keep = ["Date", "Month", "AlertTime", "Hour", "Operator", "CustomerID", "CustomerName", "SensorName",
            "Signal", "SignalType", "TotalAlert", "DetailProblem", "Outcome", "RespondTeam", "Team",
            "RespondName", "NumSent", "Sent", "SentDuringAlert", "SentPatrol", "IsSignal", "IsPatrol",
            "AlertMin", "DespatchMin", "ArrivalMin", "SendDelay", "TimeFromAlert", "Over25",
            "ReasonOver25", "ReasonFilled", "DetailFilled", "NoteFilled", "SpecialNote", "PassedIT", "ITDone",
            "SecondSend", "TimeInvalid"]
    return df[keep].reset_index(drop=True), sheet


# --------------------------------------------------------------------------- metrics
DEFAULT_WEIGHTS = {"Workload": 40, "Send speed": 30, "Problem solving": 20, "Report quality": 10}


def filter_df(df, date_from=None, date_to=None, operator="All"):
    m = pd.Series(True, index=df.index)
    if date_from is not None:
        m &= df["Date"] >= pd.Timestamp(date_from)
    if date_to is not None:
        m &= df["Date"] <= pd.Timestamp(date_to)
    if operator and operator != "All":
        m &= df["Operator"] == operator
    return df[m]


def summary(df, delay_threshold=5, weights=None, all_df=None):
    """One row per operator with all evaluation numbers."""
    weights = weights or DEFAULT_WEIGHTS
    if df.empty:
        return pd.DataFrame()
    g = df.groupby("Operator")
    out = pd.DataFrame(index=sorted(df["Operator"].unique()))
    out["Working days"] = g["Date"].nunique()
    out["Total records"] = g.size()
    out["Signal alerts handled"] = g["IsSignal"].sum()
    out["Total alert count"] = g.apply(lambda x: x.loc[x["IsSignal"], "TotalAlert"].sum(), include_groups=False)
    out["Patrol records"] = g["IsPatrol"].sum()
    out["Total RT sends"] = g["NumSent"].sum()
    out["Send during signal alert"] = g["SentDuringAlert"].sum()
    out["Send for patrol"] = g["SentPatrol"].sum()
    out["2nd send (same case)"] = g["SecondSend"].sum()
    out["Send rate on alerts %"] = (out["Send during signal alert"] / out["Signal alerts handled"].replace(0, np.nan) * 100).round(1)

    d = df[df["SentDuringAlert"]]
    gd = d.groupby("Operator")
    out["Sends with despatch time"] = gd["SendDelay"].count()
    out["Total delay (min)"] = gd["SendDelay"].sum().round(0)
    out["Average delay (min)"] = gd["SendDelay"].mean().round(2)
    out["Max delay (min)"] = gd["SendDelay"].max()
    out[f"Delayed sends (> {delay_threshold} min)"] = gd["SendDelay"].apply(lambda s: (s > delay_threshold).sum())
    out["Delayed send %"] = (out[f"Delayed sends (> {delay_threshold} min)"] / out["Sends with despatch time"].replace(0, np.nan) * 100).round(1)
    out["On-time send %"] = (100 - out["Delayed send %"]).round(1)
    out["Avg time alert->arrive (min)"] = gd["TimeFromAlert"].mean().round(1)
    out["Arrive > 25 min"] = gd["Over25"].sum()
    out["> 25 min with reason"] = gd.apply(lambda x: (x["Over25"] & x["ReasonFilled"]).sum(), include_groups=False)

    s = df[df["IsSignal"]]
    gs = s.groupby("Operator")
    out["Solved without RT"] = gs["Sent"].apply(lambda x: (~x).sum())
    out["Customer verified"] = gs["Outcome"].apply(lambda x: x.str.startswith("Customer verified").sum())
    out["Checked by CCTV"] = gs["Outcome"].apply(lambda x: (x == "Checked by CCTV").sum())
    out["Passed to IT team"] = g["PassedIT"].sum()
    out["IT case done"] = g["ITDone"].sum()
    out["Special notes written"] = g["NoteFilled"].sum()
    out["Detail filled %"] = (gs["DetailFilled"].mean() * 100).round(1)   # signal alerts only
    out["Wrong time entries"] = g["TimeInvalid"].sum()
    out = out.fillna(0)

    # ------------- score (0-100) -------------
    def scale(col):
        mx = out[col].max()
        return out[col] / mx * 100 if mx else out[col] * 0
    work = scale("Signal alerts handled") * 0.6 + scale("Send during signal alert") * 0.4
    speed = out["On-time send %"].where(out["Sends with despatch time"] > 0, 0)
    solved = (out["Customer verified"] + out["Checked by CCTV"] + out["> 25 min with reason"] + out["IT case done"])
    solve = (solved / out["Signal alerts handled"].replace(0, np.nan) * 100).fillna(0).clip(0, 100)
    solve = solve / solve.max() * 100 if solve.max() else solve
    quality = (out["Detail filled %"] - (out["Wrong time entries"] / out["Total records"].replace(0, np.nan) * 100).fillna(0)).clip(0, 100)
    tw = sum(weights.values()) or 1
    out["Score: Workload"] = work.round(1)
    out["Score: Send speed"] = speed.round(1)
    out["Score: Problem solving"] = solve.round(1)
    out["Score: Report quality"] = quality.round(1)
    out["OVERALL SCORE"] = ((work * weights["Workload"] + speed * weights["Send speed"] +
                             solve * weights["Problem solving"] + quality * weights["Report quality"]) / tw).round(1)
    out["Rank"] = out["OVERALL SCORE"].rank(ascending=False, method="min").astype(int)
    out.index.name = "Operator"
    return out


def total_row(summ):
    """Sum/average row for the whole team."""
    if summ.empty:
        return summ
    t = summ.sum(numeric_only=True)
    for c in summ.columns:
        if "%" in c or "Average" in c or "Avg" in c or c.startswith("Score") or c == "OVERALL SCORE":
            t[c] = round(summ[c].mean(), 1)
        if c.startswith("Max"):
            t[c] = summ[c].max()
    t["Rank"] = 0
    return pd.DataFrame([t], index=["TOTAL / AVERAGE"])


def pivot(df, by, mask_col=None, value="count"):
    d = df if mask_col is None else df[df[mask_col]]
    if d.empty:
        return pd.DataFrame()
    if value == "count":
        p = pd.crosstab(d["Operator"], d[by])
    else:
        p = d.pivot_table(index="Operator", columns=by, values=value, aggfunc="sum", fill_value=0)
    p["TOTAL"] = p.sum(axis=1)
    p.loc["TOTAL"] = p.sum()
    return p


def signal_table(df):
    p = pivot(df, "SignalType")
    order = [c for c in ["Patrol Customer"] + SIGNAL_TYPES + ["(blank)", "TOTAL"] if c in p.columns]
    return p[order]


def team_table(df, during_alert_only=False):
    d = df[df["SentDuringAlert"]] if during_alert_only else df[df["Sent"]]
    if d.empty:
        return pd.DataFrame()
    p = d.pivot_table(index="Operator", columns="Team", values="NumSent", aggfunc="sum", fill_value=0)
    p = p[[c for c in TEAMS if c in p.columns]]
    p["TOTAL"] = p.sum(axis=1)
    p.loc["TOTAL"] = p.sum()
    return p


def delay_bucket_table(df, threshold=5):
    d = df[df["SentDuringAlert"] & df["SendDelay"].notna()].copy()
    if d.empty:
        return pd.DataFrame()
    bins = [-0.1, 0, 2, threshold, 10, 15, 25, 60, 10000]
    labels = ["0 min", "1-2 min", f"3-{threshold} min", f"{threshold+1}-10 min", "11-15 min", "16-25 min", "26-60 min", "> 60 min"]
    if threshold <= 2 or threshold >= 10:
        bins = [-0.1, 0, threshold, 10000]
        labels = ["0 min", f"1-{threshold} min", f"> {threshold} min"]
    d["Bucket"] = pd.cut(d["SendDelay"], bins=bins, labels=labels)
    p = pd.crosstab(d["Operator"], d["Bucket"])
    p["TOTAL"] = p.sum(axis=1)
    p.loc["TOTAL"] = p.sum()
    return p


def outcome_table(df):
    return pivot(df, "Outcome", mask_col="IsSignal")


def monthly_table(df, metric="IsSignal"):
    d = df[df[metric]] if df[metric].dtype == bool else df
    if d.empty:
        return pd.DataFrame()
    p = pd.crosstab(d["Operator"], d["Month"])
    p["TOTAL"] = p.sum(axis=1)
    p.loc["TOTAL"] = p.sum()
    return p


def hourly_table(df):
    d = df[df["IsSignal"] & df["Hour"].notna()]
    if d.empty:
        return pd.DataFrame()
    p = pd.crosstab(d["Operator"], d["Hour"].astype(int))
    p.columns = [f"{h:02d}h" for h in p.columns]
    p["TOTAL"] = p.sum(axis=1)
    p.loc["TOTAL"] = p.sum()
    return p


def daily_table(df):
    if df.empty:
        return pd.DataFrame()
    g = df.groupby(["Date", "Operator"])
    out = pd.DataFrame({
        "Signal alerts": g["IsSignal"].sum(),
        "Patrol": g["IsPatrol"].sum(),
        "Send during alert": g["SentDuringAlert"].sum(),
        "RT sends total": g["NumSent"].sum(),
        "Avg delay (min)": g["SendDelay"].mean().round(1),
        "Arrive > 25 min": g["Over25"].sum(),
        "Passed to IT": g["PassedIT"].sum(),
    }).reset_index()
    out["Date"] = out["Date"].dt.strftime("%Y-%m-%d")
    return out


def delayed_list(df, threshold=5):
    d = df[df["SentDuringAlert"] & (df["SendDelay"] > threshold)].copy()
    d["Alert time"] = d["AlertMin"].map(_fmt_min)
    d["Despatch time"] = d["DespatchMin"].map(_fmt_min)
    d["Date"] = d["Date"].dt.strftime("%Y-%m-%d")
    return d[["Date", "Operator", "CustomerID", "CustomerName", "SignalType", "Alert time", "Despatch time",
              "SendDelay", "Team", "RespondName", "TimeFromAlert", "ReasonOver25", "DetailProblem"]] \
        .rename(columns={"SendDelay": "Delay (min)", "TimeFromAlert": "Alert->arrive (min)", "SignalType": "Signal"}) \
        .sort_values("Delay (min)", ascending=False)


def records(df):
    d = df.copy()
    d["Date"] = d["Date"].dt.strftime("%Y-%m-%d")
    d["Alert time"] = d["AlertMin"].map(_fmt_min)
    d["Despatch time"] = d["DespatchMin"].map(_fmt_min)
    return d[["Date", "Alert time", "Operator", "CustomerID", "CustomerName", "SignalType", "TotalAlert",
              "DetailProblem", "Outcome", "Team", "RespondName", "NumSent", "Despatch time", "SendDelay",
              "TimeFromAlert", "ReasonOver25", "SpecialNote"]]


def _fmt_min(m):
    if m is None or (isinstance(m, float) and np.isnan(m)):
        return ""
    m = int(round(m)) % 1440
    return f"{m // 60:02d}:{m % 60:02d}"


SCORE_HELP = """HOW THE SCORE IS CALCULATED (0-100 for each part)

Workload        = 60% x (signal alerts handled / highest operator) + 40% x (send during alert / highest operator)
Send speed      = On-time send %  (sends where Despatch time - Alert time <= delay limit)
Problem solving = (customer verified + checked by CCTV + >25 min cases with reason + IT cases done)
                  / signal alerts handled, then compared to the best operator (=100)
Report quality  = Detail Problem filled %  minus  wrong time entries %

OVERALL SCORE   = weighted average of the 4 parts (weights can be changed)

NOTE: Workload uses raw totals, so an operator who worked fewer days or a quieter shift
gets a lower workload score. Look at 'Working days' when you compare."""
