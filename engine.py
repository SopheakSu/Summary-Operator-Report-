"""
engine.py - reads the ESS Customer Care daily report (sheet "OP_RT_IT Report(2026)")
and calculates evaluation numbers for each Operator.

Works with .xlsb, .xlsx, .xlsm files.
"""
import re
import json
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


CALL_PATTERN = (r"customer|\bhe\b|\bshe\b|owner|staff|security|guard|pick|answer|call|phone|no one|nobody|"
                r"disarm|mistake|open the door|arm system|release|cctv|camera|worker|cleaner|contact")


def load_report(path, sheet=None, progress=None):
    """Read file and return a clean DataFrame, one row per record (no settings applied yet)."""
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

    df["AlertMin"] = df["AlertTime"].map(parse_time)
    df["DespatchMin"] = df["DespatchTime"].map(parse_time)
    df["ArrivalMin"] = df["ArrivalTime"].map(parse_time)
    df["HasSendTime"] = df["DespatchMin"].notna() | df["ArrivalMin"].notna()
    df["Hour"] = (df["AlertMin"] // 60)
    df["TimeInvalid"] = df["AlertTime"].notna() & df["AlertTime"].map(lambda v: v not in (0, " ", "")) & df["AlertMin"].isna()

    # Delay to send RT = despatch time - signal alert time (minutes)
    delay = df["DespatchMin"] - df["AlertMin"]
    delay = np.where(delay < -720, delay + 1440, delay)       # crosses midnight
    delay = pd.Series(delay, index=df.index)
    delay = delay.where(delay >= -15)                          # impossible -> unknown
    delay = delay.clip(lower=0)
    delay = delay.where(delay <= 240)                         # > 4 hours = typing mistake
    df["RawDelay"] = np.where(df["Sent"], delay, np.nan)

    tfa = df["TimeFromAlert"].map(_num)
    df["RawTFA"] = np.where(df["Sent"], tfa.where((tfa >= 0) & (tfa <= 1440)), np.nan)
    df["ReasonFilled"] = df["ReasonOver25"].map(_filled)
    df["DetailFilled"] = df["DetailProblem"].map(_filled)
    df["NoteFilled"] = df["SpecialNote"].map(_filled)
    df["ContactFilled"] = df["ContactPerson"].map(_filled)
    det = df["DetailProblem"].map(lambda v: str(v).lower() if _filled(v) else "")
    df["Called"] = df["ContactFilled"] | det.str.contains(CALL_PATTERN, regex=True)
    df["PassedIT"] = df["PassTo"].map(lambda v: v is not None and "it" in str(v).lower())
    df["ITDone"] = df["PassedIT"] & df["ITStatus"].map(lambda v: str(v).strip().lower() == "done")
    df["Month"] = df["Date"].dt.to_period("M").astype(str)
    keep = ["Date", "Month", "AlertTime", "Hour", "Operator", "CustomerID", "CustomerName", "ContactPerson",
            "SensorName", "Signal", "SignalType", "TotalAlert", "DetailProblem", "Outcome", "RespondTeam", "Team",
            "RespondName", "NumSent", "Sent", "IsPatrol", "AlertMin", "DespatchMin", "ArrivalMin", "HasSendTime",
            "RawDelay", "RawTFA", "ReasonOver25", "ReasonFilled", "DetailFilled", "NoteFilled", "SpecialNote",
            "ContactFilled", "Called", "PassedIT", "ITDone", "TimeInvalid"]
    return df[keep].reset_index(drop=True), sheet


# --------------------------------------------------------------------------- settings
ALERT_TYPES = ["Intruder", "Fire", "Emergency", "IP Line Break", "Power Down", "Gas"]   # real alarm signals
ALL_SIGNALS = ALERT_TYPES + ["Recover", "Operation Check", "Other", "(blank)"]
SEND_CATS = ["Signal alert", "Patrol", "Other reason"]
REAL_TEAMS = ["ESS_RT", "GPA (Siem Reap)", "RSJS", "Solid (SHV)", "CESS", "Other team"]

# Metric name -> group. Order = column order in the Summary.
METRICS = [
    ("Working days", "Workload"),
    ("Alerts handled", "Workload"),
    ("Alerts received (selected signals)", "Workload"),
    ("Customer called %", "Workload"),
    ("Total alert count", "Workload"),
    ("RT sends counted", "Send RT"),
    ("Send with signal alert", "Send RT"),
    ("Send with patrol", "Send RT"),
    ("Send other reason", "Send RT"),
    ("Send rate on alerts %", "Send RT"),
    ("2nd send (same case)", "Send RT"),
    ("Signal-alert send by team (columns)", "Send RT"),
    ("Sends with despatch time", "Delayed send"),
    ("Total delay (min)", "Delayed send"),
    ("Average delay (min)", "Delayed send"),
    ("Max delay (min)", "Delayed send"),
    ("Delayed sends", "Delayed send"),
    ("Delayed send %", "Delayed send"),
    ("On-time send %", "Delayed send"),
    ("Avg time alert->arrive (min)", "Delayed send"),
    ("Arrive > 25 min", "Delayed send"),
    ("> 25 min with reason", "Delayed send"),
    ("Solved without RT", "Problem solving"),
    ("Customer verified", "Problem solving"),
    ("Checked by CCTV", "Problem solving"),
    ("Passed to IT team", "Problem solving"),
    ("IT case done", "Problem solving"),
    ("Special notes written", "Problem solving"),
    ("Detail filled %", "Report quality"),
    ("Wrong time entries", "Report quality"),
    ("Score parts (columns)", "Score"),
    ("OVERALL SCORE", "Score"),
    ("Rank", "Score"),
]
SCORE_PARTS = ["Workload", "Send speed", "Customer call", "Problem solving", "Report quality"]

BOSS_DEFAULT = {
    "signals": ["Intruder", "Fire", "Emergency", "IP Line Break"],
    "teams": ["ESS_RT", "GPA (Siem Reap)", "RSJS", "Solid (SHV)"],
    "require_call": True,
    "send_cats": ["Signal alert"],
    "notime_rule": "patrol_or_other",      # or "by_signal"
    "threshold": 5,
    "metrics": ["Working days", "Alerts handled", "Alerts received (selected signals)", "Customer called %",
                "RT sends counted", "Send with signal alert", "Send rate on alerts %",
                "Signal-alert send by team (columns)", "Sends with despatch time", "Total delay (min)",
                "Average delay (min)", "Max delay (min)", "Delayed sends", "Delayed send %",
                "OVERALL SCORE", "Rank"],
    "weights": {"Workload": 40, "Send speed": 40, "Customer call": 20, "Problem solving": 0, "Report quality": 0},
}


def default_settings():
    import copy
    return copy.deepcopy(BOSS_DEFAULT)


def fix_settings(s):
    """Fill missing keys (old saved settings) with boss default."""
    d = default_settings()
    if not isinstance(s, dict):
        return d
    for k, v in d.items():
        if k not in s:
            s[k] = v
    for k, v in d["weights"].items():
        s["weights"].setdefault(k, v)
    for k, v in d.get("grading", {}).items():
        s["grading"].setdefault(k, v)
    return s


def send_category(df, notime_rule="patrol_or_other"):
    """Every RT send gets ONE category: Signal alert / Patrol / Other reason.
    - Signal = Patrol Customer                                  -> Patrol
    - Real alarm signal (Intruder, Fire, ...) WITH despatch or arrival time -> Signal alert
    - Real alarm signal WITHOUT despatch and arrival time:
          rule 'patrol_or_other' -> Other reason   (no time = not a real alert response)
          rule 'by_signal'       -> Signal alert   (follow signal type)
    - Anything else (Recover, Operation check, Other, blank)    -> Other reason
    """
    cat = pd.Series(None, index=df.index, dtype=object)
    alert = df["SignalType"].isin(ALERT_TYPES)
    with_time = df["HasSendTime"] if notime_rule == "patrol_or_other" else True
    cat[df["Sent"]] = "Other reason"
    cat[df["Sent"] & alert & with_time] = "Signal alert"
    cat[df["Sent"] & df["IsPatrol"]] = "Patrol"
    return cat


def apply_settings(df, s):
    """Add the columns that depend on settings. Returns a copy."""
    d = df.copy()
    d["SendCat"] = send_category(d, s["notime_rule"])
    sig_ok = d["SignalType"].isin(s["signals"])
    call_ok = d["Called"] if s["require_call"] else True
    d["InScopeAlert"] = sig_ok & call_ok & ~d["IsPatrol"]
    team_ok = d["Team"].isin(s["teams"])
    cat_ok = d["SendCat"].isin(s["send_cats"])
    # signal-alert sends must belong to an in-scope alert (selected signal + called)
    sa_ok = (d["SendCat"] != "Signal alert") | d["InScopeAlert"]
    d["Counted"] = d["Sent"] & team_ok & cat_ok & sa_ok
    d["CountedSA"] = d["Counted"] & (d["SendCat"] == "Signal alert")
    d["Sends"] = np.where(d["Counted"], d["NumSent"], 0)
    d["SendDelay"] = np.where(d["CountedSA"], d["RawDelay"], np.nan)
    d["TimeFromAlert"] = np.where(d["CountedSA"], d["RawTFA"], np.nan)
    d["Over25"] = d["TimeFromAlert"] > 25
    d["SecondSend"] = d["Counted"] & (d["NumSent"] >= 2)
    d["InScope"] = d["InScopeAlert"] | d["Counted"]
    return d


def filter_df(df, date_from=None, date_to=None, operator="All"):
    m = pd.Series(True, index=df.index)
    if date_from is not None:
        m &= df["Date"] >= pd.Timestamp(date_from)
    if date_to is not None:
        m &= df["Date"] <= pd.Timestamp(date_to)
    if operator and operator != "All":
        m &= df["Operator"] == operator
    return df[m]


# --------------------------------------------------------------------------- metrics
def summary_full(d, s):
    """All metrics, one row per operator. d must come from apply_settings."""
    thr = s["threshold"]
    w = s["weights"]
    d = d[d["InScope"] | d["Operator"].isin(d.loc[d["InScope"], "Operator"])]
    if d.empty or not d["InScope"].any():
        return pd.DataFrame()
    ops = sorted(d.loc[d["InScope"], "Operator"].unique())
    out = pd.DataFrame(index=ops)
    sc = d[d["InScope"]]
    al = d[d["InScopeAlert"]]
    ct = d[d["Counted"]]
    sa = d[d["CountedSA"]]
    cnt = lambda frame, col=None: (frame.groupby("Operator").size() if col is None
                                   else frame.groupby("Operator")[col].sum())

    out["Working days"] = d.groupby("Operator")["Date"].nunique()   # days with any record
    out["Alerts handled"] = cnt(al)
    sig_only = d[d["SignalType"].isin(s["signals"]) & ~d["IsPatrol"]]
    out["Alerts received (selected signals)"] = cnt(sig_only)
    out["Customer called %"] = (cnt(sig_only, "Called") / out["Alerts received (selected signals)"].replace(0, np.nan) * 100).round(1)
    out["Total alert count"] = cnt(al, "TotalAlert")
    out["RT sends counted"] = cnt(ct, "Sends")
    for cat, name in [("Signal alert", "Send with signal alert"), ("Patrol", "Send with patrol"),
                      ("Other reason", "Send other reason")]:
        out[name] = cnt(ct[ct["SendCat"] == cat], "Sends")
    out["SA send records"] = cnt(sa)
    out["Send rate on alerts %"] = (out["SA send records"] / out["Alerts handled"].replace(0, np.nan) * 100).round(1)
    out["2nd send (same case)"] = cnt(d, "SecondSend")
    for t in s["teams"]:
        out[f"SA send: {t}"] = cnt(sa[sa["Team"] == t], "Sends")

    gd = sa.groupby("Operator")["SendDelay"]
    out["Sends with despatch time"] = gd.count()
    out["Total delay (min)"] = gd.sum().round(0)
    out["Average delay (min)"] = gd.mean().round(2)
    out["Max delay (min)"] = gd.max()
    out["Delayed sends"] = gd.apply(lambda x: (x > thr).sum())
    out["Delayed send %"] = (out["Delayed sends"] / out["Sends with despatch time"].replace(0, np.nan) * 100).round(1)
    out["On-time send %"] = (100 - out["Delayed send %"]).round(1)
    out["Avg time alert->arrive (min)"] = sa.groupby("Operator")["TimeFromAlert"].mean().round(1)
    out["Arrive > 25 min"] = cnt(sa, "Over25")
    out["> 25 min with reason"] = cnt(sa[sa["Over25"] & sa["ReasonFilled"]])

    out["Solved without RT"] = cnt(al[~al["Sent"]])
    out["Customer verified"] = cnt(al[al["Outcome"].str.startswith("Customer verified")])
    out["Checked by CCTV"] = cnt(al[al["Outcome"] == "Checked by CCTV"])
    out["Passed to IT team"] = cnt(sc, "PassedIT")
    out["IT case done"] = cnt(sc, "ITDone")
    out["Special notes written"] = cnt(sc, "NoteFilled")
    out["Detail filled %"] = (al.groupby("Operator")["DetailFilled"].mean() * 100).round(1)
    out["Wrong time entries"] = cnt(sc, "TimeInvalid")
    out = out.fillna(0)

    # ---------- score parts 0-100
    def scale(col):
        mx = out[col].max()
        return out[col] / mx * 100 if mx else out[col] * 0
    parts = {
        "Workload": scale("Alerts handled") * 0.6 + scale("Send with signal alert") * 0.4,
        "Send speed": out["On-time send %"].where(out["Sends with despatch time"] > 0, 0),
        "Customer call": out["Customer called %"],
    }
    solved = out["Customer verified"] + out["Checked by CCTV"] + out["> 25 min with reason"] + out["IT case done"]
    ps = (solved / out["Alerts handled"].replace(0, np.nan) * 100).fillna(0).clip(0, 100)
    parts["Problem solving"] = ps / ps.max() * 100 if ps.max() else ps
    parts["Report quality"] = (out["Detail filled %"] - (out["Wrong time entries"] /
                               cnt(sc).reindex(ops).replace(0, np.nan) * 100).fillna(0)).clip(0, 100)
    tw = sum(v for v in w.values() if v > 0) or 1
    overall = sum(parts[k] * w.get(k, 0) for k in SCORE_PARTS) / tw
    for k in SCORE_PARTS:
        if w.get(k, 0) > 0:
            out[f"Score: {k}"] = parts[k].round(1)
    out["OVERALL SCORE"] = overall.round(1)
    out["Rank"] = out["OVERALL SCORE"].rank(ascending=False, method="min").astype(int)
    out.index.name = "Operator"
    return out


def select_metrics(full, s):
    """Keep only the metric columns chosen in settings (and drop send categories not counted)."""
    if full.empty:
        return full
    chosen = set(s["metrics"])
    hide_cat = {"Signal alert": "Send with signal alert", "Patrol": "Send with patrol", "Other reason": "Send other reason"}
    cols = []
    for name, _ in METRICS:
        if name not in chosen:
            continue
        if name == "Signal-alert send by team (columns)":
            if "Signal alert" in s["send_cats"]:
                cols += [c for c in full.columns if c.startswith("SA send: ")]
        elif name == "Score parts (columns)":
            cols += [c for c in full.columns if c.startswith("Score: ")]
        elif name in hide_cat.values() and name not in [hide_cat[c] for c in s["send_cats"]]:
            continue
        elif name == "Delayed sends":
            cols.append(name)
        elif name in full.columns:
            cols.append(name)
    out = full[cols].copy()
    out = out.rename(columns={"Delayed sends": f"Delayed sends (> {s['threshold']} min)"})
    return out


def total_row(summ):
    if summ.empty:
        return summ
    t = summ.sum(numeric_only=True)
    for c in summ.columns:
        if "%" in c or "Average" in c or "Avg" in c or c.startswith("Score") or c == "OVERALL SCORE":
            t[c] = round(summ[c].mean(), 1)
        if c.startswith("Max"):
            t[c] = summ[c].max()
    if "Rank" in t:
        t["Rank"] = 0
    return pd.DataFrame([t], index=["TOTAL / AVERAGE"])


def _add_totals(p):
    p["TOTAL"] = p.sum(axis=1)
    p.loc["TOTAL"] = p.sum()
    return p


def signal_table(d, s):
    a = d[d["InScopeAlert"]]
    if a.empty:
        return pd.DataFrame()
    p = pd.crosstab(a["Operator"], a["SignalType"])
    p = p[[c for c in s["signals"] if c in p.columns]]
    return _add_totals(p)


def category_table(d):
    """Operator x send category (only counted sends)."""
    c = d[d["Counted"]]
    if c.empty:
        return pd.DataFrame()
    p = c.pivot_table(index="Operator", columns="SendCat", values="Sends", aggfunc="sum", fill_value=0)
    p = p[[x for x in SEND_CATS if x in p.columns]]
    return _add_totals(p)


def team_table(d, s, cat=None):
    c = d[d["Counted"]] if cat is None else d[d["Counted"] & (d["SendCat"] == cat)]
    if c.empty:
        return pd.DataFrame()
    p = c.pivot_table(index="Operator", columns="Team", values="Sends", aggfunc="sum", fill_value=0)
    p = p[[t for t in s["teams"] if t in p.columns]]
    return _add_totals(p)


def notime_table(df_settings):
    """Show how sends without despatch/arrival time were classified (all sends, before team filter)."""
    x = df_settings[df_settings["Sent"]].copy()
    if x.empty:
        return pd.DataFrame()
    x["Time"] = np.where(x["HasSendTime"], "Has time", "No time")
    p = pd.crosstab([x["SignalType"], x["Time"]], x["SendCat"])
    p["TOTAL"] = p.sum(axis=1)
    p.index = [f"{a} | {b}" for a, b in p.index]
    p.index.name = "Signal | time"
    p.loc["TOTAL"] = p.sum()
    return p


def delay_bucket_table(d, threshold=5):
    x = d[d["CountedSA"] & d["SendDelay"].notna()].copy()
    if x.empty:
        return pd.DataFrame()
    t = threshold
    if 2 < t < 10:
        bins = [-0.1, 0, 2, t, 10, 15, 25, 60, 10000]
        labels = ["0 min", "1-2 min", f"3-{t} min", f"{t+1}-10 min", "11-15 min", "16-25 min", "26-60 min", "> 60 min"]
    else:
        bins = [-0.1, 0, t, 10000] if t > 0 else [-0.1, 0, 10000]
        labels = ["0 min", f"1-{t} min", f"> {t} min"] if t > 0 else ["0 min", "> 0 min"]
    x["Bucket"] = pd.cut(x["SendDelay"], bins=bins, labels=labels)
    return _add_totals(pd.crosstab(x["Operator"], x["Bucket"]))


def outcome_table(d):
    a = d[d["InScopeAlert"]]
    if a.empty:
        return pd.DataFrame()
    return _add_totals(pd.crosstab(a["Operator"], a["Outcome"]))


def monthly_table(d, what="alerts"):
    x = d[d["InScopeAlert"]] if what == "alerts" else d[d["CountedSA"]]
    if x.empty:
        return pd.DataFrame()
    return _add_totals(pd.crosstab(x["Operator"], x["Month"]))


def hourly_table(d):
    x = d[d["InScopeAlert"] & d["Hour"].notna()]
    if x.empty:
        return pd.DataFrame()
    p = pd.crosstab(x["Operator"], x["Hour"].astype(int))
    p.columns = [f"{h:02d}h" for h in p.columns]
    return _add_totals(p)


def daily_table(d, s):
    x = d[d["InScope"]]
    if x.empty:
        return pd.DataFrame()
    g = x.groupby(["Date", "Operator"])
    out = pd.DataFrame({
        "Alerts handled": g["InScopeAlert"].sum(),
        "Send with signal alert": g.apply(lambda y: y.loc[y["CountedSA"], "Sends"].sum(), include_groups=False),
        "RT sends counted": g["Sends"].sum(),
        "Avg delay (min)": g["SendDelay"].mean().round(1),
        f"Delayed (> {s['threshold']} min)": g["SendDelay"].apply(lambda v: (v > s["threshold"]).sum()),
    }).reset_index()
    out["Date"] = out["Date"].dt.strftime("%Y-%m-%d")
    return out


def delayed_list(d, threshold=5):
    x = d[d["CountedSA"] & (d["SendDelay"] > threshold)].copy()
    x["Alert time"] = x["AlertMin"].map(_fmt_min)
    x["Despatch time"] = x["DespatchMin"].map(_fmt_min)
    x["Date"] = x["Date"].dt.strftime("%Y-%m-%d")
    return x[["Date", "Operator", "CustomerID", "CustomerName", "SignalType", "Alert time", "Despatch time",
              "SendDelay", "Team", "RespondName", "TimeFromAlert", "ReasonOver25", "DetailProblem"]] \
        .rename(columns={"SendDelay": "Delay (min)", "TimeFromAlert": "Alert->arrive (min)", "SignalType": "Signal"}) \
        .sort_values("Delay (min)", ascending=False)


def records(d):
    x = d[d["InScope"]].copy()
    x["Date"] = x["Date"].dt.strftime("%Y-%m-%d")
    x["Alert time"] = x["AlertMin"].map(_fmt_min)
    x["Despatch time"] = x["DespatchMin"].map(_fmt_min)
    x["Called"] = np.where(x["Called"], "Yes", "No")
    x["Send category"] = x["SendCat"].where(x["Counted"], "")
    return x[["Date", "Alert time", "Operator", "CustomerID", "CustomerName", "ContactPerson", "Called",
              "SignalType", "DetailProblem", "Team", "Send category", "Sends", "Despatch time", "SendDelay",
              "TimeFromAlert", "ReasonOver25"]]


def _fmt_min(m):
    if m is None or (isinstance(m, float) and np.isnan(m)):
        return ""
    m = int(round(m)) % 1440
    return f"{m // 60:02d}:{m % 60:02d}"


def settings_text(s):
    return (f"Signals: {', '.join(s['signals'])}  |  Teams: {', '.join(t.split(' ')[0] for t in s['teams'])}  |  "
            f"{'Customer called only' if s['require_call'] else 'All alerts (called or not)'}  |  "
            f"Sends counted: {', '.join(s['send_cats'])}  |  Delay limit: {s['threshold']} min")


SCORE_HELP = """HOW THE SCORE IS CALCULATED (each part 0-100, only parts with weight > 0 are used)

Workload        = 60% x (alerts handled / highest operator) + 40% x (send with signal alert / highest operator)
Send speed      = On-time send %  (despatch time - alert time <= delay limit)
Customer call   = Customer called %  (alerts of the selected signals where customer was called)
Problem solving = (customer verified + checked by CCTV + >25 min cases with reason + IT cases done)
                  / alerts handled, compared to the best operator (=100)
Report quality  = Detail Problem filled %  minus  wrong time entries %

OVERALL SCORE   = weighted average of the parts. Boss default: Workload 40, Send speed 40, Customer call 20.
NOTE: Workload uses raw totals - an operator who worked fewer days gets a lower workload score."""


# --------------------------------------------------------------------------- totals & period reports
def total_full(full, label="TOTAL", days=None):
    """Team total of summary_full: counts are summed, rates are recalculated (weighted)."""
    if full.empty:
        return full
    t = full.sum(numeric_only=True)
    div = lambda a, b: round(a / b * 100, 1) if b else 0.0
    rec = full.get("Alerts received (selected signals)")
    if rec is not None:
        t["Customer called %"] = div((rec * full["Customer called %"] / 100).sum(), rec.sum())
    t["Send rate on alerts %"] = div(full["SA send records"].sum(), full["Alerts handled"].sum())
    n = full["Sends with despatch time"].sum()
    t["Average delay (min)"] = round(full["Total delay (min)"].sum() / n, 2) if n else 0.0
    t["Max delay (min)"] = full["Max delay (min)"].max()
    t["Delayed send %"] = div(full["Delayed sends"].sum(), n)
    t["On-time send %"] = round(100 - t["Delayed send %"], 1) if n else 0.0
    w = full["Sends with despatch time"]
    t["Avg time alert->arrive (min)"] = round((full["Avg time alert->arrive (min)"] * w).sum() / n, 1) if n else 0.0
    t["Detail filled %"] = round(((full["Detail filled %"] * full["Alerts handled"]).sum() /
                                  full["Alerts handled"].sum()), 1) if full["Alerts handled"].sum() else 0.0
    t["Working days"] = days if days is not None else full["Working days"].max()   # calendar days, not a sum
    for c in full.columns:
        if c.startswith("Score") or c == "OVERALL SCORE":
            t[c] = round(full[c].mean(), 1)
    t["Rank"] = 0
    return pd.DataFrame([t], index=[label])


def total_selected(full, s, label="TOTAL / ALL OPERATORS", days=None):
    return select_metrics(total_full(full, label, days), s)


def total_row(summ):        # kept for old callers
    if summ.empty:
        return summ
    t = summ.sum(numeric_only=True)
    for c in summ.columns:
        if "%" in c or "Average" in c or "Avg" in c or c.startswith("Score") or c == "OVERALL SCORE":
            t[c] = round(summ[c].mean(), 1)
        if c.startswith("Max"):
            t[c] = summ[c].max()
    if "Rank" in t:
        t["Rank"] = 0
    return pd.DataFrame([t], index=["TOTAL / AVERAGE"])


def week_of_month(day):
    """1-7 -> 1, 8-14 -> 2, 15-21 -> 3, 22-28 -> 4, 29-31 -> 5 (starts again every month)."""
    return min((day - 1) // 7 + 1, 5)


def period_keys(dates, level):
    """Return (sort key, label, first day, last day) for each date."""
    dates = pd.to_datetime(dates)
    if level == "daily":
        key = dates.dt.strftime("%Y-%m-%d")
        return key, key + " (" + dates.dt.strftime("%a") + ")"
    if level == "monthly":
        key = dates.dt.strftime("%Y-%m")
        return key, dates.dt.strftime("%Y-%m (%B)")
    # weekly
    w = dates.dt.day.map(week_of_month)
    start = (w - 1) * 7 + 1
    end = np.where(w == 5, dates.dt.days_in_month, start + 6)
    key = dates.dt.strftime("%Y-%m") + "-W" + w.astype(str)
    label = (dates.dt.strftime("%Y-%m") + " W" + w.astype(str) + " (" + start.map("{:02d}".format) + "-" +
             pd.Series(end, index=dates.index).map("{:02d}".format) + " " + dates.dt.strftime("%b") + ")")
    return key, label


def period_report(period_df, s, level, operator="All"):
    """Long table: one block per day / week / month, one row per operator + team total row.
    period_df = data with settings applied, already filtered by date (ALL operators, so the rank
    inside each period compares all operators)."""
    if period_df.empty:
        return pd.DataFrame()
    keys, labels = period_keys(period_df["Date"], level)
    out = []
    for k in sorted(keys.unique()):
        m = keys == k
        sub = period_df[m]
        full = summary_full(sub, s)
        if full.empty:
            continue
        lab = labels[m].iloc[0]
        if operator != "All":
            if operator not in full.index:
                continue
            sel = select_metrics(full.loc[[operator]], s)
        else:
            sel = pd.concat([select_metrics(full, s), total_selected(full, s, "TOTAL", sub["Date"].nunique())])
        sel.insert(0, "Operator", sel.index)
        sel.insert(0, "Period", lab)
        out.append(sel)
    if not out:
        return pd.DataFrame()
    r = pd.concat(out, ignore_index=True)
    return r


def period_pivot(report, metric, overall=None):
    """Operators (rows) x periods (columns) for one metric. overall = Series of whole-range values."""
    if report.empty or metric not in report.columns:
        return pd.DataFrame()
    order = list(dict.fromkeys(report["Period"]))
    p = report.pivot_table(index="Operator", columns="Period", values=metric, aggfunc="first")
    p = p[[c for c in order if c in p.columns]]
    rows = [o for o in p.index if o != "TOTAL"] + (["TOTAL"] if "TOTAL" in p.index else [])
    p = p.loc[rows]
    if overall is not None:
        p["WHOLE RANGE"] = overall.reindex(p.index)
    p.index.name = "Operator"
    return p


# --------------------------------------------------------------------------- simple A-D grade
GRADE_DEFAULT = {
    "alerts": [300, 200, 100],     # A from, B from, C from  (per month)
    "sends": [100, 60, 30],
    "ontime": [95, 90, 80],        # %
    "min_sends": 10,               # fewer sends with time -> no speed grade ("-")
    "per_month": True,             # scale count ranges by the number of months selected
}
BOSS_DEFAULT["grading"] = json.loads(json.dumps(GRADE_DEFAULT))
POINTS = {"A": 4, "B": 3, "C": 2, "D": 1}


def month_factor(date_from, date_to):
    """How many months the range covers: each month counts selected days / days in that month.
    Oct 1 - Nov 30 = 2.0 ; Nov 1 - Nov 15 = 0.5"""
    a, b = pd.Timestamp(date_from), pd.Timestamp(date_to)
    if b < a:
        a, b = b, a
    f, cur = 0.0, a
    while cur <= b:
        end = min(b, cur + pd.offsets.MonthEnd(0))
        f += ((end - cur).days + 1) / cur.days_in_month
        cur = end + pd.Timedelta(days=1)
    return round(f, 3)


def _letter(v, cuts):
    return "A" if v >= cuts[0] else "B" if v >= cuts[1] else "C" if v >= cuts[2] else "D"


def grade_cuts(s, factor):
    g = s.get("grading") or GRADE_DEFAULT
    f = factor if g.get("per_month", True) else 1
    return {"alerts": [round(x * f) for x in g["alerts"]],
            "sends": [round(x * f) for x in g["sends"]],
            "ontime": list(g["ontime"]), "min_sends": g.get("min_sends", 10)}


def grade_table(full, s, factor):
    """Simple grade per operator, like the Response team sheet. full = summary_full()."""
    if full is None or full.empty:
        return pd.DataFrame()
    c = grade_cuts(s, factor)
    thr = s["threshold"]
    rows = []
    for op, r in full.drop(index="(blank)", errors="ignore").sort_index().iterrows():
        alerts, sends = int(r["Alerts handled"]), int(r["Send with signal alert"])
        timed, late = int(r["Sends with despatch time"]), int(r["Delayed sends"])
        g1, g2 = _letter(alerts, c["alerts"]), _letter(sends, c["sends"])
        pct = round((timed - late) / timed * 100, 1) if timed else None
        g3 = _letter(pct, c["ontime"]) if timed >= c["min_sends"] else "-"
        pts = [POINTS[g] for g in (g1, g2, g3) if g in POINTS]
        avg = round(sum(pts) / len(pts), 2)
        final = "A" if avg >= 3.5 else "B" if avg >= 2.5 else "C" if avg >= 1.5 else "D"
        rows.append({"Operator": op, "Signal alerts handled": alerts, "Alert grade": g1,
                     "Send during signal alert": sends, "Send grade": g2,
                     f"Send <= {thr} min": timed - late, f"Send > {thr} min": late,
                     "On-time %": pct if pct is not None else "", "Speed grade": g3,
                     "Points (avg)": avg, "FINAL GRADE": final})
    t = pd.DataFrame(rows)
    t.insert(0, "No", range(1, len(t) + 1))
    return t


def grade_ranges_text(s, factor):
    c = grade_cuts(s, factor)
    thr = s["threshold"]
    g = s.get("grading") or GRADE_DEFAULT
    scale = (f"Count ranges are per month x {factor:g} months selected." if g.get("per_month", True)
             else "Count ranges are fixed (not scaled by months).")
    a, sn, o = c["alerts"], c["sends"], c["ontime"]
    return [
        ("Grading Breakdown Range (Signal alerts handled)", [
            f"Grade A (Top performers): {a[0]:,}+ alerts", f"Grade B (Above average): {a[1]:,} - {a[0]-1:,} alerts",
            f"Grade C (Average): {a[2]:,} - {a[1]-1:,} alerts", f"Grade D (Needs improvement): below {a[2]:,} alerts"]),
        ("Grading Breakdown Range (Send during signal alert)", [
            f"Grade A (Top performers): {sn[0]:,}+ sends", f"Grade B (Above average): {sn[1]:,} - {sn[0]-1:,} sends",
            f"Grade C (Average): {sn[2]:,} - {sn[1]-1:,} sends", f"Grade D (Needs improvement): below {sn[2]:,} sends"]),
        (f"Grading Breakdown Range (Send <= {thr} min VS Send > {thr} min)", [
            f"Grade A: {o[0]}%+ sent within {thr} min", f"Grade B: {o[1]} - {o[0]}% (below {o[0]}%)",
            f"Grade C: {o[2]} - {o[1]}% (below {o[1]}%)", f"Grade D: below {o[2]}%",
            f"'-' = fewer than {c['min_sends']} sends with despatch time (too few to grade)"]),
        ("Final grade", [
            "Points: A = 4, B = 3, C = 2, D = 1. Average of the grades ('-' not counted).",
            "A = 3.5 or more, B = 2.5 - 3.49, C = 1.5 - 2.49, D = below 1.5", scale]),
    ]
