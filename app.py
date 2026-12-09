"""
Operator Evaluation System
Reads ESS Customer Care daily report (sheet OP_RT_IT Report) and shows real numbers
for each Operator: signal alerts, Response Team sends, send delay, problem solving, score.
"""
import os
import sys
import json
import threading
import datetime as dt
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import pandas as pd
import matplotlib
matplotlib.use("TkAgg")
from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk

import engine
import export_excel

try:
    from tkcalendar import DateEntry
except Exception:          # program still works without calendar
    DateEntry = None

APP_TITLE = "Operator Evaluation System - ESS Customer Care"
CONFIG = os.path.join(os.path.dirname(sys.executable if getattr(sys, "frozen", False) else __file__),
                      "operator_eval_settings.json")
COLORS = ["#2a78d6", "#f28c28", "#3aa655", "#d64545", "#8e5cc2", "#8c6d4f", "#d36fb1", "#7f7f7f"]


def load_cfg():
    try:
        with open(CONFIG, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_cfg(cfg):
    try:
        with open(CONFIG, "w", encoding="utf-8") as f:
            json.dump(cfg, f, indent=2)
    except Exception:
        pass


class Table(ttk.Frame):
    """Treeview that shows a DataFrame (rows & columns) with scrollbars and sorting."""

    def __init__(self, master):
        super().__init__(master)
        self.tree = ttk.Treeview(self, show="headings")
        vs = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        hs = ttk.Scrollbar(self, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")
        self.rowconfigure(0, weight=1)
        self.columnconfigure(0, weight=1)
        self.tree.tag_configure("total", background="#DDEBF7", font=("Segoe UI", 9, "bold"))
        self.tree.tag_configure("odd", background="#F7F9FC")
        self.df = None

    def show(self, df, index=True, max_rows=5000):
        self.tree.delete(*self.tree.get_children())
        if df is None or df.empty:
            self.tree["columns"] = ["info"]
            self.tree.heading("info", text="Info")
            self.tree.column("info", width=400)
            self.tree.insert("", "end", values=["No data for this filter"])
            return
        if index:
            df = df.copy()
            df.index.name = df.index.name or "Operator"
        d = df.reset_index() if index else df.copy()
        d.columns = [str(c) for c in d.columns]
        self.df = d
        cols = list(d.columns)
        self.tree["columns"] = cols
        for c in cols:
            self.tree.heading(c, text=c, command=lambda c=c: self.sort(c))
            w = max(70, min(260, len(c) * 7 + 10))
            if c == cols[0] or d[c].dtype == object or str(d[c].dtype).startswith("str"):
                longest = d[c].head(2000).astype(str).str.len().max() if len(d) else 10
                w = max(w, min(440, int(longest) * 8 + 20), 110 if c != cols[0] else 130)
            is_text = c == cols[0] or d[c].dtype == object or str(d[c].dtype).startswith("str")
            self.tree.column(c, width=w, anchor="w" if is_text else "e", stretch=False)
        self._fill(d.head(max_rows))

    def _fill(self, d):
        self.tree.delete(*self.tree.get_children())
        for i, row in enumerate(d.itertuples(index=False)):
            vals = []
            for v in row:
                if isinstance(v, float):
                    vals.append("" if pd.isna(v) else (f"{v:,.0f}" if v == int(v) else f"{v:,.2f}"))
                else:
                    vals.append("" if v is None else str(v))
            is_tot = str(row[0]).startswith("TOTAL") or (len(row) > 1 and str(row[1]).startswith("TOTAL"))
            tag = "total" if is_tot else ("odd" if i % 2 else "")
            self.tree.insert("", "end", values=vals, tags=(tag,))

    def sort(self, col):
        if self.df is None:
            return
        asc = not getattr(self, "_asc", False)
        self._asc = asc
        d = self.df
        tot = d[d.iloc[:, 0].astype(str).str.startswith("TOTAL")]
        rest = d.drop(tot.index)
        try:
            rest = rest.sort_values(col, ascending=asc)
        except Exception:
            rest = rest.sort_values(col, ascending=asc, key=lambda s: s.astype(str))
        self._fill(pd.concat([rest, tot]).head(5000))


BOSS = "Boss default"


class GradeTab(ttk.Frame):
    """Simple A-D grade table + breakdown ranges, like the Response team sheet."""

    def __init__(self, master):
        super().__init__(master)
        self.head = ttk.Label(self, foreground="#1F3864", font=("Segoe UI", 10, "bold"))
        self.head.pack(fill="x", padx=6, pady=(4, 2))
        pw = ttk.PanedWindow(self, orient="vertical")
        pw.pack(fill="both", expand=True)
        self.table = Table(pw)
        self.table.tree.tag_configure("low", foreground="#C00000")
        pw.add(self.table, weight=3)
        self.legend = tk.Text(pw, height=9, wrap="word", font=("Segoe UI", 9), bg="#FBFBFB", relief="flat")
        self.legend.tag_configure("h", font=("Segoe UI", 9, "bold"))
        pw.add(self.legend, weight=1)

    def set_data(self, table, ranges, head):
        self.head.config(text=head)
        self.table.show(table, index=False)
        # C / D grades in red, like the Response team sheet
        for iid in self.table.tree.get_children():
            vals = self.table.tree.item(iid, "values")
            if vals and str(vals[-1]) in ("C", "D"):
                self.table.tree.item(iid, tags=("low",))
        self.legend.configure(state="normal")
        self.legend.delete("1.0", "end")
        for title, lines in ranges:
            self.legend.insert("end", title + "\n", "h")
            for l in lines:
                self.legend.insert("end", "   " + l + "\n")
        self.legend.configure(state="disabled")


class PeriodTab(ttk.Frame):
    """Daily / weekly / monthly report: list of all metrics, or one metric as operator x period grid."""

    def __init__(self, master, level, on_need):
        super().__init__(master)
        self.level, self.on_need = level, on_need
        self.report, self.overall = None, None
        bar = ttk.Frame(self)
        bar.pack(fill="x", pady=3)
        self.mode = tk.StringVar(value="list")
        ttk.Radiobutton(bar, text="All metrics (each period, each operator)", variable=self.mode, value="list",
                        command=self.refresh).pack(side="left", padx=6)
        ttk.Radiobutton(bar, text="One metric by period:", variable=self.mode, value="grid",
                        command=self.refresh).pack(side="left", padx=(12, 2))
        self.metric = tk.StringVar()
        self.metric_cb = ttk.Combobox(bar, textvariable=self.metric, width=34, state="readonly")
        self.metric_cb.pack(side="left")
        self.metric_cb.bind("<<ComboboxSelected>>", lambda e: (self.mode.set("grid"), self.refresh()))
        self.info = ttk.Label(bar, foreground="#595959")
        self.info.pack(side="left", padx=12)
        if level == "weekly":
            self.info.config(text="Weeks: 1-7, 8-14, 15-21, 22-28, 29-end of month (start again each month)")
        self.table = Table(self)
        self.table.pack(fill="both", expand=True)

    def set_data(self, report, overall):
        self.report, self.overall = report, overall
        if report is None or report.empty:
            self.metric_cb["values"] = []
        else:
            mets = [c for c in report.columns if c not in ("Period", "Operator")]
            self.metric_cb["values"] = mets
            if self.metric.get() not in mets:
                self.metric.set(mets[1] if len(mets) > 1 else mets[0])
        self.refresh()

    def clear(self):
        self.report = None

    def refresh(self):
        if self.report is None:
            self.on_need(self)
            return
        if self.mode.get() == "list" or self.report.empty:
            self.table.show(self.report, index=False)
        else:
            ov = self.overall[self.metric.get()] if self.overall is not None and self.metric.get() in self.overall else None
            self.table.show(engine.period_pivot(self.report, self.metric.get(), ov))


class SettingsDialog(tk.Toplevel):
    """Choose signals, teams, send categories, metrics and score weights."""

    def __init__(self, app, settings, on_ok):
        super().__init__(app)
        self.title("Evaluation settings")
        self.transient(app)
        self.geometry("820x680")
        self.on_ok = on_ok
        self.s = engine.fix_settings(json.loads(json.dumps(settings)))
        bot = ttk.Frame(self)
        bot.pack(side="bottom", fill="x", padx=8, pady=(0, 8))
        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=8, pady=8)

        # ---------- tab 1: what to evaluate
        t1 = ttk.Frame(nb, padding=10)
        nb.add(t1, text="Signals & teams")
        f = ttk.LabelFrame(t1, text=" Signal alert types to evaluate ", padding=8)
        f.pack(fill="x")
        self.sig_vars = {}
        for i, sig in enumerate(engine.ALL_SIGNALS):
            v = tk.BooleanVar(value=sig in self.s["signals"])
            self.sig_vars[sig] = v
            ttk.Checkbutton(f, text=sig, variable=v).grid(row=i // 4, column=i % 4, sticky="w", padx=8, pady=2)
        ttk.Label(f, text="Patrol Customer is never counted as a signal alert (see Send RT tab).",
                  foreground="#595959").grid(row=5, column=0, columnspan=4, sticky="w", pady=(6, 0))

        f2 = ttk.LabelFrame(t1, text=" Response teams to count ", padding=8)
        f2.pack(fill="x", pady=8)
        self.team_vars = {}
        for i, t in enumerate(engine.REAL_TEAMS):
            v = tk.BooleanVar(value=t in self.s["teams"])
            self.team_vars[t] = v
            ttk.Checkbutton(f2, text=t, variable=v).grid(row=i // 3, column=i % 3, sticky="w", padx=8, pady=2)

        f3 = ttk.LabelFrame(t1, text=" Customer call ", padding=8)
        f3.pack(fill="x")
        self.call_var = tk.BooleanVar(value=self.s["require_call"])
        ttk.Checkbutton(f3, text="Count only alerts where the operator called the customer",
                        variable=self.call_var).pack(anchor="w")
        ttk.Label(f3, foreground="#595959", justify="left", text=(
            "Called = 'Contact Person' is filled, OR 'Detail Problem' shows the operator talked to / tried to reach\n"
            "someone (customer mistake, disarm late, not pick up, security checked, CCTV ...).")).pack(anchor="w", pady=(4, 0))

        # ---------- tab 2: send RT rules
        t2 = ttk.Frame(nb, padding=10)
        nb.add(t2, text="Send RT rules")
        f4 = ttk.LabelFrame(t2, text=" Send RT categories to count ", padding=8)
        f4.pack(fill="x")
        self.cat_vars = {}
        desc = {"Signal alert": "Sent RT with signal alert (real alarm signal + despatch/arrival time)",
                "Patrol": "Sent RT with patrol (Signal Alert = Patrol Customer)",
                "Other reason": "Sent RT with other reason (Recover, Operation check, Other, blank, or no time)"}
        for c in engine.SEND_CATS:
            v = tk.BooleanVar(value=c in self.s["send_cats"])
            self.cat_vars[c] = v
            ttk.Checkbutton(f4, text=f"{c}  -  {desc[c]}", variable=v).pack(anchor="w", pady=2)

        f5 = ttk.LabelFrame(t2, text=" RT sent but NO despatch time and NO arrival time ", padding=8)
        f5.pack(fill="x", pady=8)
        self.nt_var = tk.StringVar(value=self.s["notime_rule"])
        ttk.Radiobutton(f5, variable=self.nt_var, value="patrol_or_other", text=(
            "Count as Patrol (if signal = Patrol) or Other reason (no real signal response)   [default]")).pack(anchor="w")
        ttk.Radiobutton(f5, variable=self.nt_var, value="by_signal", text=(
            "Follow the signal type (Intruder/Fire... without time still = Signal alert)")).pack(anchor="w", pady=2)

        f6 = ttk.LabelFrame(t2, text=" Delayed send RT ", padding=8)
        f6.pack(fill="x")
        ttk.Label(f6, text="Option 1 - Delayed send if despatch is later than").grid(row=0, column=0, sticky="w")
        self.thr_var = tk.IntVar(value=self.s["threshold"])
        ttk.Spinbox(f6, from_=0, to=120, textvariable=self.thr_var, width=5).grid(row=0, column=1, padx=4)
        ttk.Label(f6, text="minutes after signal alert").grid(row=0, column=2, sticky="w")
        ttk.Label(f6, text="Option 2 - Total delay and Average delay (minutes) are always calculated; "
                           "tick them in the Metrics tab.", foreground="#595959").grid(row=1, column=0, columnspan=3,
                                                                                      sticky="w", pady=(4, 0))

        # ---------- tab 3: metrics to show
        t3 = ttk.Frame(nb, padding=10)
        nb.add(t3, text="Metrics to show")
        self.met_vars = {}
        groups = {}
        for name, g in engine.METRICS:
            groups.setdefault(g, []).append(name)
        col = 0
        row_f = ttk.Frame(t3)
        row_f.pack(fill="both", expand=True)
        for gi, (g, names) in enumerate(groups.items()):
            lf = ttk.LabelFrame(row_f, text=f" {g} ", padding=6)
            lf.grid(row=gi // 3, column=gi % 3, sticky="nsew", padx=4, pady=4)
            for n in names:
                v = tk.BooleanVar(value=n in self.s["metrics"])
                self.met_vars[n] = v
                ttk.Checkbutton(lf, text=n, variable=v).pack(anchor="w")
        bb = ttk.Frame(t3)
        bb.pack(fill="x")
        ttk.Button(bb, text="Tick all", command=lambda: [v.set(True) for v in self.met_vars.values()]).pack(side="left")
        ttk.Button(bb, text="Untick all", command=lambda: [v.set(False) for v in self.met_vars.values()]).pack(side="left", padx=4)

        # ---------- tab 4: score
        t4 = ttk.Frame(nb, padding=10)
        nb.add(t4, text="Score weights")
        self.w_vars = {}
        for i, k in enumerate(engine.SCORE_PARTS):
            ttk.Label(t4, text=k).grid(row=i, column=0, sticky="w", pady=3)
            self.w_vars[k] = tk.IntVar(value=self.s["weights"].get(k, 0))
            ttk.Spinbox(t4, from_=0, to=100, textvariable=self.w_vars[k], width=6).grid(row=i, column=1, padx=8)
        ttk.Label(t4, text="0 = not used in the score. Total does not need to be 100.",
                  foreground="#595959").grid(row=10, column=0, columnspan=3, sticky="w", pady=8)
        txt = tk.Text(t4, height=12, wrap="word", font=("Consolas", 9), bg="#FBFBFB")
        txt.grid(row=11, column=0, columnspan=3, sticky="nsew")
        txt.insert("1.0", engine.SCORE_HELP)
        txt.configure(state="disabled")
        t4.columnconfigure(2, weight=1)

        # ---------- tab 5: grade ranges
        t5 = ttk.Frame(nb, padding=10)
        nb.add(t5, text="Grade ranges")
        g = self.s["grading"]
        ttk.Label(t5, text="Grade starts at (value equal or more):", font=("Segoe UI", 9, "bold")).grid(
            row=0, column=0, sticky="w", pady=(0, 6))
        for j, h in enumerate(["A from", "B from", "C from"]):
            ttk.Label(t5, text=h).grid(row=0, column=j + 1, padx=6)
        ttk.Label(t5, text="D: below").grid(row=0, column=4, padx=6, sticky="w")
        self.g_vars = {}
        for i, (key, label) in enumerate([("alerts", "Signal alerts handled (per month)"),
                                          ("sends", "Send during signal alert (per month)"),
                                          ("ontime", "On-time send % (send <= delay limit)")], start=1):
            ttk.Label(t5, text=label).grid(row=i, column=0, sticky="w", pady=3)
            self.g_vars[key] = []
            for j in range(3):
                v = tk.IntVar(value=g[key][j])
                self.g_vars[key].append(v)
                ttk.Spinbox(t5, from_=0, to=100000, textvariable=v, width=7).grid(row=i, column=j + 1, padx=6)
        ttk.Label(t5, text="No speed grade ('-') if sends with despatch time are fewer than").grid(
            row=5, column=0, sticky="w", pady=(12, 3))
        self.g_min = tk.IntVar(value=g.get("min_sends", 10))
        ttk.Spinbox(t5, from_=0, to=1000, textvariable=self.g_min, width=7).grid(row=5, column=1, padx=6, pady=(12, 3))
        self.g_pm = tk.BooleanVar(value=g.get("per_month", True))
        ttk.Checkbutton(t5, variable=self.g_pm, text=(
            "Ranges are per month: multiply count ranges by the months selected (2 months = x2, half month = x0.5)")
                        ).grid(row=6, column=0, columnspan=5, sticky="w", pady=4)
        ttk.Label(t5, foreground="#595959", justify="left", text=(
            "Final grade: A = 4, B = 3, C = 2, D = 1 points, average of the 3 grades.\n"
            "A = 3.5 or more, B = 2.5 or more, C = 1.5 or more, D = below 1.5.\n"
            "Boss default: alerts 300 / 200 / 100, sends 100 / 60 / 30, on-time 95 / 90 / 80 %, min 10 sends.")
                  ).grid(row=7, column=0, columnspan=5, sticky="w", pady=(10, 0))

        ttk.Button(bot, text="Reset to Boss default", command=self.reset).pack(side="left")
        ttk.Button(bot, text="Cancel", command=self.destroy).pack(side="right")
        ttk.Button(bot, text="OK - use these settings", style="Big.TButton", command=self.ok).pack(side="right", padx=6)
        self.grab_set()

    def reset(self):
        d = engine.default_settings()
        for k, v in self.sig_vars.items():
            v.set(k in d["signals"])
        for k, v in self.team_vars.items():
            v.set(k in d["teams"])
        for k, v in self.cat_vars.items():
            v.set(k in d["send_cats"])
        for k, v in self.met_vars.items():
            v.set(k in d["metrics"])
        for k, v in self.w_vars.items():
            v.set(d["weights"].get(k, 0))
        self.call_var.set(d["require_call"])
        for k, vs in self.g_vars.items():
            for v, x in zip(vs, d["grading"][k]):
                v.set(x)
        self.g_min.set(d["grading"]["min_sends"])
        self.g_pm.set(d["grading"]["per_month"])
        self.nt_var.set(d["notime_rule"])
        self.thr_var.set(d["threshold"])

    def ok(self):
        s = {
            "signals": [k for k, v in self.sig_vars.items() if v.get()],
            "teams": [k for k, v in self.team_vars.items() if v.get()],
            "require_call": self.call_var.get(),
            "send_cats": [k for k, v in self.cat_vars.items() if v.get()],
            "notime_rule": self.nt_var.get(),
            "metrics": [k for k, v in self.met_vars.items() if v.get()],
        }
        try:
            s["threshold"] = max(0, int(self.thr_var.get()))
            s["weights"] = {k: max(0, int(v.get())) for k, v in self.w_vars.items()}
            s["grading"] = {k: [max(0, int(v.get())) for v in vs] for k, vs in self.g_vars.items()}
            s["grading"]["min_sends"] = max(0, int(self.g_min.get()))
            s["grading"]["per_month"] = bool(self.g_pm.get())
        except Exception:
            messagebox.showwarning("Settings", "Please type whole numbers.", parent=self)
            return
        if any(not (v[0] >= v[1] >= v[2]) for k, v in s["grading"].items() if isinstance(v, list)):
            messagebox.showwarning("Settings", "Grade ranges: A from >= B from >= C from.", parent=self)
            return
        if not s["signals"] or not s["teams"] or not s["send_cats"]:
            messagebox.showwarning("Settings", "Choose at least one signal, one team and one send category.", parent=self)
            return
        self.destroy()
        self.on_ok(s)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1350x800")
        self.minsize(1000, 600)
        try:
            self.state("zoomed")
        except Exception:
            pass
        style = ttk.Style(self)
        try:
            style.theme_use("vista" if sys.platform == "win32" else "clam")
        except Exception:
            pass
        style.configure("Treeview", rowheight=22)
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))
        style.configure("Big.TButton", font=("Segoe UI", 10, "bold"))

        self.cfg = load_cfg()
        self.cfg.setdefault("profiles", {})
        self.profile = self.cfg.get("active_profile", BOSS)
        if self.profile != BOSS and self.profile not in self.cfg["profiles"]:
            self.profile = BOSS
        self.settings = self._profile_settings(self.profile)
        self.df_all = None      # clean data, no settings
        self.df_set = None      # data with settings applied
        self.df = None
        self.sheet_used = ""
        self._build()
        if self.cfg.get("last_file") and os.path.exists(self.cfg["last_file"]):
            self.file_var.set(self.cfg["last_file"])
            self.refresh_sheets()

    # ------------------------------------------------------------------ profiles
    def _profile_settings(self, name):
        if name == BOSS:
            return engine.default_settings()
        return engine.fix_settings(json.loads(json.dumps(self.cfg["profiles"][name])))

    def _profile_names(self):
        return [BOSS] + sorted(self.cfg["profiles"])

    def choose_profile(self, _=None):
        self.profile = self.prof_var.get()
        self.settings = self._profile_settings(self.profile)
        self.cfg["active_profile"] = self.profile
        save_cfg(self.cfg)
        self.settings_changed()

    def save_profile(self):
        win = tk.Toplevel(self)
        win.title("Save settings as profile")
        win.transient(self)
        ttk.Label(win, text="Profile name:").pack(padx=10, pady=(10, 2), anchor="w")
        v = tk.StringVar(value="" if self.profile == BOSS else self.profile)
        e = ttk.Entry(win, textvariable=v, width=34)
        e.pack(padx=10)
        e.focus_set()

        def ok():
            n = v.get().strip()
            if not n or n == BOSS:
                messagebox.showwarning("Profile", f"Choose a name (not '{BOSS}').", parent=win)
                return
            self.cfg["profiles"][n] = self.settings
            self.profile = n
            self.cfg["active_profile"] = n
            save_cfg(self.cfg)
            self.prof_cb["values"] = self._profile_names()
            self.prof_var.set(n)
            win.destroy()
        ttk.Button(win, text="Save", command=ok).pack(pady=10)

    def delete_profile(self):
        if self.profile == BOSS:
            messagebox.showinfo("Profile", f"'{BOSS}' cannot be deleted.")
            return
        if messagebox.askyesno("Profile", f"Delete profile '{self.profile}'?"):
            self.cfg["profiles"].pop(self.profile, None)
            self.prof_cb["values"] = self._profile_names()
            self.prof_var.set(BOSS)
            self.choose_profile()

    def open_settings(self):
        def done(s):
            self.settings = s
            if self.profile != BOSS:
                self.cfg["profiles"][self.profile] = s     # update the custom profile
                save_cfg(self.cfg)
            elif s != engine.default_settings():
                self.prof_var.set("(changed - not saved)")
            self.settings_changed()
        SettingsDialog(self, self.settings, done)

    def settings_changed(self):
        self.thr_var.set(self.settings["threshold"])
        self.set_lbl.config(text=engine.settings_text(self.settings))
        if self.df_all is not None:
            self.df_set = engine.apply_settings(self.df_all, self.settings)
            self.apply()

    # ------------------------------------------------------------------ UI
    def _build(self):
        top = ttk.LabelFrame(self, text=" 1. Daily report file ")
        top.pack(fill="x", padx=8, pady=(8, 4))
        self.file_var = tk.StringVar()
        ttk.Entry(top, textvariable=self.file_var, width=80).grid(row=0, column=0, padx=5, pady=5, sticky="ew")
        ttk.Button(top, text="Browse...", command=self.browse).grid(row=0, column=1, padx=3)
        ttk.Label(top, text="Sheet:").grid(row=0, column=2, padx=(10, 2))
        self.sheet_var = tk.StringVar()
        self.sheet_cb = ttk.Combobox(top, textvariable=self.sheet_var, width=28, state="readonly")
        self.sheet_cb.grid(row=0, column=3, padx=3)
        ttk.Button(top, text="Load data", style="Big.TButton", command=self.load).grid(row=0, column=4, padx=6)
        self.status = ttk.Label(top, text="Select the daily report file (.xlsb / .xlsx) and press Load data.",
                                foreground="#595959")
        self.status.grid(row=1, column=0, columnspan=5, sticky="w", padx=5, pady=(0, 4))
        top.columnconfigure(0, weight=1)

        # ---------- settings / profile bar
        sb = ttk.LabelFrame(self, text=" 2. Evaluation settings ")
        sb.pack(fill="x", padx=8, pady=4)
        ttk.Label(sb, text="Profile:").grid(row=0, column=0, padx=(6, 2), pady=5)
        self.prof_var = tk.StringVar(value=self.profile)
        self.prof_cb = ttk.Combobox(sb, textvariable=self.prof_var, values=self._profile_names(),
                                    width=24, state="readonly")
        self.prof_cb.grid(row=0, column=1)
        self.prof_cb.bind("<<ComboboxSelected>>", self.choose_profile)
        ttk.Button(sb, text="Settings...", style="Big.TButton", command=self.open_settings).grid(row=0, column=2, padx=6)
        ttk.Button(sb, text="Save as profile...", command=self.save_profile).grid(row=0, column=3, padx=2)
        ttk.Button(sb, text="Delete profile", command=self.delete_profile).grid(row=0, column=4, padx=2)
        self.set_lbl = ttk.Label(sb, text=engine.settings_text(self.settings), foreground="#1F3864",
                                 wraplength=1200, justify="left")
        self.set_lbl.grid(row=1, column=0, columnspan=8, sticky="w", padx=6, pady=(0, 5))

        # ---------- filter bar
        flt = ttk.LabelFrame(self, text=" 3. Filter ")
        flt.pack(fill="x", padx=8, pady=4)
        ttk.Label(flt, text="From:").grid(row=0, column=0, padx=(6, 2), pady=6)
        ttk.Label(flt, text="To:").grid(row=0, column=2, padx=(10, 2))
        if DateEntry:
            self.from_w = DateEntry(flt, width=12, date_pattern="yyyy-mm-dd")
            self.to_w = DateEntry(flt, width=12, date_pattern="yyyy-mm-dd")
        else:
            self.from_w = ttk.Entry(flt, width=12)
            self.to_w = ttk.Entry(flt, width=12)
        self.from_w.grid(row=0, column=1)
        self.to_w.grid(row=0, column=3)
        qb = ttk.Frame(flt)
        qb.grid(row=0, column=4, padx=8)
        for txt, key in [("Today", "today"), ("Yesterday", "yday"), ("This month", "month"),
                         ("Last month", "lmonth"), ("This year", "year"), ("All", "all")]:
            ttk.Button(qb, text=txt, width=10, command=lambda k=key: self.quick(k)).pack(side="left", padx=1)

        r1 = ttk.Frame(flt)
        r1.grid(row=1, column=0, columnspan=5, sticky="w", padx=6, pady=(0, 6))
        ttk.Label(r1, text="Operator:").pack(side="left")
        self.op_var = tk.StringVar(value="All")
        self.op_cb = ttk.Combobox(r1, textvariable=self.op_var, width=18, state="readonly", values=["All"])
        self.op_cb.pack(side="left", padx=(2, 20))
        self.op_cb.bind("<<ComboboxSelected>>", lambda e: self.apply())
        ttk.Label(r1, text="Delayed send if later than").pack(side="left")
        self.thr_var = tk.IntVar(value=self.settings["threshold"])
        ttk.Spinbox(r1, from_=0, to=120, textvariable=self.thr_var, width=5,
                    command=self._thr_changed).pack(side="left", padx=2)
        ttk.Label(r1, text="min").pack(side="left", padx=(0, 20))
        self.swap_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(r1, text="Swap rows / columns", variable=self.swap_var,
                        command=self.apply).pack(side="left")

        bf = ttk.Frame(flt)
        bf.grid(row=0, column=6, rowspan=2, padx=10, sticky="e")
        ttk.Button(bf, text="Show result", style="Big.TButton", command=self.apply).pack(fill="x", pady=1)
        ttk.Button(bf, text="Export to Excel", command=self.export).pack(fill="x", pady=1)
        flt.columnconfigure(5, weight=1)

        # ---------- KPI cards
        self.kpi = ttk.Frame(self)
        self.kpi.pack(fill="x", padx=8, pady=2)
        self.kpi_labels = {}
        for i, name in enumerate(["Alerts handled", "Customer called %", "Send with signal alert",
                                  "RT sends counted", "Average delay (min)", "Total delay (min)",
                                  "Delayed sends", "Overall score"]):
            f = tk.Frame(self.kpi, bg="#F2F5FA", bd=0, highlightthickness=1, highlightbackground="#D0D7E2")
            f.grid(row=0, column=i, padx=3, sticky="ew")
            self.kpi.columnconfigure(i, weight=1)
            tk.Label(f, text=name, bg="#F2F5FA", fg="#595959", font=("Segoe UI", 8)).pack(anchor="w", padx=6, pady=(3, 0))
            lab = tk.Label(f, text="-", bg="#F2F5FA", fg="#1F3864", font=("Segoe UI", 15, "bold"))
            lab.pack(anchor="w", padx=6, pady=(0, 3))
            self.kpi_labels[name] = lab

        # ---------- tabs
        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=8, pady=(4, 8))
        self.tabs = {}
        self.ptabs = {}
        for name in ["Summary", "Grade", "Daily report", "Weekly report", "Monthly report", "Score", "Signal types",
                     "Send RT by category", "Send RT by team", "Signal-alert send by team", "Send delay",
                     "Delayed send list", "Problem solving", "Busy hours", "Records", "No-time sends check"]:
            if name.endswith(" report"):
                lvl = name.split()[0].lower()
                t = PeriodTab(self.nb, lvl, self._fill_period)
                self.ptabs[lvl] = t
            elif name == "Grade":
                t = GradeTab(self.nb)
            else:
                t = Table(self.nb)
            self.nb.add(t, text=name)
            self.tabs[name] = t
        self.nb.bind("<<NotebookTabChanged>>", self._tab_changed)
        self.chart_tab = ttk.Frame(self.nb)
        self.nb.add(self.chart_tab, text="Charts")
        self._build_chart_tab()
        help_tab = ttk.Frame(self.nb)
        self.nb.add(help_tab, text="How it works")
        txt = tk.Text(help_tab, wrap="word", font=("Consolas", 10), bg="#FBFBFB")
        txt.pack(fill="both", expand=True)
        txt.insert("1.0", HELP_TEXT + "\n\n" + engine.SCORE_HELP)
        txt.configure(state="disabled")
        self.quick("year")

    def _thr_changed(self):
        try:
            self.settings["threshold"] = max(0, int(self.thr_var.get()))
        except Exception:
            return
        self.set_lbl.config(text=engine.settings_text(self.settings))

    def _build_chart_tab(self):
        bar = ttk.Frame(self.chart_tab)
        bar.pack(fill="x", pady=4)
        ttk.Label(bar, text="Chart:").pack(side="left", padx=5)
        self.chart_var = tk.StringVar(value=CHARTS[0])
        cb = ttk.Combobox(bar, textvariable=self.chart_var, values=CHARTS, width=45, state="readonly")
        cb.pack(side="left")
        cb.bind("<<ComboboxSelected>>", lambda e: self.draw_chart())
        ttk.Button(bar, text="Save picture...", command=self.save_chart).pack(side="left", padx=8)
        self.fig = Figure(figsize=(10, 5), dpi=100)
        self.canvas = FigureCanvasTkAgg(self.fig, master=self.chart_tab)
        self.canvas.get_tk_widget().pack(fill="both", expand=True)
        NavigationToolbar2Tk(self.canvas, self.chart_tab).update()

    # ------------------------------------------------------------------ file
    def browse(self):
        p = filedialog.askopenfilename(title="Select daily report",
                                       filetypes=[("Excel files", "*.xlsb *.xlsx *.xlsm"), ("All files", "*.*")])
        if p:
            self.file_var.set(p)
            self.refresh_sheets()

    def refresh_sheets(self):
        try:
            sheets = engine.list_sheets(self.file_var.get())
            self.sheet_cb["values"] = sheets
            self.sheet_var.set(engine.guess_sheet(sheets))
        except Exception as e:
            messagebox.showerror("Error", f"Cannot open file:\n{e}")

    def load(self):
        path = self.file_var.get().strip()
        if not path or not os.path.exists(path):
            messagebox.showwarning("File", "Please choose the daily report file first.")
            return
        if not self.sheet_var.get():
            self.refresh_sheets()
        self.status.config(text="Reading file... please wait (big file can take 10-30 seconds)")
        self.config(cursor="watch")

        def work():
            try:
                df, sheet = engine.load_report(path, self.sheet_var.get(),
                                               progress=lambda i: self.after(0, lambda: self.status.config(
                                                   text=f"Reading file... row {i:,}")))
                self.after(0, lambda: self._loaded(df, sheet, path))
            except Exception as e:
                err = str(e)
                self.after(0, lambda: self._load_failed(err))

        threading.Thread(target=work, daemon=True).start()

    def _load_failed(self, err):
        self.config(cursor="")
        self.status.config(text="Load failed.")
        messagebox.showerror("Error", f"Cannot read this sheet:\n{err}")

    def _loaded(self, df, sheet, path):
        self.config(cursor="")
        self.df_all, self.sheet_used = df, sheet
        ops = sorted(o for o in df["Operator"].unique())
        self.op_cb["values"] = ["All"] + ops
        if self.op_var.get() not in self.op_cb["values"]:
            self.op_var.set("All")
        dmin, dmax = df["Date"].min().date(), df["Date"].max().date()
        self.data_range = (dmin, dmax)
        self._set_dates(dmin, dmax)
        self.status.config(text=f"Loaded {len(df):,} records from '{sheet}'  |  {dmin} to {dmax}  |  {len(ops)} operators")
        self.cfg["last_file"] = path
        save_cfg(self.cfg)
        self.df_set = engine.apply_settings(df, self.settings)
        self.apply()

    # ------------------------------------------------------------------ dates
    def _get_date(self, w):
        try:
            if DateEntry and isinstance(w, DateEntry):
                return w.get_date()
            return dt.datetime.strptime(w.get().strip(), "%Y-%m-%d").date()
        except Exception:
            return None

    def _set_dates(self, a, b):
        for w, v in ((self.from_w, a), (self.to_w, b)):
            if DateEntry and isinstance(w, DateEntry):
                w.set_date(v)
            else:
                w.delete(0, "end")
                w.insert(0, v.strftime("%Y-%m-%d"))

    def quick(self, key):
        today = dt.date.today()
        if key == "today":
            a = b = today
        elif key == "yday":
            a = b = today - dt.timedelta(days=1)
        elif key == "month":
            a, b = today.replace(day=1), today
        elif key == "lmonth":
            b = today.replace(day=1) - dt.timedelta(days=1)
            a = b.replace(day=1)
        elif key == "year":
            a, b = today.replace(month=1, day=1), today
        else:
            a, b = getattr(self, "data_range", (today.replace(month=1, day=1), today))
        self._set_dates(a, b)
        if self.df_all is not None:
            self.apply()

    def current(self):
        a, b = self._get_date(self.from_w), self._get_date(self.to_w)
        if a is None or b is None:
            messagebox.showwarning("Date", "Please enter dates as YYYY-MM-DD")
            return None
        if a > b:
            a, b = b, a
        return a, b, self.op_var.get() or "All"

    # ------------------------------------------------------------------ results
    def apply(self):
        if self.df_set is None:
            return
        cur = self.current()
        if not cur:
            return
        self._thr_changed()
        a, b, op = cur
        s = self.settings
        thr = s["threshold"]
        period = engine.filter_df(self.df_set, a, b, "All")
        self.df = engine.filter_df(period, None, None, op)
        full_all = engine.summary_full(period, s)      # score compared to all operators in same period
        full = full_all.loc[[op]] if op != "All" and op in full_all.index else full_all
        summ = engine.select_metrics(full, s)
        sw = self.swap_var.get()

        def put(name, t, index=True):
            if sw and t is not None and not t.empty and index:
                t = t.T
                t.index.name = "Item"
            self.tabs[name].show(t, index=index)

        if op != "All" and not sw and not summ.empty:
            t = summ.T
            t.index.name = "Item"
            self.tabs["Summary"].show(t)
        else:
            put("Summary", pd.concat([summ, engine.total_selected(full, s, days=self.df["Date"].nunique())])
                if not summ.empty else summ)
        if not full_all.empty:
            sc_cols = ["Working days", "Alerts handled", "Customer called %", "Send with signal alert",
                       "On-time send %"] + [c for c in full_all.columns if c.startswith("Score: ")] + ["OVERALL SCORE", "Rank"]
            put("Score", full_all[sc_cols].sort_values("OVERALL SCORE", ascending=False))
        else:
            put("Score", None)
        d = self.df
        put("Signal types", engine.signal_table(d, s))
        put("Send RT by category", engine.category_table(d))
        put("Send RT by team", engine.team_table(d, s))
        put("Signal-alert send by team", engine.team_table(d, s, "Signal alert"))
        put("Send delay", engine.delay_bucket_table(d, thr))
        self.tabs["Delayed send list"].show(engine.delayed_list(d, thr), index=False)
        put("Problem solving", engine.outcome_table(d))
        put("Busy hours", engine.hourly_table(d))
        self.tabs["Records"].show(engine.records(d), index=False)
        self.tabs["No-time sends check"].show(engine.notime_table(d))
        self.nb.tab(self.tabs["Delayed send list"], text=f"Delayed send list (> {thr} min)")

        k = self.kpi_labels
        if full.empty:
            for l in k.values():
                l.config(text="-")
        else:
            dsum = d.loc[d["CountedSA"], "SendDelay"]
            sig_all = d[d["SignalType"].isin(s["signals"]) & ~d["IsPatrol"]]
            k["Alerts handled"].config(text=f"{int(full['Alerts handled'].sum()):,}")
            k["Customer called %"].config(text=f"{sig_all['Called'].mean() * 100:.1f}%" if len(sig_all) else "-")
            k["Send with signal alert"].config(text=f"{int(full['Send with signal alert'].sum()):,}")
            k["RT sends counted"].config(text=f"{int(full['RT sends counted'].sum()):,}")
            k["Average delay (min)"].config(text=f"{dsum.mean():.2f}" if dsum.notna().any() else "-")
            k["Total delay (min)"].config(text=f"{dsum.sum():,.0f}" if dsum.notna().any() else "-")
            k["Delayed sends"].config(text=f"{int((dsum > thr).sum()):,}  (> {thr} min)")
            k["Overall score"].config(text=f"{full['OVERALL SCORE'].iloc[0]:.1f}  (#{full['Rank'].iloc[0]})"
                                      if op != "All" else f"avg {full['OVERALL SCORE'].mean():.1f}")
        factor = engine.month_factor(a, b)
        gt = engine.grade_table(full_all, s, factor)
        if op != "All" and not gt.empty:
            gt = gt[gt["Operator"] == op]
        self.tabs["Grade"].set_data(gt, engine.grade_ranges_text(s, factor),
                                    f"Operator grade  {a} to {b}  ({factor:g} month{'s' if factor != 1 else ''})  -  "
                                    f"Signals: {', '.join(s['signals'])}  |  Delay limit {thr} min")
        self.full, self.full_all = full, full_all
        self.period, self.cur_op = period, op
        self._swap = sw
        ov = summ.copy()
        if op == "All" and not summ.empty:
            ov = pd.concat([summ, engine.total_selected(full, s, "TOTAL", d["Date"].nunique())])
        self.overall_sel = ov
        for t in self.ptabs.values():
            t.clear()
        self._tab_changed()
        self.draw_chart()

    def _tab_changed(self, _=None):
        try:
            w = self.nametowidget(self.nb.select())
        except Exception:
            return
        if isinstance(w, PeriodTab) and w.report is None and getattr(self, "period", None) is not None:
            self._fill_period(w)

    def _fill_period(self, tab):
        if getattr(self, "period", None) is None:
            return
        self.config(cursor="watch")
        self.update_idletasks()
        try:
            rep = engine.period_report(self.period, self.settings, tab.level, self.cur_op)
        finally:
            self.config(cursor="")
        tab.set_data(rep, self.overall_sel)

    # ------------------------------------------------------------------ charts
    def draw_chart(self):
        self.fig.clear()
        if self.df is None or self.df.empty or self.full.empty:
            self.canvas.draw()
            return
        ax = self.fig.add_subplot(111)
        name = self.chart_var.get()
        s, d, f = self.settings, self.df, self.full
        thr = s["threshold"]

        def barh(series, title, xlabel, color=COLORS[0], fmt="{:,.0f}"):
            series = series.sort_values()
            bars = ax.barh(series.index.astype(str), series.values, color=color)
            for b_, v in zip(bars, series.values):
                ax.text(b_.get_width(), b_.get_y() + b_.get_height() / 2, " " + fmt.format(v), va="center", fontsize=8)
            ax.set_title(title, loc="left", fontsize=12, fontweight="bold")
            ax.set_xlabel(xlabel)

        def stacked(t, title, xlabel):
            if t is None or t.empty:
                ax.text(0.5, 0.5, "No data", ha="center")
                return
            t = t.drop(index="TOTAL", errors="ignore").drop(columns="TOTAL", errors="ignore")
            t = t.loc[t.sum(axis=1).sort_values().index]
            left = None
            for i, c in enumerate(t.columns):
                ax.barh(t.index.astype(str), t[c].values, left=left, label=str(c), color=COLORS[i % len(COLORS)])
                left = t[c].values if left is None else left + t[c].values
            ax.legend(fontsize=8, loc="lower right")
            ax.set_title(title, loc="left", fontsize=12, fontweight="bold")
            ax.set_xlabel(xlabel)

        try:
            if name == CHARTS[0]:
                barh(f["Alerts handled"], "Alerts handled (selected signals)", "alerts")
            elif name == CHARTS[1]:
                stacked(engine.signal_table(d, s), "Alerts by signal type", "alerts")
            elif name == CHARTS[2]:
                barh(f["Customer called %"], "Customer called %", "%", COLORS[2], "{:.1f}%")
            elif name == CHARTS[3]:
                stacked(engine.category_table(d), "Send RT by category", "sends")
            elif name == CHARTS[4]:
                stacked(engine.team_table(d, s, "Signal alert"), "Send with signal alert by team", "sends")
            elif name == CHARTS[5]:
                barh(f["Average delay (min)"], "Average delay to send RT after alert", "minutes", COLORS[1], "{:.2f}")
            elif name == CHARTS[6]:
                barh(f["Total delay (min)"], "Total delay to send RT (sum of minutes)", "minutes", COLORS[1])
            elif name == CHARTS[7]:
                barh(f["Delayed sends"], f"Delayed sends (later than {thr} min)", "sends", COLORS[3])
            elif name == CHARTS[8]:
                stacked(engine.delay_bucket_table(d, thr), "Send delay distribution", "sends")
            elif name == CHARTS[9]:
                t = engine.monthly_table(d, "alerts").drop(index="TOTAL", errors="ignore").drop(columns="TOTAL", errors="ignore")
                for i, (o, row) in enumerate(t.iterrows()):
                    ax.plot(row.index, row.values, marker="o", label=o, color=COLORS[i % len(COLORS)],
                            linestyle="-" if i < len(COLORS) else "--")
                ax.legend(fontsize=7, ncol=2)
                ax.set_title("Alerts handled per month", loc="left", fontsize=12, fontweight="bold")
            elif name == CHARTS[10]:
                t = engine.hourly_table(d)
                tot = t.loc["TOTAL"].drop("TOTAL")
                ax.bar(tot.index, tot.values, color=COLORS[0])
                ax.set_title("Busy hours - alerts by hour of day", loc="left", fontsize=12, fontweight="bold")
                ax.tick_params(axis="x", labelsize=7)
            elif name == CHARTS[11]:
                barh(self.full_all["OVERALL SCORE"], "Overall score (all operators, same period)", "score", COLORS[2], "{:.1f}")
            elif name == CHARTS[12]:
                cols = [c for c in f.columns if c.startswith("Score: ")]
                f[cols].plot(kind="barh", ax=ax, color=COLORS[:len(cols)], width=0.8)
                ax.set_title("Score parts (0-100)", loc="left", fontsize=12, fontweight="bold")
                ax.legend(fontsize=8)
            elif name in CHARTS[13:16]:
                lvl = "daily" if "Daily" in name else "weekly"
                rep = engine.period_report(self.period, s, lvl, "All")
                tot = rep[rep["Operator"] == "TOTAL"] if not rep.empty else rep
                if tot.empty:
                    ax.text(0.5, 0.5, "No data", ha="center")
                else:
                    x = range(len(tot))
                    if "delayed" in name:
                        dcol = [c for c in tot.columns if c.startswith("Delayed sends")]
                        if dcol:
                            ax.bar(x, tot[dcol[0]], color=COLORS[3], label=dcol[0])
                    else:
                        ax.plot(x, tot["Alerts handled"], marker="o", color=COLORS[0], label="Alerts handled")
                        if "Send with signal alert" in tot:
                            ax.plot(x, tot["Send with signal alert"], marker="o", color=COLORS[1], label="Send with signal alert")
                    ax.set_xticks(list(x))
                    ax.set_xticklabels([p.split(" (")[0] if lvl == "daily" else p.split(" (")[0] + "\n" + p.split("(")[1][:-1]
                                        for p in tot["Period"]], fontsize=7, rotation=90 if lvl == "daily" else 0)
                    ax.legend(fontsize=8)
                    ax.set_title(name, loc="left", fontsize=12, fontweight="bold")
            ax.spines[["top", "right"]].set_visible(False)
            ax.grid(axis="x", color="#E5E5E5")
            ax.set_axisbelow(True)
        except Exception as e:
            ax.text(0.5, 0.5, f"Cannot draw chart: {e}", ha="center")
        self.fig.tight_layout()
        self.canvas.draw()

    def save_chart(self):
        p = filedialog.asksaveasfilename(defaultextension=".png", filetypes=[("PNG", "*.png")])
        if p:
            self.fig.savefig(p, dpi=150)

    # ------------------------------------------------------------------ export
    def export(self):
        if self.df_set is None:
            messagebox.showwarning("Export", "Load data first.")
            return
        cur = self.current()
        if not cur:
            return
        self._thr_changed()
        a, b, op = cur
        name = f"Operator_Evaluation_{a}_to_{b}_{op.replace('.', '').replace(' ', '')}.xlsx"
        p = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile=name,
                                         filetypes=[("Excel", "*.xlsx")])
        if not p:
            return
        try:
            period = engine.filter_df(self.df_set, a, b, "All")
            export_excel.export(p, period, a, b, op, self.settings, self.sheet_used, self.prof_var.get())
            if messagebox.askyesno("Export", f"Saved:\n{p}\n\nOpen the file now?"):
                if sys.platform == "win32":
                    os.startfile(p)
        except PermissionError:
            messagebox.showerror("Export", "Cannot save - the file is open in Excel. Close it and try again.")
        except Exception as e:
            messagebox.showerror("Export", f"Error: {e}")


CHARTS = [
    "Alerts handled",
    "Alerts by signal type",
    "Customer called %",
    "Send RT by category (signal alert / patrol / other)",
    "Send with signal alert by team (RT / GPA / RSJS / Solid)",
    "Average delay to send RT (min)",
    "Total delay to send RT (min)",
    "Delayed sends (over limit)",
    "Send delay distribution",
    "Monthly trend - alerts handled",
    "Busy hours (hour of day)",
    "Overall score (all operators)",
    "Score parts",
    "Weekly report - alerts & sends (team total)",
    "Weekly report - delayed sends (team total)",
    "Daily report - alerts & sends (team total)",
]

HELP_TEXT = """WHAT EACH NUMBER MEANS  (data from sheet OP_RT_IT Report)

BOSS DEFAULT PROFILE
  Signals: Intruder, Fire, Emergency, IP Line Break  |  Teams: ESS_RT, GPA, RSJS, Solid
  Only alerts where customer was called  |  Send RT counted: Signal alert only  |  Delayed send > 5 min
  Change anything with the Settings... button, then 'Save as profile...' to keep it.

Operator                 = column 'Requester Name'
Alerts handled           = records of the selected signal types (and customer called, if that option is on)
Alerts received          = all records of the selected signal types (called or not)
Customer called          = 
                           'Contact Person' filled, OR 'Detail Problem' shows the operator reached someone
Customer called %        = called alerts / alerts received

SEND RT - every send gets ONE category
  1. Signal alert  = real alarm signal (Intruder, Fire, Emergency, IP Line Break, Power Down, Gas)
                     WITH despatch time or arrival time
  2. Patrol        = Signal Alert = Patrol Customer
  3. Other reason  = Recover, Operation check, Other, blank signal, or a send with NO despatch
                     and NO arrival time (setting can change this to follow the signal type)
  Only the categories and teams ticked in Settings are counted. The 'No-time sends check' tab shows
  how each signal type was classified.
RT sends counted         = sum of 'Number of Sent' for counted sends (more than 5 = typing mistake, counted as 5)
Send with signal alert   = Response Team sent for a selected signal alert
Send rate on alerts %    = signal-alert sends / alerts handled

DELAYED SEND RT  ('Time (Delayed send RT)' column is empty, so the program calculates it)
  Delay (min)            = '1st send RT Despatch Time' - 'Time Signal Alert'
  Option 1: Delayed sends = sends where delay is MORE than the limit you choose
  Option 2: Total delay (sum of minutes) and Average delay
  Sends with despatch time = signal-alert sends that have both times (only these can be measured)
  Delays more than 4 hours are treated as typing mistakes and not counted.

GRADE TAB (simple A-D, like the Response team sheet)
  Signal alerts handled: A 300+, B 200-299, C 100-199, D below 100 (per month)
  Send during signal alert: A 100+, B 60-99, C 30-59, D below 30 (per month)
  Send <= delay limit vs > delay limit: on-time % A 95+, B 90-94, C 80-89, D below 80
  '-' = fewer than 10 sends with despatch time. Final: A=4 B=3 C=2 D=1, average:
  A 3.5+, B 2.5+, C 1.5+, D below 1.5. Count ranges x months selected (Oct-Nov = x2).
  Change the ranges in Settings > Grade ranges.

DAILY / WEEKLY / MONTHLY REPORT TABS
  Every metric for each day, week or month, for each operator + a TOTAL row for the team.
  Weeks restart every month: W1 = 1-7, W2 = 8-14, W3 = 15-21, W4 = 22-28, W5 = 29 to end of month.
  'One metric by period' = operators (rows) x days/weeks/months (columns) + WHOLE RANGE column.
  TOTAL rows: counts are added up; % and averages are recalculated from the totals (not averaged).
  Rank and score are compared inside each period.

OTHER METRICS (tick them in Settings > Metrics to show)
  Arrive > 25 min, Solved without RT, Customer verified, Checked by CCTV, Passed to IT team,
  Detail filled %, Wrong time entries ...
Operator names are cleaned (e.g. 'Mr.Ratik' = 'Mr. Ratik')."""


if __name__ == "__main__":
    App().mainloop()
