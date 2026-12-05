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
            if c == cols[0]:
                longest = d[c].astype(str).str.len().max() if len(d) else 10
                w = max(w, min(420, int(longest) * 7 + 16), 130)
            self.tree.column(c, width=w, anchor="w" if c == cols[0] else "e", stretch=False)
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
            tag = "total" if str(row[0]).startswith("TOTAL") else ("odd" if i % 2 else "")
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
        self.df_all = None
        self.df = None
        self.sheet_used = ""
        self.weights = dict(self.cfg.get("weights", engine.DEFAULT_WEIGHTS))
        self._build()
        if self.cfg.get("last_file") and os.path.exists(self.cfg["last_file"]):
            self.file_var.set(self.cfg["last_file"])
            self.refresh_sheets()

    # ------------------------------------------------------------------ UI
    def _build(self):
        top = ttk.LabelFrame(self, text=" 1. Daily report file ")
        top.pack(fill="x", padx=8, pady=(8, 4))
        self.file_var = tk.StringVar()
        ttk.Entry(top, textvariable=self.file_var, width=90).grid(row=0, column=0, padx=5, pady=5, sticky="ew")
        ttk.Button(top, text="Browse...", command=self.browse).grid(row=0, column=1, padx=3)
        ttk.Label(top, text="Sheet:").grid(row=0, column=2, padx=(10, 2))
        self.sheet_var = tk.StringVar()
        self.sheet_cb = ttk.Combobox(top, textvariable=self.sheet_var, width=30, state="readonly")
        self.sheet_cb.grid(row=0, column=3, padx=3)
        ttk.Button(top, text="Load data", style="Big.TButton", command=self.load).grid(row=0, column=4, padx=6)
        self.status = ttk.Label(top, text="Select the daily report file (.xlsb / .xlsx) and press Load data.",
                                foreground="#595959")
        self.status.grid(row=1, column=0, columnspan=5, sticky="w", padx=5, pady=(0, 4))
        top.columnconfigure(0, weight=1)

        flt = ttk.LabelFrame(self, text=" 2. Filter ")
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
        self.thr_var = tk.IntVar(value=int(self.cfg.get("threshold", 5)))
        ttk.Spinbox(r1, from_=0, to=120, textvariable=self.thr_var, width=5).pack(side="left", padx=2)
        ttk.Label(r1, text="min  (Despatch time - Signal alert time)").pack(side="left", padx=(0, 20))
        self.swap_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(r1, text="Swap rows / columns", variable=self.swap_var,
                        command=self.apply).pack(side="left")

        bf = ttk.Frame(flt)
        bf.grid(row=0, column=6, rowspan=2, padx=10, sticky="e")
        ttk.Button(bf, text="Show result", style="Big.TButton", command=self.apply).pack(fill="x", pady=1)
        ttk.Button(bf, text="Score weights...", command=self.edit_weights).pack(fill="x", pady=1)
        ttk.Button(bf, text="Export to Excel", command=self.export).pack(fill="x", pady=1)
        flt.columnconfigure(5, weight=1)

        # ---------------- KPI cards
        self.kpi = ttk.Frame(self)
        self.kpi.pack(fill="x", padx=8, pady=2)
        self.kpi_labels = {}
        for i, name in enumerate(["Signal alerts", "Total RT sends", "Send during alert", "Average delay (min)",
                                  "Delayed sends", "Arrive > 25 min", "Passed to IT", "Overall score"]):
            f = tk.Frame(self.kpi, bg="#F2F5FA", bd=0, highlightthickness=1, highlightbackground="#D0D7E2")
            f.grid(row=0, column=i, padx=3, sticky="ew")
            self.kpi.columnconfigure(i, weight=1)
            tk.Label(f, text=name, bg="#F2F5FA", fg="#595959", font=("Segoe UI", 8)).pack(anchor="w", padx=6, pady=(3, 0))
            lab = tk.Label(f, text="-", bg="#F2F5FA", fg="#1F3864", font=("Segoe UI", 15, "bold"))
            lab.pack(anchor="w", padx=6, pady=(0, 3))
            self.kpi_labels[name] = lab

        # ---------------- tabs
        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=8, pady=(4, 8))
        self.tabs = {}
        for name in ["Summary", "Score", "Signal types", "RT sends by team", "Send during alert",
                     "Send delay", "Delayed send list", "Problem solving", "Monthly", "Busy hours",
                     "Daily", "Records"]:
            t = Table(self.nb)
            self.nb.add(t, text=name)
            self.tabs[name] = t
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

    # ------------------------------------------------------------------ actions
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
        self.apply()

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
        try:
            thr = max(0, int(self.thr_var.get()))
        except Exception:
            thr = 5
        return a, b, self.op_var.get() or "All", thr

    def apply(self):
        if self.df_all is None:
            return
        cur = self.current()
        if not cur:
            return
        a, b, op, thr = cur
        self.cfg["threshold"] = thr
        save_cfg(self.cfg)
        # score is always compared against all operators in the same period
        period = engine.filter_df(self.df_all, a, b, "All")
        self.df = engine.filter_df(period, None, None, op)
        summ_all = engine.summary(period, thr, self.weights)
        summ = summ_all.loc[[op]] if op != "All" and op in summ_all.index else summ_all
        sw = self.swap_var.get()

        def put(name, t, index=True):
            if sw and t is not None and not t.empty and index:
                t = t.T
                t.index.name = "Item"
            self.tabs[name].show(t, index=index)

        full = pd.concat([summ, engine.total_row(summ)]) if not summ.empty else summ
        # default view: Summary shown with metrics as rows when one operator chosen
        if op != "All" and not sw and not full.empty:
            t = summ.T
            t.index.name = "Item"
            self.tabs["Summary"].show(t)
        else:
            put("Summary", full)
        sc_cols = ["Working days", "Signal alerts handled", "Send during signal alert", "On-time send %",
                   "Score: Workload", "Score: Send speed", "Score: Problem solving", "Score: Report quality",
                   "OVERALL SCORE", "Rank"]
        put("Score", summ_all[sc_cols].sort_values("OVERALL SCORE", ascending=False) if not summ_all.empty else None)
        d = self.df
        put("Signal types", engine.signal_table(d))
        put("RT sends by team", engine.team_table(d))
        put("Send during alert", engine.team_table(d, True))
        put("Send delay", engine.delay_bucket_table(d, thr))
        self.tabs["Delayed send list"].show(engine.delayed_list(d, thr), index=False)
        put("Problem solving", engine.outcome_table(d))
        mt = engine.monthly_table(d, "IsSignal")
        put("Monthly", mt)
        put("Busy hours", engine.hourly_table(d))
        self.tabs["Daily"].show(engine.daily_table(d), index=False)
        self.tabs["Records"].show(engine.records(d), index=False)
        self.nb.tab(self.tabs["Delayed send list"], text=f"Delayed send list (> {thr} min)")

        # KPI cards
        k = self.kpi_labels
        if summ.empty:
            for l in k.values():
                l.config(text="-")
        else:
            delayed_col = [c for c in summ.columns if c.startswith("Delayed sends")][0]
            dsum = d.loc[d["SentDuringAlert"], "SendDelay"]
            k["Signal alerts"].config(text=f"{int(summ['Signal alerts handled'].sum()):,}")
            k["Total RT sends"].config(text=f"{int(summ['Total RT sends'].sum()):,}")
            k["Send during alert"].config(text=f"{int(summ['Send during signal alert'].sum()):,}")
            k["Average delay (min)"].config(text=f"{dsum.mean():.2f}" if dsum.notna().any() else "-")
            k["Delayed sends"].config(text=f"{int(summ[delayed_col].sum()):,}")
            k["Arrive > 25 min"].config(text=f"{int(summ['Arrive > 25 min'].sum()):,}")
            k["Passed to IT"].config(text=f"{int(summ['Passed to IT team'].sum()):,}")
            k["Overall score"].config(text=f"{summ['OVERALL SCORE'].iloc[0]:.1f}  (#{summ['Rank'].iloc[0]})"
                                      if op != "All" else f"avg {summ['OVERALL SCORE'].mean():.1f}")
        self.summ, self.summ_all = summ, summ_all
        self.draw_chart()

    # ------------------------------------------------------------------ charts
    def draw_chart(self):
        self.fig.clear()
        if self.df is None or self.df.empty:
            self.canvas.draw()
            return
        ax = self.fig.add_subplot(111)
        name = self.chart_var.get()
        s = self.summ_all if name in ("Overall score (all operators)",) else self.summ
        d = self.df
        thr = self.current()[3]

        def barh(series, title, xlabel, color=COLORS[0], fmt="{:,.0f}"):
            series = series.sort_values()
            bars = ax.barh(series.index.astype(str), series.values, color=color)
            for b_, v in zip(bars, series.values):
                ax.text(b_.get_width(), b_.get_y() + b_.get_height() / 2, " " + fmt.format(v), va="center", fontsize=8)
            ax.set_title(title, loc="left", fontsize=12, fontweight="bold")
            ax.set_xlabel(xlabel)

        def stacked(t, title, xlabel):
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
                barh(s["Signal alerts handled"], "Signal alerts handled", "records")
            elif name == CHARTS[1]:
                stacked(engine.signal_table(d).drop(columns=["Patrol Customer"], errors="ignore"),
                        "Signal alerts by type", "records")
            elif name == CHARTS[2]:
                stacked(engine.team_table(d), "All Response Team sends by team", "sends")
            elif name == CHARTS[3]:
                stacked(engine.team_table(d, True), "Send during signal alert by team", "sends")
            elif name == CHARTS[4]:
                barh(s["Average delay (min)"], "Average delay to send RT after alert", "minutes", COLORS[1], "{:.2f}")
            elif name == CHARTS[5]:
                col = [c for c in s.columns if c.startswith("Delayed sends")][0]
                barh(s[col], f"Delayed sends (later than {thr} min)", "sends", COLORS[3])
            elif name == CHARTS[6]:
                stacked(engine.delay_bucket_table(d, thr), "Send delay distribution", "sends")
            elif name == CHARTS[7]:
                t = s[["Customer verified", "Checked by CCTV", "Passed to IT team"]]
                stacked(t, "Problem solving with customer", "cases")
            elif name == CHARTS[8]:
                t = engine.monthly_table(d, "IsSignal").drop(index="TOTAL", errors="ignore").drop(columns="TOTAL", errors="ignore")
                for i, (op, row) in enumerate(t.iterrows()):
                    ax.plot(row.index, row.values, marker="o", label=op, color=COLORS[i % len(COLORS)],
                            linestyle="-" if i < len(COLORS) else "--")
                ax.legend(fontsize=7, ncol=2)
                ax.set_title("Signal alerts per month", loc="left", fontsize=12, fontweight="bold")
            elif name == CHARTS[9]:
                t = engine.hourly_table(d)
                tot = t.loc["TOTAL"].drop("TOTAL")
                ax.bar(tot.index, tot.values, color=COLORS[0])
                ax.set_title("Busy hours - signal alerts by hour of day", loc="left", fontsize=12, fontweight="bold")
                ax.tick_params(axis="x", labelsize=7)
            elif name == CHARTS[10]:
                barh(self.summ_all["OVERALL SCORE"], "Overall score (all operators, same period)", "score", COLORS[2], "{:.1f}")
            elif name == CHARTS[11]:
                t = s[["Score: Workload", "Score: Send speed", "Score: Problem solving", "Score: Report quality"]]
                t.plot(kind="barh", ax=ax, color=COLORS[:4], width=0.8)
                ax.set_title("Score parts (0-100)", loc="left", fontsize=12, fontweight="bold")
                ax.legend(fontsize=8)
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

    # ------------------------------------------------------------------ weights / export
    def edit_weights(self):
        win = tk.Toplevel(self)
        win.title("Score weights (%)")
        win.transient(self)
        vars_ = {}
        for i, (k, v) in enumerate(self.weights.items()):
            ttk.Label(win, text=k).grid(row=i, column=0, padx=10, pady=4, sticky="w")
            vars_[k] = tk.IntVar(value=v)
            ttk.Spinbox(win, from_=0, to=100, textvariable=vars_[k], width=6).grid(row=i, column=1, padx=10)
        ttk.Label(win, text="Total does not need to be 100 - it is scaled automatically.",
                  foreground="#595959").grid(row=10, column=0, columnspan=2, padx=10)

        def ok():
            try:
                self.weights = {k: int(v.get()) for k, v in vars_.items()}
            except Exception:
                return
            self.cfg["weights"] = self.weights
            save_cfg(self.cfg)
            win.destroy()
            self.apply()

        def reset():
            for k, v in engine.DEFAULT_WEIGHTS.items():
                vars_[k].set(v)
        ttk.Button(win, text="Reset", command=reset).grid(row=11, column=0, pady=8)
        ttk.Button(win, text="OK", command=ok).grid(row=11, column=1, pady=8)

    def export(self):
        if self.df_all is None:
            messagebox.showwarning("Export", "Load data first.")
            return
        a, b, op, thr = self.current()
        name = f"Operator_Evaluation_{a}_to_{b}_{op.replace('.', '').replace(' ', '')}.xlsx"
        p = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile=name,
                                         filetypes=[("Excel", "*.xlsx")])
        if not p:
            return
        try:
            period = engine.filter_df(self.df_all, a, b, "All")
            d = engine.filter_df(period, None, None, op)
            # export: summary always for chosen operator(s); score compared within period
            export_excel.export(p, self.df_all, d if op != "All" else period, a, b, op, thr, self.weights,
                                self.sheet_used)
            if messagebox.askyesno("Export", f"Saved:\n{p}\n\nOpen the file now?"):
                os.startfile(p) if sys.platform == "win32" else None
        except PermissionError:
            messagebox.showerror("Export", "Cannot save - the file is open in Excel. Close it and try again.")
        except Exception as e:
            messagebox.showerror("Export", f"Error: {e}")


CHARTS = [
    "Signal alerts handled",
    "Signal alerts by type",
    "All RT sends by team (RT / GPA / Solid / CESS / RSJS)",
    "Send during signal alert by team",
    "Average delay to send RT (min)",
    "Delayed sends (over limit)",
    "Send delay distribution",
    "Problem solving with customer",
    "Monthly trend - signal alerts",
    "Busy hours (hour of day)",
    "Overall score (all operators)",
    "Score parts",
]

HELP_TEXT = """WHAT EACH NUMBER MEANS  (data from sheet OP_RT_IT Report)

Operator               = column 'Requester Name'
Signal alerts handled  = records with Signal Alert (Intruder, Fire, Power Down, Emergency, Gas, IP Line Break,
                         Recover, Other ...). 'Patrol Customer' is NOT counted as a signal alert.
Total alert count      = sum of column 'Total Alert' (how many times the alarm came in)
Patrol records         = records with Signal Alert = Patrol Customer
Total RT sends         = sum of 'Number of Sent' where a Respond_Team is filled
                         (ESS_RT, ESS-GPA Siem Reap, Solid Security SHV, CESS, RSJS)
Send during signal alert = Response Team sent for a signal alert (not patrol)
2nd send               = Number of Sent is 2 or more for the same case (more than 5 is treated as 5 = typing mistake)
Send rate on alerts %  = Send during signal alert / Signal alerts handled

SEND DELAY  (column 'Time (Delayed send RT)' is empty in the report, so the program calculates it)
Delay (min)            = '1st send RT Despatch Time' - 'Time Signal Alert'
Average delay          = average of all delays (option 2: just total and average)
Total delay            = sum of all delay minutes
Delayed sends          = number of sends where delay is MORE than the limit you choose (option 1)
Sends with despatch time = sends that have both times filled (only these can be measured)
Avg time alert->arrive = column 'TIME TO ACTION FROM ALERT'
Arrive > 25 min        = TIME TO ACTION FROM ALERT more than 25 min; '> 25 min with reason' = Reason >25min filled

PROBLEM SOLVING WITH CUSTOMER  (from column 'Detail Problem')
Solved without RT      = signal alert closed without sending Response Team
Customer verified      = Detail says customer mistake / disarm late / opened door / armed system ...
Checked by CCTV        = Detail mentions CCTV / camera
Passed to IT team      = 'Pass To' = IT Team ;  IT case done = IT Status = Done
Detail filled %        = signal alerts where Detail Problem is written

DATA QUALITY
Wrong time entries     = Time Signal Alert typed in a wrong format (e.g. 1430 or a name typed in the time column)
Delays more than 4 hours are treated as typing mistakes and not counted.
Operator names are cleaned (e.g. 'Mr.Ratik' = 'Mr. Ratik')."""


if __name__ == "__main__":
    App().mainloop()
