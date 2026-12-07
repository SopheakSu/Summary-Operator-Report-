"""export_excel.py - save the evaluation result as a formatted Excel file with charts."""
import datetime as dt
import pandas as pd
import engine


def _write(ws_name, df, writer, fmt, title, index=True, note=None):
    if df is None or df.empty:
        df = pd.DataFrame({"Info": ["No data for this filter"]})
        index = False
    start = 3 if note else 2
    df.to_excel(writer, sheet_name=ws_name, startrow=start, index=index)
    ws = writer.sheets[ws_name]
    ws.write(0, 0, title, fmt["title"])
    if note:
        ws.write(1, 0, note, fmt["note"])
    ncols = len(df.columns) + (1 if index else 0)
    # header style
    hdr = ([df.index.name or ""] if index else []) + [str(c) for c in df.columns]
    for j, h in enumerate(hdr):
        ws.write(start, j, h, fmt["hdr"])
    ws.set_row(start, 42)
    ws.set_column(0, 0, 22 if index else 12)
    ws.set_column(1, ncols - 1, 13)
    ws.freeze_panes(start + 1, 1 if index else 0)
    # bold TOTAL rows
    if index:
        for i, idx in enumerate(df.index):
            if str(idx).upper().startswith("TOTAL"):
                ws.set_row(start + 1 + i, None, fmt["bold"])
    ws.autofilter(start, 0, start + len(df), ncols - 1)
    return ws, start



def _write_period(ws_name, rep, writer, fmt, title, note):
    """Long report: bold TOTAL rows, blank line feel by shading each period block."""
    ws, start = _write(ws_name, rep, writer, fmt, title, index=False, note=note)
    if rep is None or rep.empty:
        return
    ws.set_column(0, 0, 24)
    ws.set_column(1, 1, 16)
    ops = list(rep["Operator"])
    for i, o in enumerate(ops):
        if o == "TOTAL":
            ws.set_row(start + 1 + i, None, fmt["bold"])
    ws.freeze_panes(start + 1, 2)


def _write_blocks(ws_name, rep, overall, writer, fmt, title, note):
    """One small table per metric: operators (rows) x periods (columns)."""
    ws = writer.book.add_worksheet(ws_name)
    writer.sheets[ws_name] = ws
    ws.write(0, 0, title, fmt["title"])
    ws.write(1, 0, note, fmt["note"])
    if rep is None or rep.empty:
        ws.write(3, 0, "No data for this filter")
        return
    ws.set_column(0, 0, 24)
    mets = [c for c in rep.columns if c not in ("Period", "Operator")]
    r = 3
    for m in mets:
        ov = overall[m] if overall is not None and m in overall else None
        p = engine.period_pivot(rep, m, ov)
        if p.empty:
            continue
        ws.write(r, 0, m, fmt["block"])
        r += 1
        ws.write(r, 0, "Operator", fmt["hdr"])
        for j, c in enumerate(p.columns, start=1):
            ws.write(r, j, str(c), fmt["hdr"])
        ws.set_row(r, 32)
        for i, (idx, row) in enumerate(p.iterrows(), start=1):
            f = fmt["bold"] if str(idx) == "TOTAL" else None
            ws.write(r + i, 0, idx, f)
            for j, v in enumerate(row, start=1):
                if pd.isna(v):
                    ws.write_blank(r + i, j, None, f)
                else:
                    ws.write_number(r + i, j, float(v), f)
        r += len(p) + 3
    ncol = rep["Period"].nunique() + 1
    ws.set_column(1, ncol, 13)
    ws.freeze_panes(3, 1)


def export(path, period, date_from, date_to, operator, s, sheet_name, profile=""):
    """period = data with settings applied, filtered by date (all operators)."""
    thr = s["threshold"]
    d = period if operator == "All" else period[period["Operator"] == operator]
    full_all = engine.summary_full(period, s)
    full = full_all.loc[[operator]] if operator != "All" and operator in full_all.index else full_all
    summ = engine.select_metrics(full, s)
    with pd.ExcelWriter(path, engine="xlsxwriter") as writer:
        wb = writer.book
        fmt = {
            "title": wb.add_format({"bold": True, "font_size": 14, "font_color": "#1F3864"}),
            "note": wb.add_format({"italic": True, "font_color": "#595959"}),
            "hdr": wb.add_format({"bold": True, "bg_color": "#1F3864", "font_color": "white", "text_wrap": True,
                                  "valign": "vcenter", "align": "center", "border": 1}),
            "bold": wb.add_format({"bold": True, "bg_color": "#DDEBF7"}),
            "label": wb.add_format({"bold": True}),
            "block": wb.add_format({"bold": True, "font_size": 12, "font_color": "#1F3864", "bottom": 2}),
        }

        info = wb.add_worksheet("Info")
        writer.sheets["Info"] = info
        info.write(0, 0, "OPERATOR EVALUATION REPORT", fmt["title"])
        rows = [("Source sheet", sheet_name), ("Profile", profile),
                ("Date from", str(date_from)), ("Date to", str(date_to)), ("Operator", operator),
                ("Signal types evaluated", ", ".join(s["signals"])),
                ("Response teams counted", ", ".join(s["teams"])),
                ("Customer called only", "Yes" if s["require_call"] else "No"),
                ("Send RT categories counted", ", ".join(s["send_cats"])),
                ("Sends without despatch & arrival time", "Patrol or Other reason" if s["notime_rule"] == "patrol_or_other"
                 else "Follow signal type"),
                ("Delayed send = despatch later than (min)", thr),
                ("Score weights", ", ".join(f"{k} {v}" for k, v in s["weights"].items() if v > 0)),
                ("Created", dt.datetime.now().strftime("%Y-%m-%d %H:%M"))]
        for i, (a, b) in enumerate(rows):
            info.write(i + 2, 0, a, fmt["label"])
            info.write(i + 2, 1, b)
        info.set_column(0, 0, 42)
        info.set_column(1, 1, 70)
        for i, line in enumerate(engine.SCORE_HELP.splitlines()):
            info.write(len(rows) + 4 + i, 0, line)

        if summ.empty:
            _write("Summary", None, writer, fmt, "No data")
            return path
        fullt = pd.concat([summ, engine.total_selected(full, s, days=d["Date"].nunique())])
        fullt.index.name = "Operator"
        _write("Summary", fullt, writer, fmt, "Summary by operator",
               note=engine.settings_text(s))
        # ---------- daily / weekly / monthly reports
        overall = fullt.rename(index={fullt.index[-1]: "TOTAL"}) if operator == "All" else fullt
        note = engine.settings_text(s)
        for lvl, nm in [("daily", "Daily"), ("weekly", "Weekly"), ("monthly", "Monthly")]:
            rep = engine.period_report(period, s, lvl, operator)
            extra = "  |  Weeks: 1-7, 8-14, 15-21, 22-28, 29-end of month" if lvl == "weekly" else ""
            _write_period(f"{nm} report", rep, writer, fmt,
                          f"{nm} report - every {lvl[:-2] if lvl != 'daily' else 'day'}, each operator + team TOTAL",
                          note + extra)
            _write_blocks(f"{nm} by metric", rep, overall, writer, fmt,
                          f"{nm} report by metric (operators x {'days' if lvl == 'daily' else lvl[:-2] + 's'})",
                          note + extra)
        sc_cols = ["Working days", "Alerts handled", "Customer called %", "Send with signal alert",
                   "On-time send %"] + [c for c in full_all.columns if c.startswith("Score: ")] + ["OVERALL SCORE", "Rank"]
        sc = full_all[sc_cols].sort_values("OVERALL SCORE", ascending=False)
        ws, st = _write("Score", sc, writer, fmt, "Overall score and rank (all operators, same period)",
                        note="Weights: " + ", ".join(f"{k} {v}" for k, v in s["weights"].items() if v > 0))
        ws.conditional_format(st + 1, len(sc_cols) - 1, st + len(sc), len(sc_cols) - 1,
                              {"type": "data_bar", "bar_color": "#5B9BD5"})

        tables = [
            ("Signal types", engine.signal_table(d, s), "Alerts handled by signal type"),
            ("Send by category", engine.category_table(d), "Send RT by category (signal alert / patrol / other reason)"),
            ("Send by team", engine.team_table(d, s), "All counted Send RT by team"),
            ("Signal-alert send by team", engine.team_table(d, s, "Signal alert"), "Send with signal alert by team"),
            ("Send delay", engine.delay_bucket_table(d, thr), "How fast operator sent RT after signal alert"),
            ("Problem solving", engine.outcome_table(d), "How alerts were handled / closed (from Detail Problem)"),
            ("Busy hours", engine.hourly_table(d), "Alerts by hour of day"),
            ("No-time sends check", engine.notime_table(d), "How each send was classified (all teams)"),
        ]
        for name, t, title in tables:
            _write(name, t, writer, fmt, title)
        _write("Delayed send list", engine.delayed_list(d, thr), writer, fmt,
               f"Signal-alert sends later than {thr} min after alert", index=False)
        _write("Records", engine.records(d), writer, fmt, "Records used in this evaluation", index=False)

        # ---------- charts linked to Summary sheet
        ch = wb.add_worksheet("Charts")
        ch.write(0, 0, "Charts (based on Summary sheet)", fmt["title"])
        n = len(summ)
        first, last = 4, 3 + n
        colpos = {c: i + 1 for i, c in enumerate(fullt.columns)}
        positions = iter(["A3", "M3", "A21", "M21", "A39", "M39", "A57", "M57"])

        def bar(col, title, ytitle=""):
            if col not in colpos:
                return
            c = wb.add_chart({"type": "column"})
            j = colpos[col]
            c.add_series({"name": ["Summary", 3, j], "categories": ["Summary", first, 0, last, 0],
                          "values": ["Summary", first, j, last, j], "data_labels": {"value": True}})
            c.set_title({"name": title})
            c.set_y_axis({"name": ytitle, "major_gridlines": {"visible": True, "line": {"color": "#E0E0E0"}}})
            c.set_legend({"none": True})
            c.set_size({"width": 760, "height": 340})
            ch.insert_chart(next(positions), c)

        bar("Alerts handled", "Alerts handled", "alerts")
        bar("Customer called %", "Customer called %", "%")
        bar("Send with signal alert", "Send with signal alert", "sends")
        bar("Average delay (min)", "Average delay to send RT (min)", "minutes")
        bar("Total delay (min)", "Total delay to send RT (min)", "minutes")
        bar(f"Delayed sends (> {thr} min)", f"Delayed sends (> {thr} min)", "sends")
        bar("OVERALL SCORE", "Overall score", "score")
    return path
