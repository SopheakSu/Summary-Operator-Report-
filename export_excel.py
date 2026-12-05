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


def export(path, df_all, df, date_from, date_to, operator, threshold, weights, sheet_name):
    summ = engine.summary(df, threshold, weights)
    with pd.ExcelWriter(path, engine="xlsxwriter") as writer:
        wb = writer.book
        fmt = {
            "title": wb.add_format({"bold": True, "font_size": 14, "font_color": "#1F3864"}),
            "note": wb.add_format({"italic": True, "font_color": "#595959"}),
            "hdr": wb.add_format({"bold": True, "bg_color": "#1F3864", "font_color": "white", "text_wrap": True,
                                  "valign": "vcenter", "align": "center", "border": 1}),
            "bold": wb.add_format({"bold": True, "bg_color": "#DDEBF7"}),
            "label": wb.add_format({"bold": True}),
        }

        # ---------- Info
        info = wb.add_worksheet("Info")
        writer.sheets["Info"] = info
        info.write(0, 0, "OPERATOR EVALUATION REPORT", fmt["title"])
        rows = [("Source sheet", sheet_name),
                ("Date from", str(date_from)), ("Date to", str(date_to)),
                ("Operator", operator),
                ("Delayed send = despatch later than (min)", threshold),
                ("Weights", ", ".join(f"{k} {v}%" for k, v in weights.items())),
                ("Records in filter", len(df)),
                ("Created", dt.datetime.now().strftime("%Y-%m-%d %H:%M"))]
        for i, (a, b) in enumerate(rows):
            info.write(i + 2, 0, a, fmt["label"])
            info.write(i + 2, 1, b)
        info.set_column(0, 0, 42)
        info.set_column(1, 1, 50)
        for i, line in enumerate(engine.SCORE_HELP.splitlines()):
            info.write(len(rows) + 4 + i, 0, line)

        if summ.empty:
            _write("Summary", None, writer, fmt, "No data")
            return
        full = pd.concat([summ, engine.total_row(summ)])

        # ---------- Summary + score
        _write("Summary", full, writer, fmt, "Summary by operator (all numbers)",
               note=f"Delayed send = RT despatch time more than {threshold} min after signal alert time")
        score_cols = ["Working days", "Signal alerts handled", "Send during signal alert", "On-time send %",
                      "Score: Workload", "Score: Send speed", "Score: Problem solving", "Score: Report quality",
                      "OVERALL SCORE", "Rank"]
        sc = summ[score_cols].sort_values("OVERALL SCORE", ascending=False)
        ws, st = _write("Score", sc, writer, fmt, "Overall score and rank",
                        note="Weights: " + ", ".join(f"{k} {v}%" for k, v in weights.items()))
        ws.conditional_format(st + 1, 9, st + len(sc), 9, {"type": "data_bar", "bar_color": "#5B9BD5"})

        tables = [
            ("Signal types", engine.signal_table(df), "Signal alert type handled by operator (records)"),
            ("RT sends by team", engine.team_table(df), "All Response Team sends by team (alert + patrol)"),
            ("Send during alert", engine.team_table(df, True), "Response Team sent during signal alert (no patrol)"),
            ("Send delay", engine.delay_bucket_table(df, threshold), "How fast operator sent RT after signal alert"),
            ("Problem solving", engine.outcome_table(df), "How signal alerts were handled / closed (from Detail Problem)"),
            ("Monthly alerts", engine.monthly_table(df, "IsSignal"), "Signal alerts handled per month"),
            ("Monthly sends", engine.monthly_table(df, "SentDuringAlert"), "Send during signal alert per month"),
            ("Busy hours", engine.hourly_table(df), "Signal alerts by hour of day"),
        ]
        for name, t, title in tables:
            _write(name, t, writer, fmt, title)

        dl = engine.delayed_list(df, threshold)
        _write("Delayed send list", dl, writer, fmt, f"Sends later than {threshold} min after alert", index=False)
        _write("Daily", engine.daily_table(df), writer, fmt, "Daily numbers by operator", index=False)
        rec = engine.records(df)
        _write("Records", rec, writer, fmt, "Filtered records", index=False)

        # ---------- Charts (native Excel charts linked to Summary sheet)
        ch = wb.add_worksheet("Charts")
        n = len(summ)
        first, last = 3 + 1, 3 + n  # data rows on Summary sheet (startrow 3 + header)
        colpos = {c: i + 1 for i, c in enumerate(full.columns)}

        def bar(cols, title, pos, stacked=False, ytitle=""):
            c = wb.add_chart({"type": "column", "subtype": "stacked" if stacked else None} if stacked else {"type": "column"})
            for col in cols:
                j = colpos[col]
                c.add_series({"name": ["Summary", 3, j], "categories": ["Summary", first, 0, last, 0],
                              "values": ["Summary", first, j, last, j], "data_labels": {"value": not stacked}})
            c.set_title({"name": title})
            c.set_y_axis({"name": ytitle, "major_gridlines": {"visible": True, "line": {"color": "#E0E0E0"}}})
            c.set_legend({"position": "bottom"} if len(cols) > 1 else {"none": True})
            c.set_size({"width": 760, "height": 340})
            ch.insert_chart(pos, c)

        ch.write(0, 0, "Charts (based on Summary sheet)", fmt["title"])
        bar(["Signal alerts handled"], "Signal alerts handled", "A3", ytitle="records")
        bar(["Send during signal alert", "Send for patrol"], "Response Team sends", "M3", stacked=True, ytitle="sends")
        bar(["Average delay (min)"], "Average delay to send RT (min)", "A21", ytitle="minutes")
        bar([f"Delayed sends (> {threshold} min)"], f"Delayed sends (> {threshold} min)", "M21", ytitle="sends")
        bar(["Customer verified", "Checked by CCTV", "Passed to IT team"], "Problem solving with customer", "A39", stacked=True)
        bar(["OVERALL SCORE"], "Overall score", "M39", ytitle="score")

        # team chart from 'Send during alert'
        tt = engine.team_table(df, True)
        if not tt.empty:
            ws_t = "Send during alert"
            c = wb.add_chart({"type": "bar", "subtype": "stacked"})
            nrow = len(tt) - 1
            for j, col in enumerate(tt.columns[:-1]):
                c.add_series({"name": [ws_t, 2, j + 1], "categories": [ws_t, 3, 0, 2 + nrow, 0],
                              "values": [ws_t, 3, j + 1, 2 + nrow, j + 1]})
            c.set_title({"name": "Send during alert by Response Team"})
            c.set_legend({"position": "bottom"})
            c.set_size({"width": 760, "height": 380})
            ch.insert_chart("A57", c)
    return path
