#!/usr/bin/env python3
"""Build the Excel model from Morevy's replies, saved as sent.

    python3 build_model.py figures.json [out.xlsx]

figures.json holds the replies just as Morevy sent them:

    {
      "workspace": "Acme Inc.",          the workspace's name
      "theme": "Morevy",                 Morevy, Navy, Slate, Print, or one colour such as "#224466"
      "whole": [ ... ],                  every page of get_actuals_table with no group
      "by_group": [ ... ],               every page of get_actuals_table with a group (leave out if none)
      "movement": { ... },               get_month_movement for the last month
      "metrics": { ... },                get_month_metrics for the last month
      "drivers": [ ... ],                each get_movement_drivers reply
      "notes": ["..."],                  each flag or note a reply sent for the last month, as sent
      "part_month": "2026-04"            a month a reply's note says may be a part month (leave out if none)
    }

The script copies Morevy's numbers to the Actuals tab and types no other figure. Every total, change and rate on the
other tabs is a formula. It prints its own check totals for each page, to set beside Morevy's, and then what the Checks
tab reads once a spreadsheet app has worked the formulas out. It builds no forecast: a forecast is the person's own.
"""
from __future__ import annotations

import datetime
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.chart import BarChart, LineChart, Reference, Series
    from openpyxl.chart.data_source import StrRef
    from openpyxl.chart.series import SeriesLabel
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as L
except ImportError:
    raise SystemExit("This script needs openpyxl, and it is not here. Build the file by the layout rules instead.") from None

THEMES = {
    "Morevy": ("18372E", "3E7157", "A9CDB8", "EEF4F0"),
    "Navy": ("14304F", "3A618C", "A9C1DB", "EEF2F7"),
    "Slate": ("2F3A45", "5B6975", "B6C0C9", "F0F2F4"),
    "Print": ("000000", "595959", "BFBFBF", "F2F2F2"),
}
RED_CHURN, RED_CONTRACTION = "A44A38", "D08C7C"
BLUE, GREEN, GREY = "1D4ED8", "1F7A4D", "6B7280"
MONEY = '$#,##0;($#,##0);"-"'
COUNT = '#,##0;(#,##0);"-"'
RATE = '0.0%;(0.0%);"-"'
BLANK_NOTE = "If the cells are blank, open this file in Excel."
MONTH_NAMES = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"]
MOVEMENTS = ["New", "Returned", "Growth", "Contraction", "Churn", "Unchanged"]
# Morevy's month card names three movements in other words. The table's own names are used on every tab.
OTHER_NAMES = {"Lost": "Churn", "Upgrades": "Growth", "Downgrades": "Contraction"}
BAR, CRUMB = 20, 0.01
ALL_PASS = "Checks!$C$5"


def month_words(month: str) -> str:
    return f"{MONTH_NAMES[int(month[5:7]) - 1]} {month[:4]}"


def mix(a: str, b: str, t: float) -> str:
    """A colour part of the way from a to b."""
    return "".join(f"{round(int(a[i:i + 2], 16) * (1 - t) + int(b[i:i + 2], 16) * t):02X}" for i in (0, 2, 4))


def theme_of(asked) -> tuple[str, tuple[str, str, str, str], str | None]:
    """The theme's name, its four colours, and a line to pass on when a colour of the person's own was not safe."""
    if not asked or str(asked) in THEMES:
        name = str(asked) if asked else "Morevy"
        return name, THEMES[name], None
    raw = str(asked).strip().lstrip("#").upper()
    if not re.fullmatch(r"[0-9A-F]{6}", raw):
        return "Morevy", THEMES["Morevy"], f'"{asked}" is not a theme or a colour, so the file uses Morevy.'
    r, g, b = (int(raw[i:i + 2], 16) for i in (0, 2, 4))
    too_light = (0.299 * r + 0.587 * g + 0.114 * b) > 150
    is_red = r > 140 and r > g * 1.6 and r > b * 1.6
    if too_light or is_red:
        why = "too light for white words" if too_light else "a red, which the file keeps for Churn and Contraction"
        safe = mix(raw, "000000", 0.55) if too_light else "2F3A45"
        return f"#{safe}", (safe, mix(safe, "FFFFFF", 0.35), mix(safe, "FFFFFF", 0.7), mix(safe, "FFFFFF", 0.92)), f"#{raw} is {why}, so the file uses #{safe}."
    return f"#{raw}", (raw, mix(raw, "FFFFFF", 0.35), mix(raw, "FFFFFF", 0.7), mix(raw, "FFFFFF", 0.92)), None


def reply_of(reply: dict, key: str) -> dict:
    """A reply as sent, or the same reply inside a wrapper an app put round it."""
    for inner in ("data", "structuredContent"):
        if key not in reply and isinstance(reply.get(inner), dict):
            reply = reply[inner]
    if key not in reply:
        raise SystemExit(f'A reply has no "{key}". Save each reply just as Morevy sent it.')
    return reply


class Table:
    """Morevy's monthly table: every page put side by side, each month once, rows in the order sent."""

    def __init__(self, pages: list[dict], name: str):
        self.rows: dict[tuple[str, str | None, str], dict[str, float | None]] = {}
        self.first = reply_of(pages[0], "table")
        months: set[str] = set()
        for number, page in enumerate(pages, 1):
            page = reply_of(page, "table")
            table = page["table"]
            sent = table["columns"][2:]
            for kind in ("revenue", "customers"):
                totals: dict[str | None, float] = {}
                for row in table[kind]:
                    cells = self.rows.setdefault((kind, row[0], row[1]), {})
                    for month, value in zip(sent, row[2:]):
                        if month in cells and cells[month] != value:
                            raise SystemExit(f"{name}: two pages send different figures for {row[1]} in {month}. Read the replies again.")
                        cells[month] = value
                        totals[row[0]] = totals.get(row[0], 0) + (value or 0)
                for group, total in totals.items():
                    what = "MRR figures" if kind == "revenue" else "customer counts"
                    print(f"check total | {name} | page {number} ({sent[0]} to {sent[-1]}) | {group or 'whole business'} | {what} | {total:.2f}")
            months.update(sent)
        self.months = sorted(months)
        self.groups = list(dict.fromkeys(group for (_, group, _) in self.rows))

    def movements(self, kind: str, group) -> list[str]:
        return [m for (k, g, m) in self.rows if k == kind and g == group]

    def cell(self, kind: str, group, movement: str, month: str):
        return self.rows.get((kind, group, movement), {}).get(month)


class Book:
    """The workbook, and the few ways a cell is written: each has its colour from the key on the Cover."""

    def __init__(self, colours: tuple[str, str, str, str]):
        self.wb = Workbook()
        self.wb.remove(self.wb.active)
        self.main, self.mid, self.light, self.band = colours
        self.thin = Side(style="thin", color="9CA3AF")

    def sheet(self, title: str, front: bool = False):
        ws = self.wb.create_sheet(title)
        ws.sheet_view.showGridLines = False
        ws.sheet_properties.tabColor = self.main if front else "9CA3AF"
        ws.column_dimensions["A"].width = 34
        return ws

    def put(self, ws, row: int, col: int, value, colour="000000", fmt=None, bold=False, italic=False, size=11, align=None):
        cell = ws.cell(row=row, column=col, value=value)
        cell.font = Font(name="Calibri", color=colour, bold=bold, italic=italic, size=size)
        if fmt:
            cell.number_format = fmt
        if align:
            cell.alignment = Alignment(horizontal=align)
        return cell

    def text(self, ws, row, col, words, **look):
        """Words typed in. Kept as text, so a name that starts with = is never run."""
        cell = self.put(ws, row, col, None if words is None else str(words), **look)
        if words is not None:
            cell.data_type = "s"
        return cell

    def typed(self, ws, row, col, number, fmt=None):
        """A number copied from Morevy, or a setting. Blue. An empty figure stays empty."""
        return self.put(ws, row, col, number, colour=BLUE, fmt=fmt)

    def calc(self, ws, row, col, formula, fmt=None, **look):
        return self.put(ws, row, col, formula, fmt=fmt, **look)

    def link(self, ws, row, col, formula, fmt=None, **look):
        """A formula that only points at another tab. Green."""
        return self.put(ws, row, col, formula, colour=GREEN, fmt=fmt, **look)

    def note(self, ws, row, col, words):
        return self.text(ws, row, col, words, colour=GREY, italic=True)

    def title(self, ws, words: str, width: int):
        for col in range(1, width + 1):
            ws.cell(row=1, column=col).fill = PatternFill("solid", fgColor=self.main)
        self.text(ws, 1, 1, words, colour="FFFFFF", bold=True, size=14)
        ws.row_dimensions[1].height = 24

    def header(self, ws, row: int, width: int):
        for col in range(1, width + 1):
            cell = ws.cell(row=row, column=col)
            cell.fill = PatternFill("solid", fgColor=self.main)
            cell.font = Font(name="Calibri", color="FFFFFF", bold=True)

    def section(self, ws, row: int, words: str, width: int):
        for col in range(1, width + 1):
            ws.cell(row=row, column=col).fill = PatternFill("solid", fgColor=self.band)
        self.text(ws, row, 1, words, bold=True)

    def total_line(self, ws, row: int, first: int, last: int):
        for col in range(first, last + 1):
            ws.cell(row=row, column=col).border = Border(top=self.thin)

    def warning(self, ws, row: int = 2):
        """The line at the top of each tab: it reads the Checks tab, and warns when a check fails."""
        self.link(ws, row, 1, f'=IF({ALL_PASS}="ALL PASS","All checks pass.","ATTENTION: a check did not pass. See the Checks tab.")', italic=True)


def build(figures: dict, out: str | None) -> tuple[str, list[str]]:
    said: list[str] = []
    theme_name, colours, theme_line = theme_of(figures.get("theme"))
    if theme_line:
        said.append(theme_line)
    book = Book(colours)
    whole = Table(figures["whole"], "whole business")
    grouped = Table(figures["by_group"], "by group") if figures.get("by_group") else None
    movement = reply_of(figures["movement"], "movement")["movement"]
    metrics = reply_of(figures["metrics"], "metrics")["metrics"] if figures.get("metrics") else {}
    drivers = [reply_of(d, "drivers")["drivers"] for d in figures.get("drivers", [])]
    workspace = str(figures.get("workspace") or "workspace")
    part = figures.get("part_month")
    # Every month goes on Actuals. A part month goes nowhere else.
    shown = [m for m in whole.months if not part or m < part]
    if not shown:
        raise SystemExit("No whole month to build from.")
    # Every month from the first to the last must be there: a gap means a page of the table is missing.
    for before, after in zip(whole.months, whole.months[1:]):
        y, m = int(before[:4]), int(before[5:7])
        if after != (f"{y + 1}-01" if m == 12 else f"{y}-{m + 1:02d}"):
            raise SystemExit(f"The table jumps from {before} to {after}. A page is missing. Call the table again for the months between.")
    # The customer lists and the deferred revenue flag are for one month. They show only when it is the model's last.
    same_month = movement["period"] == shown[-1]
    if grouped and grouped.months != whole.months:
        raise SystemExit("The table by group and the whole business table cover different months. Call both for the same months.")
    n, last = len(shown), len(shown) - 1
    version = whole.first.get("version") or {}
    group_name = whole.first.get("group")
    if grouped:
        group_name = grouped.first.get("group")
        group_name = " and ".join(group_name) if isinstance(group_name, list) else group_name
    basis = str(metrics.get("basis") or "")
    as_paid = bool(re.search(r"billed|cash collected", basis, re.I))
    retention = {row["label"]: row.get("current") for g in metrics.get("groups", []) for row in g.get("rows", [])}
    their_grr, their_nrr = retention.get("Gross revenue retention"), retention.get("Net revenue retention")
    if metrics and metrics.get("period") != shown[-1]:
        their_grr = their_nrr = None
        said.append("get_month_metrics is not for the model's last month, so the file leaves out Morevy's own retention.")
    deferred = next((f.get("amount") for f in (movement.get("context") or {}).get("flags", []) if f.get("kind") == "deferred_beyond_file"), None) if same_month else None

    summary = book.sheet("Summary", front=True)
    charts = book.sheet("Charts", front=True)
    cover = book.sheet("Cover")
    period = book.sheet("By period")
    quarters = [(y, q) for y in sorted({m[:4] for m in shown}) for q in range(4) if all(f"{y}-{3 * q + k:02d}" in shown for k in (1, 2, 3))]
    quarterly = book.sheet("Quarterly") if quarters else None
    ttm = book.sheet("TTM") if n >= 12 else None
    actuals = book.sheet("Actuals")
    checks = book.sheet("Checks")
    record = book.sheet("Record")

    # ---------------------------------------------------------------- Actuals: Morevy's numbers, as sent
    width = 2 + len(whole.months)
    book.title(actuals, "Actuals: Morevy's numbers, as sent", width)
    book.warning(actuals)
    book.note(actuals, 3, 1, "Every blue figure is copied from a Morevy reply. Nothing on this tab is worked out.")
    for i, month in enumerate(whole.months):
        if part and month >= part:
            book.note(actuals, 4, 3 + i, "part month")
    book.header(actuals, 5, width)
    book.text(actuals, 5, 1, "Group", colour="FFFFFF", bold=True)
    book.text(actuals, 5, 2, "Movement", colour="FFFFFF", bold=True)
    for i, month in enumerate(whole.months):
        book.text(actuals, 5, 3 + i, month, colour="FFFFFF", bold=True, align="right")
        actuals.column_dimensions[L(3 + i)].width = 13
    actuals.column_dimensions["B"].width = 16
    actuals.freeze_panes = "C6"
    at: dict[tuple[str, str | None, str], int] = {}
    row = 6
    blocks = [(whole, "revenue", "MRR, the whole business"), (whole, "customers", "Customers, the whole business")]
    if grouped:
        blocks += [(grouped, "revenue", f"MRR, by {group_name}"), (grouped, "customers", f"Customers, by {group_name}")]
    for table, kind, heading in blocks:
        book.section(actuals, row, heading, width)
        row += 1
        for (k, group, name), cells in table.rows.items():
            if k != kind:
                continue
            at[(kind, group, name)] = row
            book.text(actuals, row, 1, group)
            book.text(actuals, row, 2, name)
            for i, month in enumerate(whole.months):
                book.typed(actuals, row, 3 + i, cells.get(month), MONEY if kind == "revenue" else COUNT)
            row += 1
        row += 1

    def A(kind: str, group, name: str, i: int, fixed: bool = False) -> str:
        col = L(3 + whole.months.index(shown[i]))
        return f"Actuals!${col}${at[(kind, group, name)]}" if fixed else f"Actuals!{col}{at[(kind, group, name)]}"

    # The last month's own rows, as get_month_movement sends them.
    book.section(actuals, row, f"{month_words(movement['period'])}, from get_month_movement", width)
    row += 1
    book.header(actuals, row, 4)
    for col, words in enumerate(["Row", "Morevy's name", "Amount", "Customers"], 1):
        book.text(actuals, row, col, words, colour="FFFFFF", bold=True)
    row += 1
    own: dict[str, int] = {}
    counted: dict[str, bool] = {}
    for sent in movement["rows"]:
        name = OTHER_NAMES.get(sent["label"], sent["label"])
        own[name] = row
        counted[name] = isinstance(sent.get("count"), (int, float))
        book.text(actuals, row, 1, name)
        book.text(actuals, row, 2, sent["label"])
        book.typed(actuals, row, 3, sent.get("amount"), MONEY)
        book.typed(actuals, row, 4, sent.get("count"), COUNT)
        row += 1
    fixed_rows: dict[str, int] = {}

    def keep(label: str, value, fmt=None, words: bool = False):
        nonlocal row
        fixed_rows[label] = row
        book.text(actuals, row, 1, label)
        if words:
            book.text(actuals, row, 3, value, colour=BLUE)
        else:
            book.typed(actuals, row, 3, value, fmt)
        row += 1

    keep("Month end, as Morevy reports it", (movement.get("identity") or {}).get("reported_ending"), MONEY)
    if their_grr is not None:
        keep("Gross revenue retention, Morevy's own", their_grr, RATE)
    if their_nrr is not None:
        keep("Net revenue retention, Morevy's own", their_nrr, RATE)
    if basis:
        keep("How revenue was counted", basis, words=True)
    if deferred is not None:
        keep("Deferred revenue", deferred, MONEY)
    month_checks = whole.first.get("month_checks") or {}
    if "ending_adds_up" in month_checks:
        keep("Morevy's check: the ending adds up", bool(month_checks["ending_adds_up"]))
    if "overall_status" in month_checks:
        keep("Morevy's check: overall", month_checks["overall_status"], words=True)
    row += 1
    # Who moved, as get_movement_drivers sends it.
    listed: list[dict] = []
    if drivers:
        book.section(actuals, row, f"Who moved in {month_words(movement['period'])}, from get_movement_drivers", width)
        row += 1
        for d in drivers:
            if d.get("period") != movement["period"]:
                said.append(f"A customer list is not for {month_words(movement['period'])}, so the file leaves it out.")
                continue
            name = OTHER_NAMES.get(d["leg"], d["leg"])
            entry = {"name": name, "sent": d["leg"], "cut": bool(d.get("cut_short")), "first": row + 1}
            book.text(actuals, row, 1, name, bold=True)
            book.text(actuals, row, 2, d["leg"])
            row += 1
            for who in d.get("rows", []):
                book.text(actuals, row, 1, who.get("name"))
                book.typed(actuals, row, 3, who.get("amount"), MONEY)
                row += 1
            entry["last"] = row - 1
            others = d.get("others")
            entry["others"] = None
            if isinstance(others, dict) and others.get("amount") is not None:
                entry["others"] = row
                book.text(actuals, row, 1, "Others not named")
                book.typed(actuals, row, 3, others.get("amount"), MONEY)
                row += 1
            entry["total"] = row
            book.text(actuals, row, 1, f"{name}, the total Morevy sent")
            book.typed(actuals, row, 3, d.get("leg_total"), MONEY)
            row += 2
            listed.append(entry)
            if entry["cut"]:
                said.append(f"Morevy's list of customers for {name} is cut short, so the file leaves that check out.")

    # ---------------------------------------------------------------- By period: one column a month
    pw = 1 + n
    book.title(period, "By period: the MRR bridge, then the Customer bridge", pw)
    book.warning(period)
    for i, month in enumerate(shown):
        book.text(period, 4, 2 + i, month, bold=True, align="right")
        book.text(period, 5, 2 + i, month_words(month), colour=GREY, align="right")
        period.column_dimensions[L(2 + i)].width = 16
    period.freeze_panes = "B6"

    def P(r: int, i: int, fixed: bool = False) -> str:
        return f"'By period'!${L(2 + i)}${r}" if fixed else f"'By period'!{L(2 + i)}{r}"

    def bridge(table: Table, group, row: int) -> tuple[dict[str, int], int]:
        rows: dict[str, int] = {}
        book.section(period, row, "MRR bridge: the whole business" if group is None else "MRR bridge", pw)
        if group is not None:
            book.link(period, row, 2, f"=Actuals!A{at[('revenue', group, 'Starting')]}", bold=True)
        row += 1
        sent = [m for m in MOVEMENTS if ("revenue", group, m) in at]
        no_start = any(table.cell("revenue", group, "Starting", m) is None for m in shown)
        rows["beg"] = row
        book.text(period, row, 1, "Beginning MRR")
        for i in range(n):
            a = A("revenue", group, "Starting", i)
            if no_start:
                book.calc(period, row, 2 + i, f'=IF(ISNUMBER({a}),{a},"No start sent")', MONEY)
            else:
                book.link(period, row, 2 + i, f"={a}", MONEY)
        row += 1
        holed: set[str] = set()
        for name in sent:
            rows[name] = row
            book.text(period, row, 1, name)
            holes = any(table.cell("revenue", group, name, m) is None for m in shown)
            if holes:
                holed.add(name)
            for i in range(n):
                a = A("revenue", group, name, i)
                if holes:
                    book.calc(period, row, 2 + i, f'=IF(ISNUMBER({a}),{a},"")', MONEY)
                else:
                    book.link(period, row, 2 + i, f"={a}", MONEY)
            row += 1
        rows["end"] = row
        book.text(period, row, 1, "Ending MRR", bold=True)
        book.total_line(period, row, 1, pw)
        for i in range(n):
            c = L(2 + i)
            total = f"SUM({c}{rows['beg']}:{c}{row - 1})"
            book.calc(period, row, 2 + i, f'=IF(ISNUMBER({c}{rows["beg"]}),{total},"No start sent")' if no_start else f"={total}", MONEY, bold=True)
        row += 1
        rows["check"] = row
        book.text(period, row, 1, "Check")
        for i in range(n):
            c = L(2 + i)
            gap = f"{A('revenue', group, 'Ending', i)}-{c}{rows['end']}"
            book.calc(period, row, 2 + i, f'=IF(ISNUMBER({c}{rows["beg"]}),{gap},"No start sent")' if no_start else f"={gap}", MONEY)
        row += 1
        moved = [m for m in sent if m != "Unchanged"]

        def add(names: list[str], c: str) -> str:
            cells = [f"{c}{rows[m]}" for m in names if m in rows]
            if not cells:
                return "0"
            empty = "*".join(f"ISNUMBER({c}{rows[m]})" for m in names if m in holed)
            total = f"SUM({','.join(cells)})"
            return f'IF({empty}*1>0,{total},"not sent")' if empty else total

        for key, label, names in (("net", "Net MRR added", moved), ("in", "Inflow", ["New", "Returned", "Growth"]), ("out", "Outflow", ["Contraction", "Churn"])):
            rows[key] = row
            book.text(period, row, 1, label)
            for i in range(n):
                book.calc(period, row, 2 + i, f"={add(names, L(2 + i))}", MONEY)
            row += 1
        rates = [("growth", "% MRR growth", lambda c: f"{c}{rows['net']}/{c}{rows['beg']}")]
        if not as_paid:
            rates.append(("grr", "% Gross MRR retention", lambda c: f"({c}{rows['beg']}+{add(['Contraction', 'Churn'], c)})/{c}{rows['beg']}"))
            rates.append(("nrr", "% Net MRR retention", lambda c: f"({c}{rows['beg']}+{add(['Growth', 'Contraction', 'Churn'], c)})/{c}{rows['beg']}"))
        for key, label, rate in rates:
            rows[key] = row
            book.text(period, row, 1, label)
            for i in range(n):
                c = L(2 + i)
                book.calc(period, row, 2 + i, f'=IFERROR(IF({c}{rows["beg"]}=0,"no start",{rate(c)}),"no start")', RATE)
            row += 1
        row += 1
        book.section(period, row, "Customer bridge: the whole business" if group is None else "Customer bridge", pw)
        row += 1
        counts = [m for m in ("Starting", "New", "Returned", "Churn", "Ending") if ("customers", group, m) in at]
        full = "Starting" in counts and "Ending" in counts
        labels = {"Starting": "Beginning customers", "New": "New customers", "Returned": "Returned customers", "Churn": "Churned customers"}
        for name in [m for m in counts if m != "Ending"]:
            rows["c" + name] = row
            book.text(period, row, 1, labels[name])
            for i in range(n):
                book.link(period, row, 2 + i, f"={A('customers', group, name, i)}", COUNT)
            row += 1

        def people(c: str, start: bool) -> str:
            plus = [f"{c}{rows['c' + m]}" for m in (["Starting"] if start else []) + ["New", "Returned"] if "c" + m in rows]
            less = f"-{c}{rows['cChurn']}" if "cChurn" in rows else ""
            return ("+".join(plus) if plus else "0") + less

        if full:
            rows["cend"] = row
            book.text(period, row, 1, "Ending customers", bold=True)
            book.total_line(period, row, 1, pw)
            for i in range(n):
                book.calc(period, row, 2 + i, f"={people(L(2 + i), True)}", COUNT, bold=True)
            row += 1
            rows["ccheck"] = row
            book.text(period, row, 1, "Check")
            for i in range(n):
                book.calc(period, row, 2 + i, f"={A('customers', group, 'Ending', i)}-{L(2 + i)}{rows['cend']}", COUNT)
            row += 1
        rows["cnet"] = row
        book.text(period, row, 1, "Net customers added")
        for i in range(n):
            book.calc(period, row, 2 + i, f"={people(L(2 + i), False)}", COUNT)
        row += 1
        if not full:
            book.note(period, row, 1, "Morevy sends no count of customers at the start or end of a month for the whole business, so those rows are left out.")
            row += 1
        return rows, row + 1

    w, row = bridge(whole, None, 7)
    if as_paid:
        book.note(period, row - 1, 1, "Revenue is counted as billed, so the two retention rates are left out. Deferred revenue is money billed for later months. It makes a customer look like a loss in the months after.")
        row += 1
    by_group: dict[str, dict[str, int]] = {}
    if grouped:
        for group in grouped.groups:
            by_group[group], row = bridge(grouped, group, row)
    book.section(period, row, "Helper rows, for the charts and the takeaways", pw)
    row += 1
    place = row
    book.text(period, row, 1, "The month's place in the file")
    for i in range(n):
        book.calc(period, row, 2 + i, "=1" if i == 0 else f"={L(1 + i)}{row}+1", COUNT)
    row += 1
    below = None
    if "cChurn" in w:
        below = row
        book.text(period, row, 1, "Churned customers, below zero")
        for i in range(n):
            book.calc(period, row, 2 + i, f"=0-{L(2 + i)}{w['cChurn']}", COUNT)
        row += 1
    as_big = row
    book.text(period, row, 1, "An earlier month with a change at least as big")
    for i in range(n):
        c, z = L(2 + i), f"${L(2 + last)}$"
        book.calc(period, row, 2 + i, f"=IFERROR(IF({c}{place}<{z}{place},IF(ABS({c}{w['net']})>=ABS({z}{w['net']}),{c}{place},0),0),0)", COUNT)
    row += 1

    # ---------------------------------------------------------------- Quarterly and TTM: the whole business
    def spans(ws, title: str, columns: list[tuple[str, str, int, int]]):
        book.title(ws, title, 1 + len(columns))
        book.warning(ws)
        ws.freeze_panes = "B6"
        order = ["beg"] + [m for m in MOVEMENTS if m in w] + ["end"]
        names = {"beg": "Beginning MRR", "end": "Ending MRR"}
        r, rows = 6, {}
        book.section(ws, r, "MRR bridge: the whole business", 1 + len(columns))
        for key in order:
            r += 1
            rows[key] = r
            book.text(ws, r, 1, names.get(key, key), bold=key == "end")
        book.total_line(ws, rows["end"], 1, 1 + len(columns))
        extra = ["check", "net", "in", "out", "growth"] + ([] if as_paid else ["grr", "nrr"])
        labels = {"check": "Check", "net": "Net MRR added", "in": "Inflow", "out": "Outflow", "growth": "% MRR growth", "grr": "% Gross MRR retention", "nrr": "% Net MRR retention"}
        for key in extra:
            r += 1
            rows[key] = r
            book.text(ws, r, 1, labels[key])
        r += 2
        book.section(ws, r, "Customer bridge: the whole business", 1 + len(columns))
        people = [(k, lab) for k, lab in (("cNew", "New customers"), ("cReturned", "Returned customers"), ("cChurn", "Churned customers"), ("cnet", "Net customers added")) if k in w]
        for key, lab in people:
            r += 1
            rows[key] = r
            book.text(ws, r, 1, lab)
        for j, (top, under, a, b) in enumerate(columns):
            c = L(2 + j)
            ws.column_dimensions[c].width = 18
            book.text(ws, 4, 2 + j, top, bold=True, align="right")
            book.text(ws, 5, 2 + j, under, colour=GREY, align="right")
            book.link(ws, rows["beg"], 2 + j, f"={P(w['beg'], a)}", MONEY)
            moved = [m for m in MOVEMENTS if m in w]
            for name in moved:
                book.calc(ws, rows[name], 2 + j, f"=SUM({P(w[name], a)}:{L(2 + b)}{w[name]})", MONEY)
            book.link(ws, rows["end"], 2 + j, f"={P(w['end'], b)}", MONEY, bold=True)
            book.calc(ws, rows["check"], 2 + j, f"=IF(ISNUMBER({c}{rows['beg']}),{c}{rows['beg']}+SUM({c}{rows[moved[0]]}:{c}{rows[moved[-1]]})-{c}{rows['end']},\"No start sent\")", MONEY)

            def add(names: list[str]) -> str:
                return "+".join(f"{c}{rows[m]}" for m in names if m in rows) or "0"

            book.calc(ws, rows["net"], 2 + j, f"={add([m for m in moved if m != 'Unchanged'])}", MONEY)
            book.calc(ws, rows["in"], 2 + j, f"={add(['New', 'Returned', 'Growth'])}", MONEY)
            book.calc(ws, rows["out"], 2 + j, f"={add(['Contraction', 'Churn'])}", MONEY)
            beg = f"{c}{rows['beg']}"
            book.calc(ws, rows["growth"], 2 + j, f'=IFERROR(IF({beg}=0,"no start",{c}{rows["net"]}/{beg}),"no start")', RATE)
            if not as_paid:
                book.calc(ws, rows["grr"], 2 + j, f'=IFERROR(IF({beg}=0,"no start",({beg}+{add(["Contraction", "Churn"])})/{beg}),"no start")', RATE)
                book.calc(ws, rows["nrr"], 2 + j, f'=IFERROR(IF({beg}=0,"no start",({beg}+{add(["Growth", "Contraction", "Churn"])})/{beg}),"no start")', RATE)
            for key, _ in people:
                book.calc(ws, rows[key], 2 + j, f"=SUM({P(w[key], a)}:{L(2 + b)}{w[key]})", COUNT)
        return rows

    q_rows = t_rows = None
    if quarterly is not None:
        q_rows = spans(quarterly, "Quarterly: whole calendar quarters", [(f"{y} Q{q + 1}", f"{month_words(f'{y}-{3 * q + 1:02d}')} to {month_words(f'{y}-{3 * q + 3:02d}')}", shown.index(f"{y}-{3 * q + 1:02d}"), shown.index(f"{y}-{3 * q + 3:02d}")) for y, q in quarters])
    if ttm is not None:
        t_rows = spans(ttm, "TTM: each column is the 12 months to that month", [(shown[i], f"12 months to {month_words(shown[i])}", i - 11, i) for i in range(11, n)])

    # ---------------------------------------------------------------- Checks
    book.title(checks, "Checks: this workbook against Morevy's own totals", 6)
    book.text(checks, 3, 1, "Tolerance: a gap under this passes")
    book.typed(checks, 3, 3, 1)
    book.text(checks, 5, 1, "Every check", bold=True)
    book.header(checks, 7, 6)
    for col, words in enumerate(["Check", "Morevy's figure", "This workbook", "Gap", "Result", "Fails"], 1):
        book.text(checks, 7, col, words, colour="FFFFFF", bold=True)
    checks.column_dimensions["A"].width = 78
    for col in "BCDEF":
        checks.column_dimensions[col].width = 18
    made: list[dict] = []

    def one(label: str, theirs, mine, gap: str, fmt=MONEY):
        made.append({"label": label, "theirs": theirs, "mine": mine, "gap": gap, "fmt": fmt})

    def each(label: str, gaps: list[str], fmt=MONEY):
        made.append({"label": label, "gaps": gaps, "fmt": fmt})

    def tie(table: Table, group, who: str):
        sent = [m for m in MOVEMENTS if ("revenue", group, m) in at]
        gaps = []
        for i in range(n):
            start = A("revenue", group, "Starting", i)
            parts = "+".join([start] + [A("revenue", group, m, i) for m in sent])
            gaps.append(f'=IF(ISNUMBER({start}),{A("revenue", group, "Ending", i)}-({parts}),"no start")')
        each(f"{who}: each month, Morevy's Ending less Starting and each movement", gaps)
        if n > 1:
            each(f"{who}: each month after the first, Starting is the month before's Ending", ['="first month"'] + [f'=IF(ISNUMBER({A("revenue", group, "Starting", i)}),{A("revenue", group, "Starting", i)}-{A("revenue", group, "Ending", i - 1)},"no start")' for i in range(1, n)])

    tie(whole, None, "The whole business")
    each("By period: each month's Ending MRR against Morevy's Ending", [f"={P(w['check'], i)}" for i in range(n)])
    if "ccheck" in w:
        each("The whole business: customers at the start, plus New and Returned, less Churn, make the end", [f"={P(w['ccheck'], i)}" for i in range(n)], COUNT)
    if grouped:
        for group, rows in by_group.items():
            tie(grouped, group, f"Group {grouped.groups.index(group) + 1}")
            if "ccheck" in rows:
                each(f"Group {grouped.groups.index(group) + 1}: customers at the start, plus New and Returned, less Churn, make the end", [f"={P(rows['ccheck'], i)}" for i in range(n)], COUNT)
        for name in ("Starting", "Ending"):
            # A group with no figure that month cannot be added up, so the month reads "no start", not a gap.
            holes = [g for g in grouped.groups if any(grouped.cell("revenue", g, name, m) is None for m in shown)]
            gaps = []
            for i in range(n):
                sent = "*".join(f"ISNUMBER({A('revenue', g, name, i)})" for g in [None] + holes)
                total = "+".join(A("revenue", g, name, i) for g in grouped.groups)
                gaps.append(f'=IF({sent}*1>0,{total}-{A("revenue", None, name, i)},"no start")')
            each(f"The groups' {name} add up to the whole business, each month", gaps)
    one("By period ends where Actuals ends", f"={A('revenue', None, 'Ending', last)}", f"={P(w['end'], last)}", "={t}-{m}")
    if q_rows:
        y, q = quarters[-1]
        qi = shown.index(f"{y}-{3 * q + 3:02d}")
        one("Quarterly ends its last quarter where Actuals ends that month", f"={A('revenue', None, 'Ending', qi)}", f"=Quarterly!{L(1 + len(quarters))}{q_rows['end']}", "={t}-{m}")
    if t_rows:
        one("TTM ends where Actuals ends", f"={A('revenue', None, 'Ending', last)}", f"=TTM!{L(1 + n - 11)}{t_rows['end']}", "={t}-{m}")
    reported = f"=Actuals!C{fixed_rows['Month end, as Morevy reports it']}"
    if movement["period"] == shown[last]:
        one(f"{month_words(shown[last])}: Ending MRR against the month end from get_month_movement", reported, f"={P(w['end'], last)}", "={t}-{m}")
        if all(counted.get(k) for k in ("Starting", "New", "Returned", "Churn", "Ending")):
            one(f"{month_words(shown[last])}: customers at the start, plus New and Returned, less Churn, make the end", f"=Actuals!D{own['Ending']}", f"=Actuals!D{own['Starting']}+Actuals!D{own['New']}+Actuals!D{own['Returned']}-Actuals!D{own['Churn']}", "={t}-{m}", COUNT)
        if not as_paid:
            for key, label in (("grr", "Gross revenue retention, Morevy's own"), ("nrr", "Net revenue retention, Morevy's own")):
                if label in fixed_rows:
                    one(f"{label}, against this workbook's, to one place", f"=Actuals!C{fixed_rows[label]}", f"={P(w[key], last)}", '=IF(TEXT({m},"0.0%")=TEXT({t},"0.0%"),0,1)', RATE)
    else:
        said.append(f"get_month_movement is for {month_words(movement['period'])}, not the model's last month, so the file leaves out those checks, the customer lists and deferred revenue.")
    adds_up, overall = fixed_rows.get("Morevy's check: the ending adds up"), fixed_rows.get("Morevy's check: overall")
    if adds_up:
        one("Morevy's own check: the ending adds up", f"=Actuals!C{adds_up}", "-", "=IF({t}=TRUE,0,1)", None)
    if overall:
        one("Morevy's own check: overall", f"=Actuals!C{overall}", "-", '=IF({t}="reconciled",0,1)', None)
    for entry in listed:
        if entry["cut"] or entry["name"] not in w or movement["period"] != shown[last]:
            continue
        named = f"SUM(Actuals!C{entry['first']}:C{entry['last']})" if entry["last"] >= entry["first"] else "0"
        others = f"+Actuals!C{entry['others']}" if entry["others"] else ""
        one(f"{month_words(shown[last])}: the customers Morevy named for {entry['name']}, and the others, make the movement", f"={A('revenue', None, entry['name'], last)}", f"={named}{others}", "={t}-{m}")
    first_check, gap_top = 8, 8 + len(made) + 3
    book.section(checks, gap_top - 1, "Gap rows: one cell a month", 1 + n)
    for i, month in enumerate(shown):
        book.text(checks, gap_top, 2 + i, month, colour=GREY, align="right")
    gap_row = gap_top
    for k, check in enumerate(made):
        r = first_check + k
        book.text(checks, r, 1, check["label"])
        if "gaps" in check:
            gap_row += 1
            book.text(checks, gap_row, 1, check["label"], colour=GREY)
            for i, gap in enumerate(check["gaps"]):
                book.calc(checks, gap_row, 2 + i, gap, check["fmt"])
            span = f"{L(2)}{gap_row}:{L(1 + n)}{gap_row}"
            book.note(checks, r, 2, "each month")
            book.note(checks, r, 3, "each month")
            book.calc(checks, r, 4, f"=MAX(MAX({span}),-MIN({span}))", check["fmt"])
        else:
            book.link(checks, r, 2, check["theirs"], check["fmt"])
            if check["mine"] == "-":
                book.note(checks, r, 3, "Morevy's own result")
            else:
                book.calc(checks, r, 3, check["mine"], check["fmt"])
            book.calc(checks, r, 4, check["gap"].replace("{t}", f"B{r}").replace("{m}", f"C{r}"), check["fmt"] if check["fmt"] in (MONEY, COUNT) else COUNT)
        book.calc(checks, r, 5, f'=IFERROR(IF(ABS(D{r})<$C$3,"PASS","CHECK"),"CHECK")', bold=True)
        book.calc(checks, r, 6, f'=IF(E{r}="PASS",0,1)', COUNT)
    last_check = first_check + len(made) - 1
    book.calc(checks, 5, 3, f'=IF(SUM(F{first_check}:F{last_check})=0,"ALL PASS","ATTENTION")', bold=True)
    checks.freeze_panes = "A8"

    # ---------------------------------------------------------------- Summary: reads in cells alone
    sw = 9
    words_last = month_words(shown[last])
    book.title(summary, f"{workspace}: MRR model, {month_words(shown[0])} to {words_last}", sw)
    book.note(summary, 2, 1, BLANK_NOTE)
    book.link(summary, 3, 1, f'="Ties to Morevy: "&{ALL_PASS}', bold=True)
    book.text(summary, 4, 1, "Month end, worked out here")
    book.link(summary, 4, 2, f"={P(w['end'], last)}", MONEY)
    book.text(summary, 5, 1, "Month end, from Morevy")
    book.link(summary, 5, 2, reported if movement["period"] == shown[last] else f"={A('revenue', None, 'Ending', last)}", MONEY)
    for col, wide in zip("ABCDEFGHI", (34, 18, 24, 18, 24, 18, 24, 18, 24)):
        summary.column_dimensions[col].width = wide
    row = 7
    book.section(summary, row, f"The headline figures, {words_last}", sw)
    end_l, few = P(w["end"], last), '"not enough months"'
    tiles = [
        ("MRR at month end", f"={end_l}", None, MONEY),
        ("Change on the month before", f"={end_l}-{P(w['end'], last - 1)}" if n > 1 else None, f'=IFERROR(({end_l}-{P(w["end"], last - 1)})/{P(w["end"], last - 1)},"no start")' if n > 1 else None, MONEY),
        ("Change on the year before", f"={end_l}-{P(w['end'], last - 12)}" if n > 12 else None, f'=IFERROR(({end_l}-{P(w["end"], last - 12)})/{P(w["end"], last - 12)},"no start")' if n > 12 else None, MONEY),
        ("Inflow", f"={P(w['in'], last)}", None, MONEY),
        ("Outflow", f"={P(w['out'], last)}", None, MONEY),
        ("Net MRR added", f"={P(w['net'], last)}", None, MONEY),
    ]
    if deferred is not None:
        d = f"Actuals!C{fixed_rows['Deferred revenue']}"
        tiles.append(("Deferred revenue", f"={d}", f'=IFERROR(TEXT({d}/{end_l},"0.0")&" months of MRR","")', MONEY))
    for k, (label, figure, under, fmt) in enumerate(tiles):
        top, col = row + 1 + 4 * (k // 4), 1 + 2 * (k % 4)
        for r in (top, top + 1, top + 2):
            summary.cell(row=r, column=col).fill = PatternFill("solid", fgColor=book.band)
        book.text(summary, top, col, label, colour=GREY, size=9)
        if figure is None:
            book.note(summary, top + 1, col, "not enough months")
        else:
            book.calc(summary, top + 1, col, f'=IFERROR({figure[1:]},"not sent")', fmt, bold=True, size=16, align="left")
        if under:
            book.calc(summary, top + 2, col, under, RATE, colour=GREY, size=9, align="left")
        summary.row_dimensions[top + 1].height = 24
    row += 1 + 4 * ((len(tiles) + 3) // 4)
    rest = []
    if movement["period"] == shown[last] and counted.get("Starting") and counted.get("Ending"):
        rest += [("Customers at the start", f"=Actuals!D{own['Starting']}", COUNT), ("Customers at the end", f"=Actuals!D{own['Ending']}", COUNT)]
    for label, short in (("Gross revenue retention, Morevy's own", "Gross revenue retention"), ("Net revenue retention, Morevy's own", "Net revenue retention")):
        if label in fixed_rows and not as_paid:
            rest.append((f"{short}, Morevy's own", f"=Actuals!C{fixed_rows[label]}", RATE))
    for label, formula, fmt in rest:
        book.text(summary, row, 1, label)
        book.link(summary, row, 2, formula, fmt)
        row += 1
    row += 1
    # The last twelve months, with bars made by a formula.
    twelve = list(range(max(0, n - 12), n))
    book.section(summary, row, "The last twelve months" if n >= 12 else "Every month", sw)
    row += 1
    wide_row, big_row, head_row = row, row + 1, row + 2
    book.text(summary, wide_row, 1, "How wide a full bar is")
    book.typed(summary, wide_row, 2, BAR, COUNT)
    book.text(summary, big_row, 1, "The largest size in each column", colour=GREY)
    book.header(summary, head_row, sw)
    for col, words in ((1, "Month"), (2, "MRR at month end"), (4, "Money in"), (6, "Money out"), (8, "Net MRR added")):
        book.text(summary, head_row, col, words, colour="FFFFFF", bold=True)
    first_m, last_m = head_row + 1, head_row + len(twelve)
    series = ((2, "end", book.main), (4, "in", book.main), (6, "out", RED_CHURN), (8, "net", book.mid))
    for col, key, colour in series:
        c = L(col)
        book.calc(summary, big_row, col, f"=MAX(MAX({c}{first_m}:{c}{last_m}),-MIN({c}{first_m}:{c}{last_m}))", MONEY, colour=GREY)
    for k, i in enumerate(twelve):
        r = first_m + k
        book.link(summary, r, 1, f"={P(4, i)}")
        for col, key, colour in series:
            c = L(col)
            book.link(summary, r, col, f"={P(w[key], i)}", MONEY)
            book.calc(summary, r, col + 1, f'=IFERROR(IF({c}${big_row}=0,"",REPT("█",ROUND($B${wide_row}*ABS({c}{r})/{c}${big_row},0))),"")', colour=colour, size=9)
    row = last_m + 2
    # The takeaways: each a sentence made by a formula, so it can never disagree with the sheet.
    book.section(summary, row, "The takeaways", sw)
    row += 1
    money = lambda cell: f'TEXT(ABS({cell}),"$#,##0")'
    said_month = f"'By period'!{L(2 + last)}5"
    takeaways = [f'="MRR ended "&{said_month}&" at "&TEXT({end_l},"$#,##0")&"."']
    if n > 1:
        change = f"({end_l}-{P(w['end'], last - 1)})"
        takeaways.append(f'=IF({change}>=0,"MRR rose ","MRR fell ")&{money(change)}&" on the month before."')
    takeaways.append(f'="Money in was "&{money(P(w["in"], last))}&" and money out was "&{money(P(w["out"], last))}&"."')
    if "Churn" in w and "cChurn" in w:
        takeaways.append(f'="Churn was "&{money(P(w["Churn"], last))}&", from "&TEXT({P(w["cChurn"], last)},"#,##0")&IF({P(w["cChurn"], last)}=1," customer."," customers.")')
    if n > 2:
        span = f"'By period'!{L(2)}{as_big}:{L(1 + n)}{as_big}"
        names = f"'By period'!{L(2)}5:{L(1 + n)}5"
        takeaways.append(f'=IF(ISNUMBER({P(w["net"], last)}),IF(MAX({span})=0,"Net MRR added moved more than in any earlier month in this file.","Net MRR added moved more than in any month since "&INDEX({names},1,MAX({span}))&"."),"")')
    for sentence in takeaways:
        book.calc(summary, row, 1, f'=IFERROR({sentence[1:]},"")')
        row += 1
    row += 1
    if listed and same_month:
        book.section(summary, row, f"Who moved in {words_last}", sw)
        row += 1
        crumb_row = row
        book.text(summary, row, 1, "A change under this is a rounding crumb")
        book.typed(summary, row, 2, CRUMB, "0.00")
        row += 1
        if any(e["sent"] != e["name"] for e in listed):
            book.note(summary, row, 1, "Morevy's list may say Lost, Upgrades or Downgrades. They mean Churn, Growth and Contraction.")
            row += 1
        for entry in listed:
            book.text(summary, row, 1, entry["name"], bold=True)
            book.text(summary, row, 2, "Amount", colour=GREY)
            book.text(summary, row, 3, "Share of the movement", colour=GREY)
            row += 1
            for source in list(range(entry["first"], entry["last"] + 1)) + ([entry["others"]] if entry["others"] else []):
                book.link(summary, row, 1, f"=Actuals!A{source}")
                book.link(summary, row, 2, f"=Actuals!C{source}", MONEY)
                book.calc(summary, row, 3, f'=IFERROR(B{row}/Actuals!$C${entry["total"]},"")', RATE)
                book.calc(summary, row, 4, f'=IF(ABS(B{row})<$B${crumb_row},"rounding crumb","")', colour=GREY, italic=True)
                row += 1
            if entry["cut"]:
                book.note(summary, row, 1, "Morevy's list is cut short for this movement.")
                row += 1
        row += 1
    book.section(summary, row, "What Morevy flagged", sw)
    row += 1
    # A note is a line of words from a reply's text. A piece of the reply's data is not one, and is never shown.
    flagged = [x.strip() for x in figures.get("notes", []) if isinstance(x, str) and x.strip() and x.strip()[0] not in "{["]
    if len(flagged) < len(figures.get("notes", [])):
        said.append("A note in the file was data, not words, so the workbook leaves it out. Copy each flag from the words of Morevy's reply.")
    if part:
        flagged.append(f"{month_words(part)} may be a part month, so the model ends at {words_last}. A part month's Churn is the file running out, not customers leaving.")
    for line in flagged or ["Morevy sent no flag or note for this month."]:
        book.note(summary, row, 1, line)
        row += 1
    row += 1
    if grouped:
        book.section(summary, row, f"The mix by {group_name}, {words_last}", sw)
        row += 1
        for col, words in enumerate(["Group", "MRR", "Share", "Change on the year before", "Customers"], 1):
            book.text(summary, row, col, words, colour=GREY)
        row += 1
        for group, rows in by_group.items():
            book.link(summary, row, 1, f"=Actuals!A{at[('revenue', group, 'Starting')]}")
            book.link(summary, row, 2, f"={P(rows['end'], last)}", MONEY)
            book.calc(summary, row, 3, f'=IFERROR(B{row}/{end_l},"")', RATE)
            if n > 12:
                now, then = P(rows["end"], last), P(rows["end"], last - 12)
                book.calc(summary, row, 4, f'=IF(ISNUMBER({now})*ISNUMBER({then})>0,{now}-{then},"no start")', MONEY)
            else:
                book.note(summary, row, 4, "not enough months")
            if "cend" in rows:
                book.link(summary, row, 5, f"={P(rows['cend'], last)}", COUNT)
            row += 1
        row += 1
    book.section(summary, row, "Year by year", sw)
    row += 1
    years = sorted({m[:4] for m in shown})
    year_rows = ["Beginning MRR"] + [m for m in MOVEMENTS if m in w and m != "Unchanged"] + ["Ending MRR", "% MRR growth"]
    for k, label in enumerate(year_rows):
        book.text(summary, row + 2 + k, 1, label, bold=label == "Ending MRR")
    for j, year in enumerate(years):
        col = 2 + j
        c = L(col)
        if col > sw:
            summary.column_dimensions[c].width = 18
        inside = [i for i, m in enumerate(shown) if m[:4] == year]
        a, b = inside[0], inside[-1]
        book.text(summary, row, col, year, bold=True, align="right")
        if len(inside) < 12:
            book.note(summary, row + 1, col, "part year")
        book.link(summary, row + 2, col, f"={P(w['beg'], a)}", MONEY)
        moved = [m for m in MOVEMENTS if m in w and m != "Unchanged"]
        for k, name in enumerate(moved):
            book.calc(summary, row + 3 + k, col, f"=SUM({P(w[name], a)}:{L(2 + b)}{w[name]})", MONEY)
        end_row = row + 3 + len(moved)
        book.link(summary, end_row, col, f"={P(w['end'], b)}", MONEY, bold=True)
        if len(inside) == 12:
            book.calc(summary, end_row + 1, col, f'=IFERROR(IF({c}{row + 2}=0,"no start",({c}{end_row}-{c}{row + 2})/{c}{row + 2}),"no start")', RATE)
    summary.freeze_panes = "A2"

    # ---------------------------------------------------------------- Charts: drawn from By period
    book.title(charts, "Charts: drawn from the By period tab", 14)
    book.warning(charts)
    c0, c1 = 2 + max(0, n - 24), 1 + n
    months_ref = Reference(period, min_col=c0, max_col=c1, min_row=4)

    def data(r: int) -> Reference:
        return Reference(period, min_col=c0, max_col=c1, min_row=r)

    def columns(title: str, y_title: str, rows: list[tuple[str, int, str]], line: tuple[str, int] | None, edge: bool = False):
        bar = BarChart()
        bar.type, bar.grouping, bar.overlap = "col", "stacked", 100
        bar.title, bar.height, bar.width = title, 9, 26
        if edge:
            bar.gapWidth = 0
        for name, r, colour in rows:
            s = Series(data(r), title=name)
            s.graphicalProperties.solidFill = colour
            s.graphicalProperties.line.solidFill = colour
            s.invertIfNegative = False
            bar.series.append(s)
        bar.set_categories(months_ref)
        bar.x_axis.title, bar.y_axis.title = "Month", y_title
        bar.x_axis.tickLblPos = "low"
        bar.x_axis.delete = bar.y_axis.delete = False
        if line:
            over = LineChart()
            s = Series(data(line[1]), title=line[0])
            s.graphicalProperties.line.solidFill = "111827"
            s.graphicalProperties.line.width = 22000
            s.smooth = False
            over.series.append(s)
            over.y_axis.delete = True
            bar += over
        return bar

    shades = {"New": book.main, "Returned": book.mid, "Growth": book.light, "Contraction": RED_CONTRACTION, "Churn": RED_CHURN}
    charts.add_chart(columns("Money in and money out", "MRR", [(m, w[m], shades[m]) for m in ("New", "Returned", "Growth", "Contraction", "Churn") if m in w], ("Net MRR added", w["net"])), "A4")
    anchor = 23
    if below is not None:
        people = [(lab, w[k], col) for lab, k, col in (("New customers", "cNew", book.main), ("Returned customers", "cReturned", book.light)) if k in w]
        charts.add_chart(columns("Customers", "Customers", people + [("Churned customers", below, RED_CHURN)], ("Net customers added", w["cnet"])), f"A{anchor}")
        anchor += 19
    if by_group:
        steps = max(1, len(by_group) - 1)
        over_time = [(f"Group {k + 1}", rows["end"], mix(book.main, book.light, k / steps)) for k, rows in enumerate(by_group.values())]
        over = columns("MRR over time", "MRR at month end", over_time, None, edge=True)
        # Each series takes its name from the cell that holds the group's name: a name is never typed into a chart.
        for s, group in zip(over.series, by_group):
            s.tx = SeriesLabel(strRef=StrRef(f"Actuals!$A${at[('revenue', group, 'Starting')]}"))
    else:
        over = columns("MRR over time", "MRR at month end", [("MRR at month end", w["end"], book.main)], None, edge=True)
    charts.add_chart(over, f"A{anchor}")
    anchor += 19
    if n >= 13:
        helper = anchor + 20
        book.section(charts, helper, "Helper rows for the year on year chart: net MRR added", 14)
        for k in range(12):
            book.text(charts, helper + 1, 2 + k, MONTH_NAMES[k][:3], colour=GREY, align="right")
        line = LineChart()
        line.title, line.height, line.width = "Net MRR added, year on year", 9, 26
        for j, year in enumerate(years):
            r = helper + 2 + j
            book.text(charts, r, 1, year)
            for k in range(12):
                month = f"{year}-{k + 1:02d}"
                if month in shown:
                    book.link(charts, r, 2 + k, f"={P(w['net'], shown.index(month))}", MONEY)
            s = Series(Reference(charts, min_col=2, max_col=13, min_row=r), title=year)
            newest = j == len(years) - 1
            s.graphicalProperties.line.solidFill = book.main if newest else mix(book.light, book.mid, j / max(1, len(years) - 1))
            s.graphicalProperties.line.width = 34000 if newest else 14000
            s.smooth = False
            line.series.append(s)
        line.set_categories(Reference(charts, min_col=2, max_col=13, min_row=helper + 1))
        line.x_axis.title, line.y_axis.title = "Month of the year", "Net MRR added"
        line.x_axis.tickLblPos = "low"
        line.x_axis.delete = line.y_axis.delete = False
        charts.add_chart(line, f"A{anchor}")
        for col in range(2, 14):
            charts.column_dimensions[L(col)].width = 13

    # ---------------------------------------------------------------- Cover and Record
    view = f"split by {group_name}" if grouped else "the whole business"
    named = version.get("name") or "today's figures"
    signed = "signed" if version.get("signed") else ""
    today = datetime.date.today().isoformat()
    book.title(cover, f"{workspace}: MRR model", 4)
    book.warning(cover)
    cover.column_dimensions["B"].width = 70
    lines = [
        ("What this file is", "An Excel model built from Morevy's checked monthly figures. It opens on the Summary."),
        ("Workspace", workspace),
        ("Months", f"{month_words(shown[0])} to {words_last} ({shown[0]} to {shown[last]})"),
        ("View", view),
        ("Where the figures came from", "Morevy, through its tools: get_actuals_table, get_month_movement, get_month_metrics and get_movement_drivers"),
        ("Version", f'{named}{", " + signed if signed else ""}'),
        ("Theme", theme_name),
        ("Built on", today),
    ]
    if basis:
        lines.insert(5, ("How revenue was counted", basis))
    row = 4
    for label, value in lines:
        book.text(cover, row, 1, label, bold=True)
        book.text(cover, row, 2, value)
        row += 1
    row += 1
    book.section(cover, row, "The colour key", 4)
    for words, colour, italic in (("Blue: a number typed in, copied from Morevy or a setting", BLUE, False), ("Black: a formula", "000000", False), ("Green: a formula that only points at another tab", GREEN, False), ("Grey italic: a note", GREY, True)):
        row += 1
        book.text(cover, row, 1, words, colour=colour, italic=italic)
    row += 2
    book.note(cover, row, 1, "A forecast, if this file has one, is the person's own. Morevy's numbers are on the Actuals tab only.")

    book.title(record, "Record: where this file came from", 4)
    record.column_dimensions["B"].width = 70
    row = 3
    for label, value in [("Source", "Morevy"), ("Workspace", workspace), ("Months", f"{shown[0]} to {shown[last]}"), ("The month in focus", month_words(str(whole.first.get("focus") or shown[last]))), ("View", view), ("Version", named), ("Signed or draft", signed or "not said"), ("The version's code", version.get("code") or "not sent"), ("Built on", today)]:
        book.text(record, row, 1, label, bold=True)
        book.text(record, row, 2, value)
        row += 1
    book.text(record, row, 1, "Checks", bold=True)
    book.link(record, row, 2, f'="Checks tab: "&{ALL_PASS}')
    row += 2
    for line in flagged:
        book.note(record, row, 1, line)
        row += 1

    for ws in book.wb.worksheets:
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = ws.title in ("Summary", "Cover", "Checks", "Record")
        ws.print_title_cols = "A:A"
    safe = re.sub(r"[^A-Za-z0-9-]+", "-", workspace).strip("-") or "workspace"
    out = out or f"Morevy_model_{safe}_{shown[0]}_to_{shown[last]}.xlsx"
    book.wb.save(out)
    return out, said


def work_out(path: str) -> str:
    """Have a spreadsheet app work the formulas out and save the answers into the file. Then read the Checks tab."""
    app = shutil.which("soffice") or shutil.which("libreoffice")
    if not app:
        return "not yet calculated: no spreadsheet app here to work the formulas out"
    with tempfile.TemporaryDirectory() as folder:
        try:
            subprocess.run([app, "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", folder, path], check=True, capture_output=True, timeout=180)
        except (subprocess.SubprocessError, OSError):
            return "not yet calculated: the spreadsheet app could not open the file"
        done = os.path.join(folder, os.path.basename(path))
        if not os.path.exists(done):
            return "not yet calculated: the spreadsheet app made no file"
        worked = load_workbook(done, data_only=True)
        read = worked["Checks"]
        result = read["C5"].value
        failed = [str(read.cell(row=r, column=1).value) for r in range(8, read.max_row + 1) if read.cell(row=r, column=5).value == "CHECK"]
        if result not in ("ALL PASS", "ATTENTION"):
            return "not yet calculated: the Checks tab did not work out"
        # The worked-out copy holds the formulas and their answers, so it opens with its figures showing. It takes the
        # place of the first file only when it kept every tab.
        if worked.sheetnames != load_workbook(path, read_only=True).sheetnames:
            return "not yet calculated: the spreadsheet app did not keep every tab"
        shutil.copyfile(done, path)
        return result if not failed else f"{result}: " + "; ".join(failed)


def main(argv: list[str]) -> int:
    if len(argv) < 2:
        print(__doc__)
        return 2
    with open(argv[1], encoding="utf-8") as handle:
        figures = json.load(handle)
    out, said = build(figures, argv[2] if len(argv) > 2 else None)
    print(f"file | {out}")
    for line in said:
        print(f"note | {line}")
    if not (out.lower().endswith(".xlsx") and os.path.isfile(out)):
        print("checks | not yet calculated: the file is not an .xlsx workbook")
        return 0
    print(f"checks | {work_out(out)}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
