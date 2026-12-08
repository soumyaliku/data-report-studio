"""Data Report Studio. Inspired by Satish Dhawale's AI-assisted data analysis project.
AI assisted development. All file processing and reporting run locally.
"""
from __future__ import annotations

import csv
import io
import math
import re
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, localcontext
from functools import partial
from itertools import chain
from pathlib import Path
from textwrap import fill

try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, simpledialog, ttk
except ImportError as exc:
    raise SystemExit("Install Python with the Tcl/Tk and IDLE component, then run this file again.") from exc

try:
    import pandas as pd
    from dateutil.parser import parse
    from matplotlib.backends.backend_agg import FigureCanvasAgg
    from matplotlib.figure import Figure
except ImportError as exc:
    if __name__ != "__main__":
        raise
    messagebox.showerror("Missing dependency", f"{exc}\nInstall pandas and matplotlib, then restart.")
    raise SystemExit(1)

APP_TITLE = "Data Report Studio"
ENGINES = {".xlsx": "openpyxl", ".xlsm": "openpyxl", ".xls": "xlrd"}
METHODS = ("Sum", "Mean", "Average", "Max", "Min", "Count", "Median")
CHARTS = ("Horizontal bar", "Vertical column", "Line", "Pie")
LIMITS = ("All groups", "Top 5", "Top 10")
KINDS = ("Auto", "Category", "Numeric", "Date")
PAGE = 100
BLANK = "(Blank)"
NUMBER = re.compile(
    r"[+-]?(?:(?:\d+|\d{1,3}(?:,\d{3})+|\d{1,2}(?:,\d{2})+,\d{3}|"
    r"\d{1,3}(?:[ \u00a0\u202f]\d{3})+)(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?"
)


def unique(base, used):
    name = base
    i = 2
    while name in used:
        name = f"{base} ({i})"
        i += 1
    return name


def clean(value):
    if value is None or pd.isna(value):
        return None
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    return str(value).strip() or None


def workbook(path):
    engine = ENGINES[path.suffix.lower()]
    options = {"formatting_info": True} if engine == "xlrd" else {}
    return pd.ExcelFile(path, engine=engine, engine_kwargs=options)


def sheets(path):
    if path.suffix.lower() == ".csv":
        return []
    if path.suffix.lower() not in ENGINES:
        raise ValueError("Choose a CSV, XLSX, XLSM or XLS file.")
    with workbook(path) as book:
        names = list(book.sheet_names)
    if not names:
        raise ValueError("This workbook has no worksheets. Choose another file.")
    return names


def excel_value(value, fmt):
    # Excel stores some identifiers as numbers with a zero-padding display format.
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if re.fullmatch(r"0{2,}", fmt or "") and value >= 0 and int(value) == value:
            return str(int(value)).zfill(len(fmt))
        if isinstance(value, float) and value.is_integer():
            return int(value)
    return value


def excel_rows(book, sheet):
    if book.engine == "openpyxl":
        ws = book.book[sheet]
        ws.reset_dimensions()
        for row in ws.rows:
            yield [excel_value(c.value, c.number_format) for c in row]
    else:
        import xlrd
        source = book.book
        ws = source.sheet_by_name(sheet)
        for i in range(ws.nrows):
            row = []
            for c in ws.row(i):
                value = c.value
                if c.ctype == xlrd.XL_CELL_DATE:
                    value = xlrd.xldate_as_datetime(value, source.datemode)
                elif c.ctype == xlrd.XL_CELL_BOOLEAN:
                    value = bool(value)
                elif c.ctype == xlrd.XL_CELL_ERROR:
                    value = xlrd.error_text_from_code.get(value, "#ERROR!")
                fmt = source.format_map.get(source.xf_list[c.xf_index].format_key)
                row.append(excel_value(value, getattr(fmt, "format_str", "")))
            yield row


def frame(rows):
    it = iter(rows)
    head = next(it, [])
    if not any(clean(v) is not None for v in head):
        raise ValueError("Put column headings in the first row, then click Read.")
    headers = []
    for i, value in enumerate(head, 1):
        headers.append(unique(clean(value) or f"Column {i}", headers))
    records = []
    for i, row in enumerate(it, 2):
        if len(row) > len(headers) and any(clean(v) is not None for v in row[len(headers):]):
            raise ValueError(f"Row {i} has more fields than the header. Check the delimiter or headings.")
        cells = [clean(v) for v in row[:len(headers)]]
        records.append(cells + [None] * (len(headers) - len(cells)))
    return pd.DataFrame(records, columns=headers, dtype=object)


class DelimiterNeeded(ValueError):
    pass


def read_data(path, sheet="", encoding="utf-8-sig", delimiter=",", confirm_single=False):
    path = Path(path)
    if path.suffix.lower() == ".csv":
        with path.open(encoding=encoding, newline="") as stream:
            rows = csv.reader(stream, delimiter=delimiter, strict=True)
            header = next(rows, [])
            if len(header) == 1 and not confirm_single:
                raise DelimiterNeeded("A single heading was found.")
            return frame(chain([header], rows))
    with workbook(path) as book:
        return frame(excel_rows(book, sheet or book.sheet_names[0]))


def number(text):
    if text is None or not NUMBER.fullmatch(text):
        return None
    try:
        return Decimal(re.sub(r"[,\s]", "", text))
    except InvalidOperation:
        return None


def day(text, day_first):
    if not text or not re.search(r"\d{4}", text):
        return None
    try:
        # Filter local calendar dates, including timestamps late on the end date.
        if re.match(r"^\d{4}[-/.]\d{1,2}[-/.]\d{1,2}(?:\D|$)", text):
            return parse(text, yearfirst=True, dayfirst=False).date()
        if re.search(r"\d{1,2}[-/.]\d{1,2}[-/.]\d{4}", text) or re.search(
            r"(?i)\b(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\b", text
        ):
            return parse(text, dayfirst=day_first, default=datetime(2000, 1, 1)).date()
    except (ValueError, OverflowError):
        pass
    return None


@dataclass
class Dataset:
    raw: pd.DataFrame
    data: pd.DataFrame
    kinds: dict
    choices: dict
    quality: list
    duplicates: int


def analyze(raw, overrides=None, day_first=True):
    data = pd.DataFrame(index=raw.index)
    kinds, choices, quality = {}, {}, []
    for col, series in raw.items():
        present = series.dropna().unique().tolist()
        kind = (overrides or {}).get(col, "Auto")
        parsed = {}
        if kind in ("Auto", "Numeric"):
            parsed = {v: number(v) for v in present}
            padded = any(re.fullmatch(r"[+-]?0\d+", v) for v in present)
            if kind == "Auto" and present and not padded and None not in parsed.values():
                kind = "Numeric"
        if kind in ("Auto", "Date"):
            parsed = {v: day(v, day_first) for v in present}
            if kind == "Auto":
                kind = "Date" if present and None not in parsed.values() else "Category"
        if kind == "Category":
            labels = {v: v for v in present}
            if BLANK in labels and series.isna().any():
                labels[BLANK] = unique(f"{BLANK} [literal]", labels)
            data[col] = series.map(labels).fillna(BLANK)
            choices[col] = sorted(data[col].unique(), key=lambda v: (v.casefold(), v))
            failed = 0
        else:
            data[col] = pd.Series([parsed.get(v) for v in series], index=raw.index, dtype=object)
            failed = int((series.notna() & data[col].isna()).sum())
        kinds[col] = kind
        quality.append((col, kind, int(series.isna().sum()), failed))
    return Dataset(raw, data, kinds, choices, quality, int(raw.duplicated().sum()))


def filtered(ds, category="", label="", field="", start="", end=""):
    data = ds.data
    if category and label:
        data = data.loc[data[category].eq(label)]
    if start or end:
        if not field:
            raise ValueError("Choose a date column for the date range.")
        try:
            bounds = [date.fromisoformat(s) if s and re.fullmatch(r"\d{4}-\d\d-\d\d", s)
                      else None for s in (start, end)]
            if any(s and b is None for s, b in zip((start, end), bounds)):
                raise ValueError
        except ValueError:
            raise ValueError("Enter each date as YYYY-MM-DD, or leave it empty.") from None
        lo, hi = bounds
        if lo and hi and lo > hi:
            raise ValueError("The end date must be on or after the start date.")
        mask = data[field].map(lambda d: d is not None and (not lo or lo <= d) and (not hi or d <= hi))
        data = data.loc[mask.astype(bool)]
    return data


@dataclass
class Report:
    group: str
    method: str
    value: str
    rows: list

    @property
    def measure(self):
        return f"{self.method} of {self.value}"


def aggregate(values, method):
    nums = values.dropna().tolist()
    if method == "Count":
        return len(nums)
    if not nums:
        return None
    if method in ("Min", "Max"):
        return (min if method == "Min" else max)(nums)
    # Allocate enough digits for exact finite sums, including mixed scales.
    with localcontext() as ctx:
        span = max(n.adjusted() for n in nums) - min(n.as_tuple().exponent for n in nums)
        ctx.prec = max(34, span + len(str(len(nums))) + 3)
        if method == "Median":
            nums.sort()
            m = len(nums) // 2
            return nums[m] if len(nums) % 2 else (nums[m-1] + nums[m]) / 2
        total = sum(nums, Decimal(0))
        return total if method == "Sum" else total / len(nums)


def build_report(ds, data, group, method, value):
    if ds.kinds.get(group) != "Category" or ds.kinds.get(value) != "Numeric" or method not in METHODS:
        raise ValueError("Choose a category, aggregation and numeric column. Use Data quality to change types.")
    rows = [(k, aggregate(v, method)) for k, v in data.groupby(group, sort=False)[value]]
    rows.sort(key=lambda r: (r[0].casefold(), r[0]))
    # Stable sorting retains the label order for tied measures.
    rows.sort(key=lambda r: (r[1] is not None, r[1] if r[1] is not None else 0), reverse=True)
    return Report(group, method, value, rows)


def chart_rows(report, kind, limit):
    rows = [(k, v) for k, v in report.rows if v is not None]
    if kind == "Pie":
        if any(v < 0 for _, v in rows):
            raise ValueError("Pie charts cannot show negative values. Choose a bar, column or line chart.")
        rows = [(k, v) for k, v in rows if v > 0]
    if not rows:
        raise ValueError("A pie needs a positive value." if kind == "Pie" else "No numeric results to plot.")
    n = len(rows) if limit == "All groups" else int(limit.split()[1])
    shown = rows[:n]
    if kind == "Pie" and len(rows) > n:
        used = {k for k, _ in report.rows}
        other = unique("Other (remaining)" if "Other" in used else "Other", used)
        shown.append((other, sum(v for _, v in rows[n:])))
    return shown


def chart_png(report, kind, limit):
    rows = chart_rows(report, kind, limit)
    names = [fill(k, 27) for k, _ in rows]
    scale = max(abs(v) for _, v in rows) if kind == "Pie" else 1
    vals = [float(v / scale) for _, v in rows]
    if not all(math.isfinite(v) for v in vals):
        raise ValueError("A result exceeds the chart's numeric range. Filter the report and retry.")
    n = len(rows)
    horizontal = kind == "Horizontal bar"
    # Sparse ticks keep All groups useful even with high-cardinality categories.
    step = max(1, math.ceil(n / (32 if horizontal else 18)))
    ticks = list(range(0, n, step))
    height = max(4.4, min(13, 2 + sum(names[i].count("\n") + 1 for i in ticks) * .26))
    fig = Figure(figsize=(9, height), dpi=100, layout="constrained")
    FigureCanvasAgg(fig)
    ax = fig.subplots()
    ax.set_title(fill(f"{report.measure} by {report.group}", 66), loc="left", weight="bold")
    if kind == "Pie":
        wedges, _ = ax.pie(vals, startangle=90)
        # The legend keeps percentages off narrow slices.
        total = sum(vals)
        labels = [f"{k}  ({v/total:.1%})" for k, v in zip(names, vals)]
        if n > 30:
            fig.set_figheight(min(60, 3 + sum(s.count("\n") + 1 for s in labels) * .16))
        ax.legend(wedges, labels, title=report.group, loc="center left",
                  bbox_to_anchor=(.99, .5), fontsize=8)
    else:
        if horizontal:
            ax.barh(range(n), vals, color="#2366a4")
            ax.invert_yaxis()
            ax.set_yticks(ticks, [names[i] for i in ticks], fontsize=8)
            ax.set(xlabel=report.measure, ylabel=report.group)
        else:
            if kind == "Line":
                ax.plot(range(n), vals, color="#176d64", marker="o" if n <= 60 else None)
            else:
                ax.bar(range(n), vals, color="#2366a4")
            ax.set_xticks(ticks, [names[i] for i in ticks], rotation=45, ha="right", fontsize=8)
            ax.set(xlabel=report.group, ylabel=report.measure)
        ax.grid(axis="x" if horizontal else "y", alpha=.2)
        ax.set_axisbelow(True)
    output = io.BytesIO()
    fig.savefig(output, format="png")
    return output.getvalue()


def csv_label(text):
    return "'" + text if text.lstrip().startswith(("=", "+", "-", "@")) or text.startswith(("\t", "\r", "\n")) else text


def excel_number(value):
    if value is None or isinstance(value, int):
        return value
    f = float(value)
    if math.isfinite(f) and Decimal(format(f, ".15g")) == value and (not f or abs(f) >= 2.225074e-308):
        return f
    return str(value)


def write_output(stream, ext, report, png=None):
    if ext == ".png":
        stream.write(png)
        return
    headers = (report.group, report.measure)
    if ext == ".csv":
        wrapper = io.TextIOWrapper(stream, encoding="utf-8-sig", newline="")
        try:
            writer = csv.writer(wrapper)
            writer.writerow([csv_label(h) for h in headers])
            writer.writerows((csv_label(k), v) for k, v in report.rows)
            wrapper.flush()
        finally:
            wrapper.detach()
        return
    from openpyxl import Workbook
    from openpyxl.styles import Font
    book = Workbook()
    ws = book.active
    ws.title = "Report"
    if len(report.rows) > 1048575:
        raise ValueError("This report exceeds the Excel row limit. Export CSV instead.")
    def put(row, col, value):
        if isinstance(value, str) and len(value) > 32767:
            raise ValueError("A label exceeds the Excel cell limit. Export CSV instead.")
        cell = ws.cell(row, col, value)
        if isinstance(value, str):
            cell.data_type = "s"
        return cell
    for i, h in enumerate(headers, 1):
        put(1, i, h).font = Font(bold=True, color="185482")
    for i, (label, value) in enumerate(report.rows, 2):
        put(i, 1, label)
        put(i, 2, excel_number(value))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for i, letter in enumerate("AB"):
        width = max((len(str(row[i])) for row in report.rows), default=0)
        ws.column_dimensions[letter].width = min(64, max(15, len(headers[i])+2, width+2))
    book.save(stream)


def export_new(target, ext, report, png=None):
    # Exclusive creation makes concurrent and repeated saves collision-safe.
    i = 1
    while True:
        path = target if i == 1 else target.with_name(f"{target.stem} ({i}){ext}")
        try:
            stream = path.open("xb")
            break
        except FileExistsError:
            i += 1
    try:
        with stream:
            write_output(stream, ext, report, png)
    except BaseException:
        path.unlink(missing_ok=True)
        raise
    return path.resolve()


def output_name(source, sheet, report, ext):
    def part(s):
        return re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", s)[:32].strip(" .") or "field"
    parts = [source.stem, sheet, report.measure, "by", report.group]
    return "Report_" + "_".join(part(s) for s in parts if s) + ext


def grid_table(parent):
    box = ttk.Frame(parent)
    box.pack(fill="both", expand=True)
    tree = ttk.Treeview(box, show="headings", height=7)
    for axis, side in (("y", "right"), ("x", "bottom")):
        bar = ttk.Scrollbar(box, orient="vertical" if axis == "y" else "horizontal",
                            command=getattr(tree, axis + "view"))
        bar.pack(side=side, fill=axis)
        tree.configure(**{axis + "scrollcommand": bar.set})
    tree.pack(fill="both", expand=True)
    return tree


def show_table(tree, headers=(), rows=(), right=()):
    tree.delete(*tree.get_children())
    ids = [f"c{i}" for i in range(len(headers))]
    tree.configure(columns=ids)
    for i, (key, title) in enumerate(zip(ids, headers)):
        anchor = "e" if i in right else "w"
        tree.heading(key, text=title, anchor=anchor)
        width = max(125, min(320, 20 + 8 * len(title)))
        tree.column(key, width=width, minwidth=min(width, 140), anchor=anchor, stretch=True)
    for row in rows:
        tree.insert("", "end", values=tuple("" if v is None else str(v) for v in row))


def button(parent, label, action, style="TButton"):
    widget = ttk.Button(parent, text=label, command=action, style=style, takefocus=True)
    widget.pack(side="left", padx=3, pady=3)
    return widget


def strip(parent):
    box = ttk.Frame(parent)
    box.pack(fill="x", pady=2)
    return box


class Studio:
    def __init__(self, root):
        self.root = root
        root.title(APP_TITLE)
        root.geometry("1160x680")
        root.minsize(940, 560)
        style = ttk.Style(root)
        style.theme_use("clam")
        style.configure("TButton", padding=(8, 5))
        for name, normal, hover in (("Slate", "#42546a", "#334257"), ("Blue", "#195ea0", "#114b83"),
                                    ("Green", "#146341", "#0e5033")):
            key = name + ".TButton"
            style.configure(key, foreground="white", background=normal, focuscolor="white")
            style.map(key, background=[("disabled", "#e0e5ea"), ("active", hover)],
                      foreground=[("disabled", "#515d67")])
        self.pool = ThreadPoolExecutor(max_workers=1)
        self.busy = False
        self.path = self.ds = self.report = self.png = self.photo = None
        self.count_job = self.timer = None
        self.revision = self.page = 0
        self.overrides = {}
        self.day_first = True
        self.var, self.widget, self.buttons = {}, {}, {}
        self.body = ttk.Frame(root, padding=10)
        self.body.pack(fill="both", expand=True)
        heading = ttk.Label(self.body, text=APP_TITLE, anchor="center",
                            font=("Segoe UI", 18, "bold"), foreground="#24364a")
        heading.pack(fill="x", pady=(0, 6))
        source = strip(self.body)
        self.add_button(source, "Browse", self.browse, "Slate")
        self.filename = ttk.Label(source, text="Choose a sales or operations file", width=32)
        self.filename.pack(side="left", padx=6)
        self.control(source, "sheet", "Worksheet", 22, ())
        self.add_button(source, "Read", self.read, "Blue")
        self.add_button(source, "Data quality", self.quality)
        self.info = ttk.Label(self.body, text="CSV • XLSX • XLSM • XLS")
        self.info.pack(anchor="w", pady=4)
        filters = ttk.LabelFrame(self.body, text="Filters", padding=4)
        filters.pack(fill="x")
        row = strip(filters)
        for key, label, width, options in (
            ("category", "Category", 15, ()), ("label", "Value", 17, ()),
            ("date", "Date column", 15, ()), ("start", "From · YYYY-MM-DD", 12, None),
            ("end", "Through · YYYY-MM-DD", 12, None)
        ):
            self.control(row, key, label, width, options)
        self.add_button(row, "Clear Filters", self.clear_filters)
        self.matches = ttk.Label(filters, text="Read a file to filter its rows.")
        self.matches.pack(anchor="w", padx=4)
        row = strip(self.body)
        for key, label, width, options in (
            ("group", "Group By", 22, ()), ("method", "Aggregation", 12, METHODS),
            ("value", "Value Column", 22, ())
        ):
            self.control(row, key, label, width, options)
        self.add_button(row, "Preview Report", self.preview, "Blue")
        self.tabs = ttk.Notebook(self.body)
        self.tabs.pack(fill="both", expand=True, pady=4)
        self.tabs_list = []
        for title in ("Data Preview", "Report Preview", "Chart Preview"):
            tab = ttk.Frame(self.tabs, padding=6)
            self.tabs.add(tab, text=title)
            self.tabs_list.append(tab)
        data_tab, report_tab, chart_tab = self.tabs_list
        self.quality_text = ttk.Label(data_tab, text="Read a file to preview its first 100 rows.")
        self.quality_text.pack(anchor="w", pady=3)
        self.raw_table = grid_table(data_tab)
        row = strip(report_tab)
        self.add_button(row, "Previous", lambda: self.display_page(-1))
        self.page_text = ttk.Label(row, text="No report yet")
        self.page_text.pack(side="left", padx=5)
        self.add_button(row, "Next", lambda: self.display_page(1))
        for label, ext in (("Export Excel", ".xlsx"), ("Export CSV", ".csv")):
            self.add_button(row, label, partial(self.export, ext), "Green")
        self.report_table = grid_table(report_tab)
        row = strip(chart_tab)
        self.control(row, "chart", "Chart type", 17, CHARTS)
        self.control(row, "limit", "Show", 12, LIMITS)
        self.add_button(row, "Preview Chart", self.preview_chart, "Blue")
        self.add_button(row, "Export PNG", partial(self.export, ".png"), "Green")
        self.canvas = tk.Canvas(chart_tab, bg="white", highlightthickness=0)
        for axis, side in (("x", "bottom"), ("y", "right")):
            bar = ttk.Scrollbar(chart_tab, orient="horizontal" if axis == "x" else "vertical",
                                command=getattr(self.canvas, axis+"view"))
            bar.pack(side=side, fill=axis)
            self.canvas.configure(**{axis+"scrollcommand": bar.set})
        self.canvas.pack(fill="both", expand=True)
        footer = strip(self.body)
        self.progress = ttk.Progressbar(footer, mode="indeterminate", length=80)
        self.progress.pack(side="right")
        self.status = tk.StringVar(value="Click Browse to choose a file.")
        ttk.Label(footer, textvariable=self.status, wraplength=830).pack(side="left")
        self.refresh()
        root.protocol("WM_DELETE_WINDOW", self.close)

    def add_button(self, parent, label, action, color=""):
        self.buttons[label] = button(parent, label, action, color+".TButton" if color else "TButton")

    def control(self, parent, key, label, width, options):
        cell = ttk.Frame(parent)
        cell.pack(side="left", padx=4)
        ttk.Label(cell, text=label).pack(anchor="w")
        var = self.var[key] = tk.StringVar()
        if options is None:
            widget = ttk.Entry(cell, width=width, textvariable=var)
            var.trace_add("write", lambda *_: self.changed(key))
        else:
            widget = ttk.Combobox(cell, width=width, textvariable=var, values=options, state="readonly")
            if options:
                widget.current(0)
            widget.bind("<<ComboboxSelected>>", lambda _: self.changed(key))
        self.widget[key] = widget
        widget.pack()

    def get(self, key):
        return self.var[key].get()

    def options(self, key, values, default=""):
        self.widget[key].configure(values=tuple(values))
        self.var[key].set(default)

    def refresh(self):
        loaded = self.ds is not None
        ready = self.report is not None and bool(self.report.rows)
        ok = {
            "Browse": True, "Read": self.path is not None, "Data quality": loaded,
            "Clear Filters": loaded, "Preview Report": loaded and self.get("group") and self.get("value"),
            "Previous": ready and self.page > 0, "Next": ready and (self.page+1)*PAGE < len(self.report.rows),
            "Export Excel": ready, "Export CSV": ready, "Preview Chart": ready,
            "Export PNG": self.png is not None,
        }
        for key, w in self.buttons.items():
            w.state(["!disabled" if ok[key] and not self.busy else "disabled"])
        for key, w in self.widget.items():
            enabled = loaded
            if key == "sheet":
                enabled = self.path is not None and bool(w.cget("values"))
            elif key == "label":
                enabled = loaded and bool(self.get("category"))
            elif key in ("chart", "limit"):
                enabled = ready
            mode = "normal" if key in ("start", "end") else "readonly"
            w.configure(state=mode if enabled and not self.busy else "disabled")

    def job(self, message, work, done, failed=None):
        if self.busy:
            return
        self.busy = True
        self.refresh()
        self.status.set(message)
        self.progress.start(12)
        future = self.pool.submit(work)
        def poll():
            if not future.done():
                self.root.after(45, poll)
                return
            self.busy = False
            self.progress.stop()
            self.refresh()
            try:
                result = future.result()
            except Exception as exc:
                (failed or self.error)(exc)
            else:
                try:
                    done(result)
                except Exception as exc:
                    self.error(exc)
            self.refresh()
        self.root.after(45, poll)

    def error(self, exc):
        msg = str(exc) or type(exc).__name__
        if isinstance(exc, ImportError):
            msg += "\nInstall openpyxl and xlrd in the environment used to run this app."
        self.status.set("Check the settings or choose another file, then retry.")
        messagebox.showerror("Data Report Studio", msg, parent=self.root)

    def drop_chart(self):
        self.png = self.photo = None
        self.canvas.delete("all")
        self.canvas.configure(scrollregion=(0, 0, 0, 0))

    def drop_report(self):
        self.report = None
        self.page = 0
        self.drop_chart()
        show_table(self.report_table)
        self.page_text.configure(text="Preview a report to see groups.")

    def clear_source(self):
        self.ds = None
        self.revision += 1
        self.overrides = {}
        self.drop_report()
        show_table(self.raw_table)
        for key in ("category", "label", "date", "group", "value"):
            self.options(key, ())
        for key in ("start", "end"):
            self.var[key].set("")
        self.info.configure(text="Click Read to inspect this source.")
        self.quality_text.configure(text="Data preview is empty.")
        self.matches.configure(text="Read a file to filter its rows.")
        self.tabs.select(0)
        self.refresh()

    def browse(self):
        name = filedialog.askopenfilename(parent=self.root, filetypes=[
            ("Sales and operations data", "*.csv *.xlsx *.xlsm *.xls"), ("All files", "*.*")])
        if not name:
            return
        self.path = None
        self.clear_source()
        path = Path(name)
        self.filename.configure(text=path.name)
        self.options("sheet", ())
        def selected(names):
            self.path = path
            self.options("sheet", names, names[0] if names else "")
            self.status.set("Click Read to load this worksheet." if names else "Click Read to load the CSV.")
        self.job("Inspecting file…", lambda: sheets(path), selected)

    def read(self, encoding="utf-8-sig", delimiter=",", confirm_single=False):
        path, sheet = self.path, self.get("sheet")
        self.clear_source()
        def failed(exc):
            if isinstance(exc, UnicodeDecodeError) and encoding != "cp1252":
                if messagebox.askyesno("CSV encoding", "UTF-8 decoding failed. Retry with Windows-1252?"):
                    self.read("cp1252", delimiter, confirm_single)
                else:
                    self.status.set("Read cancelled. Choose another file or retry.")
            elif isinstance(exc, DelimiterNeeded):
                answer = simpledialog.askstring("CSV delimiter",
                    "One heading found. Enter comma, semicolon, tab, pipe, a character, or single to keep one column.",
                    parent=self.root)
                if answer is None:
                    self.status.set("Read cancelled. Choose another file or retry.")
                    return
                word = answer.strip().lower()
                sep = {"comma": ",", "semicolon": ";", "tab": "\t", "pipe": "|", "single": delimiter}.get(word, answer)
                if len(sep) != 1 or sep in "\r\n":
                    self.error(ValueError("Enter one delimiter character or its listed name, then retry Read."))
                else:
                    self.read(encoding, sep, word == "single")
            else:
                self.error(exc)
        first = self.day_first
        self.job("Reading and checking all rows…",
                 lambda: analyze(read_data(path, sheet, encoding, delimiter, confirm_single), day_first=first),
                 self.loaded, failed)

    def loaded(self, ds, keep_settings=False):
        self.ds = ds
        self.drop_report()
        cats = list(ds.choices)
        dates = [k for k in ds.kinds if ds.kinds[k] == "Date"]
        nums = [k for k in ds.kinds if ds.kinds[k] == "Numeric"]
        def select(key, values, default=""):
            old = self.get(key)
            self.options(key, values, old if keep_settings and old in values else default)
        old_date = self.get("date")
        select("group", cats, cats[0] if cats else "")
        select("value", nums, nums[0] if nums else "")
        select("category", [""] + cats)
        select("label", [""] + ds.choices.get(self.get("category"), []))
        select("date", [""] + dates, "" if keep_settings else (dates[0] if dates else ""))
        if not keep_settings or self.get("date") != old_date:
            self.var["start"].set("")
            self.var["end"].set("")
        self.schedule_count()
        suffix = f"  •  {self.get('sheet')}" if self.get("sheet") else ""
        self.info.configure(text=f"{self.path.name}{suffix}  •  {len(ds.raw):,} data rows  •  {len(ds.kinds)} columns")
        missing = sum(row[2] for row in ds.quality)
        failed = sum(row[3] for row in ds.quality)
        self.quality_text.configure(text=f"First {min(100,len(ds.raw))} rows   |   {missing:,} missing cells   |   "
                                        f"{ds.duplicates:,} duplicate rows   |   {failed:,} failed conversions")
        show_table(self.raw_table, ds.raw.columns, ds.raw.head(100).itertuples(index=False, name=None))
        self.tabs.select(0)
        self.status.set("Header only. Choose a file containing data rows." if ds.raw.empty else
                        "Review Data quality, choose your report fields, then click Preview Report.")
        self.refresh()

    def quality(self):
        ds = self.ds
        win = tk.Toplevel(self.root)
        win.title("Data quality and column types")
        win.geometry("740x415")
        win.transient(self.root)
        win.grab_set()
        body = ttk.Frame(win, padding=10)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text=f"{ds.duplicates:,} duplicate rows (additional occurrences). All rows are retained.").pack(anchor="w")
        ttk.Label(body, text="Missing counts refer to source cells. Failed counts refer to nonblank values lost in conversion.").pack(anchor="w")
        row = strip(body)
        def combo(label, values, default, width):
            cell = ttk.Frame(row)
            cell.pack(side="left", padx=3)
            ttk.Label(cell, text=label).pack(anchor="w")
            w = ttk.Combobox(cell, values=tuple(values), state="readonly", width=width)
            w.set(default)
            w.pack()
            return w
        col = combo("Column", ds.kinds, next(iter(ds.kinds)), 20)
        kind = combo("Treat as", KINDS, self.overrides.get(col.get(), "Auto"), 12)
        order = combo("Ambiguous dates", ("Day first", "Month first"),
                      "Day first" if self.day_first else "Month first", 13)
        col.bind("<<ComboboxSelected>>", lambda _: kind.set(self.overrides.get(col.get(), "Auto")))
        def apply():
            overrides = {**self.overrides, col.get(): kind.get()}
            first = order.get() == "Day first"
            win.destroy()
            self.drop_report()
            self.revision += 1
            def applied(result):
                self.overrides, self.day_first = overrides, first
                self.loaded(result, keep_settings=True)
            self.job("Rechecking types against the original values…",
                     lambda: analyze(ds.raw, overrides, first), applied)
        button(row, "Apply types", apply, "Blue.TButton")
        button(row, "Close", win.destroy)
        table = grid_table(body)
        show_table(table, ("Column", "Type", "Missing cells", "Failed conversions"), ds.quality, (2, 3))

    def changed(self, key):
        if key == "sheet":
            self.clear_source()
            self.status.set("Click Read to load this worksheet.")
            return
        if self.ds is None:
            return
        if key in ("chart", "limit"):
            self.drop_chart()
            self.status.set("Click Preview Chart to render the new chart settings.")
        else:
            self.drop_report()
            if key == "category":
                self.options("label", [""] + self.ds.choices.get(self.get(key), []))
            if key in ("category", "label", "date", "start", "end"):
                self.schedule_count()
            self.status.set("Click Preview Report to calculate the current selection.")
        self.refresh()

    def clear_filters(self):
        self.var["category"].set("")
        self.options("label", ())
        self.var["start"].set("")
        self.var["end"].set("")
        self.changed("category")

    def filter_args(self):
        return tuple(self.get(k) for k in ("category", "label", "date", "start", "end"))

    def schedule_count(self):
        self.revision += 1
        version, ds, args = self.revision, self.ds, self.filter_args()
        if self.timer:
            self.root.after_cancel(self.timer)
            self.timer = None
        if self.count_job:
            self.count_job.cancel()
        if not args[1] and not any(args[3:]):
            self.set_count(len(ds.raw))
            return
        self.matches.configure(text="Checking filters…")
        def start():
            self.timer = None
            future = self.count_job = self.pool.submit(lambda: len(filtered(ds, *args)))
            def poll():
                if version != self.revision:
                    return
                if not future.done():
                    self.root.after(60, poll)
                    return
                try:
                    self.set_count(future.result())
                except Exception as exc:
                    self.matches.configure(text=str(exc))
            poll()
        self.timer = self.root.after(250, start)

    def set_count(self, n):
        self.matches.configure(text=f"{n:,} of {len(self.ds.raw):,} rows included." if n else
                               "0 rows included. Clear filters or check the source data.")

    def preview(self):
        self.drop_report()
        ds, args = self.ds, self.filter_args()
        settings = tuple(self.get(k) for k in ("group", "method", "value"))
        def work():
            subset = filtered(ds, *args)
            return len(subset), build_report(ds, subset, *settings)
        def done(result):
            count, self.report = result
            self.set_count(count)
            self.display_page(0)
            self.tabs.select(1)
            self.status.set("Report ready. Export all groups or open Chart Preview." if count else
                            "No rows match. Clear or adjust the filters and preview again.")
        self.job("Grouping filtered rows…", work, done)

    def display_page(self, delta):
        self.page += delta
        r = self.report
        start = self.page * PAGE
        show_table(self.report_table, (r.group, r.measure), r.rows[start:start+PAGE], (1,))
        pages = math.ceil(len(r.rows)/PAGE)
        self.page_text.configure(text=f"Page {self.page+1} of {pages} • {len(r.rows):,} groups" if pages else "No matching rows")
        self.refresh()

    def preview_chart(self):
        self.drop_chart()
        make = partial(chart_png, self.report, self.get("chart"), self.get("limit"))
        def done(png):
            self.photo = tk.PhotoImage(data=png, format="png", master=self.root)
            self.canvas.create_image(0, 0, anchor="nw", image=self.photo)
            self.canvas.configure(scrollregion=self.canvas.bbox("all"))
            self.canvas.xview_moveto(0)
            self.canvas.yview_moveto(0)
            self.png = png
            self.status.set("Chart ready. Export PNG saves this preview.")
        self.job("Rendering chart…", make, done)

    def export(self, ext, target=None):
        report, png = self.report, self.png
        if not report or not report.rows or (ext == ".png" and png is None):
            self.status.set("Preview the current settings before exporting.")
            return
        target = target or self.path.with_name(output_name(self.path, self.get("sheet"), report, ext))
        def failed(exc):
            self.status.set("Export failed. Choose a writable destination or another format.")
            if messagebox.askyesno("Export failed", f"{exc}\n\nChoose another location with Save As?", parent=self.root):
                name = filedialog.asksaveasfilename(parent=self.root, initialfile=target.name,
                    defaultextension=ext, filetypes=[(ext[1:].upper(), "*"+ext)])
                if name:
                    self.export(ext, Path(name).with_suffix(ext))
        def done(path):
            self.status.set(f"Saved {path.name}")
            messagebox.showinfo("Export complete", str(path), parent=self.root)
        self.job("Writing export…", partial(export_new, target, ext, report, png), done, failed)

    def close(self):
        if self.busy:
            self.status.set("Finishing the current operation. Close the window when it completes.")
            return
        self.pool.shutdown(wait=False, cancel_futures=True)
        self.root.destroy()


if __name__ == "__main__":
    window = tk.Tk()
    Studio(window)
    window.mainloop()
