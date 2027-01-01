"""Spreadsheet reading, reconciliation, aggregation and safe XLSX export."""
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from io import BytesIO
from math import isfinite, isclose
from zipfile import ZipFile, BadZipFile
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

MAX_FILE = 8 * 1024 * 1024
MAX_EXPANDED = 48 * 1024 * 1024
MAX_ROWS = 10000
MAX_COLS = 60


@dataclass
class Table:
    headers: list[str]
    rows: list[dict]


def read_xlsx(data: bytes, sheet: str = "") -> Table:
    """Read one worksheet; first row must contain unique nonempty text headers."""
    if not data or len(data) > MAX_FILE:
        raise ValueError("Choose an XLSX file no larger than 8 MB.")
    try:
        with ZipFile(BytesIO(data)) as archive:
            if len(archive.infolist()) > 1000 or sum(i.file_size for i in archive.infolist()) > MAX_EXPANDED:
                raise ValueError("Workbook expands beyond the safety limit.")
            if any(i.flag_bits & 1 for i in archive.infolist()):
                raise ValueError("Encrypted workbooks are not supported.")
        wb = load_workbook(BytesIO(data), read_only=True, data_only=True, keep_links=False)
    except ValueError:
        raise
    except Exception as exc:
        raise ValueError("Could not read the XLSX workbook.") from exc
    try:
        if sheet and sheet not in wb.sheetnames:
            raise ValueError(f"Worksheet not found: {sheet}")
        ws = wb[sheet] if sheet else wb.worksheets[0]
        if (ws.max_row or 0) > MAX_ROWS + 1 or (ws.max_column or 0) > MAX_COLS:
            raise ValueError("Worksheet exceeds 10,000 data rows or 60 columns.")
        iterator = ws.iter_rows(values_only=True)
        raw = next(iterator, ())
        headers = [str(x).strip() if isinstance(x, str) else "" for x in raw]
        while headers and not headers[-1]:
            headers.pop()
        if not headers or len(headers) > MAX_COLS or not all(headers) or len(set(headers)) != len(headers):
            raise ValueError("The first row must contain unique, nonempty text column names.")
        rows = []
        for i, row in enumerate(iterator, 1):
            if i > MAX_ROWS or len(row) > MAX_COLS:
                raise ValueError("Worksheet exceeds the row or column limit.")
            if any(x is not None for x in row[len(headers):]):
                raise ValueError("Found data in a column without a header.")
            if any(x is not None for x in row):
                rows.append(dict(zip(headers, row)))
        return Table(headers, rows)
    finally:
        wb.close()


def require(table, *columns):
    missing = [c for c in columns if c not in table.headers]
    if missing:
        raise ValueError("Missing columns: " + ", ".join(missing))


def normalized_key(value):
    if value is None or not str(value).strip():
        raise ValueError("All comparison keys must be nonempty.")
    return str(value).strip()


def index(table, key):
    require(table, key)
    result = {}
    for row in table.rows:
        k = normalized_key(row[key])
        if k in result:
            raise ValueError(f"Duplicate key: {k}. Choose a unique identifier.")
        result[k] = row
    return result


def same(a, b):
    if isinstance(a, bool) or isinstance(b, bool):
        return type(a) is type(b) and a == b
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return isclose(a, b, rel_tol=0, abs_tol=1e-9)
    return type(a) is type(b) and a == b


def compare(before: Table, after: Table, key: str):
    """Match rows by unique key and compare shared non-key columns."""
    left, right = index(before, key), index(after, key)
    common = [c for c in before.headers if c != key and c in after.headers]
    changes, records = [], []
    counts = dict.fromkeys(("unchanged", "changed", "added", "removed"), 0)
    for k in sorted(left.keys() | right.keys()):
        if k not in left:
            status = "added"
        elif k not in right:
            status = "removed"
        else:
            fields = [c for c in common if not same(left[k].get(c), right[k].get(c))]
            status = "changed" if fields else "unchanged"
            changes.extend([k, c, left[k].get(c), right[k].get(c)] for c in fields)
        counts[status] += 1
        records.append([k, status])
    return {"counts": counts, "records": records, "changes": changes,
            "before_only": [c for c in before.headers if c not in after.headers],
            "after_only": [c for c in after.headers if c not in before.headers]}


def aggregate(table: Table, group: str, metric: str = ""):
    """Group by cell value; count rows and optionally sum a numeric column."""
    require(table, group, *([metric] if metric else []))
    buckets = {}
    for row in table.rows:
        label = "(blank)" if row[group] is None else str(row[group])
        stat = buckets.setdefault(label, [0, 0, 0])
        stat[0] += 1
        if metric:
            value = row[metric]
            if value is None:
                continue
            if isinstance(value, bool) or not isinstance(value, (int, float)) or not isfinite(value):
                raise ValueError(f"Column '{metric}' must contain numbers or blank cells.")
            stat[1] += value
            stat[2] += 1
    headers = [group, "Rows"] + ([f"Sum: {metric}", "Numeric values"] if metric else [])
    result = [[label, *values[:3 if metric else 1]] for label, values in sorted(buckets.items())]
    totals = ["Grand total", sum(v[0] for v in buckets.values())]
    if metric:
        totals += [sum(v[1] for v in buckets.values()), sum(v[2] for v in buckets.values())]
    return headers, result, totals


def workbook(sheets):
    """Return formatted XLSX bytes. Input text is always stored as text, never formulas."""
    wb = Workbook()
    wb.remove(wb.active)
    for name, headers, rows in sheets:
        ws = wb.create_sheet(name)
        for values in [headers, *rows]:
            ws.append(values)
            for cell, value in zip(ws[ws.max_row], values):
                cell.value = value
                if isinstance(value, str):
                    cell.data_type = "s"
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="145C66")
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for col in ws.columns:
            width = max((len(str(c.value)) if c.value is not None else 0 for c in col), default=0)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(55, max(14, width + 3))
    out = BytesIO()
    wb.save(out)
    wb.close()
    return out.getvalue()


def comparison_report(before, after, key, result):
    return workbook([
        ("Summary", ["Status", "Rows"], [[k, v] for k, v in result["counts"].items()]),
        ("Records", ["Key", "Status"], result["records"]),
        ("Cell changes", ["Key", "Column", "Before", "After"], result["changes"]),
        ("Column differences", ["Side", "Column"], [["Before only", c] for c in result["before_only"]] +
         [["After only", c] for c in result["after_only"]]),
        ("Before source", before.headers, [[r.get(c) for c in before.headers] for r in before.rows]),
        ("After source", after.headers, [[r.get(c) for c in after.headers] for r in after.rows]),
    ])


def demo():
    """Generate fictional school staffing records; no personal data."""
    headers = ["School ID", "District", "Staff FTE", "Activities"]
    return (
        workbook([("Schools", headers, [["S-101", "North", 1.0, 4], ["S-102", "South", 0.5, 2],
                                        ["S-103", "North", 0.75, 3], ["S-104", "West", 1.0, 5]])]),
        workbook([("Schools", headers, [["S-101", "North", 1.0, 4], ["S-102", "South", 0.75, 3],
                                        ["S-103", "North", 0.75, 3], ["S-105", "West", 0.5, 2]])]),
    )
