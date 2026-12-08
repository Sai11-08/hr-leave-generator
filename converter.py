"""Convert a 'Monthly Detailed Attendance Report' Excel export into LeaveEntries rows.

Report layout (per sheet):
    row: 'Monthly Detailed Attendance Report(<company>)'
    row: '26-Nov-2026 to 04-Dec-2026'            <- date range of the report
    then one block per employee:
        'EmployeeCode ' ... <code> ... 'EmployeeName ' ... <name>
        ''  '26-Thu' '27-Fri' ...                 <- day header
        'Total Present - ...'                     <- summary
        'Shift' / 'In Time' / 'Out Time' / ... / 'Status'

Rule: every day whose Status is exactly 'A' (absent) becomes LOP. Consecutive
absent days are merged into one FromDate..ToDate range; any non-absent day
(including WO) breaks the range.
"""

from __future__ import annotations

import csv
import io
import re
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from typing import BinaryIO, Iterable

import openpyxl

OUTPUT_COLUMNS = [
    "EmployeeCode", "LeaveStatus", "LeaveCode", "FromDate", "ToDate",
    "IsApproved", "ApprovedBy", "Remarks", "Reason", "Session",
]

# Employee codes never converted to leave entries (HR decision).
DEFAULT_EXCLUDE_CODES = [
    "2862", "5015", "5016", "5017", "10060", "10063", "10074",
    "10077", "10102", "10103", "10106", "10109", "10110",
]
# Sheets that are not calculated (HR decision).
DEFAULT_SKIP_SHEETS = ["Sheet1"]

DATE_RANGE_RE =re.compile(r"(\d{1,2}-[A-Za-z]{3}-\d{4})\s*to\s*(\d{1,2}-[A-Za-z]{3}-\d{4})")
DAY_HEADER_RE = re.compile(r"^(\d{1,2})-[A-Za-z]{3}$")


@dataclass
class Employee:
    sheet: str
    code: str
    name: str
    days: list[date]
    statuses: list[str]

    def absent_ranges(self, absent_statuses: set[str]) -> list[tuple[date, date]]:
        ranges: list[tuple[date, date]] = []
        start = prev = None
        for d, s in zip(self.days, self.statuses):
            if s in absent_statuses:
                if start is None:
                    start = d
                prev = d
            elif start is not None:
                ranges.append((start, prev))
                start = None
        if start is not None:
            ranges.append((start, prev))
        return ranges


@dataclass
class Settings:
    absent_statuses: set[str] = field(default_factory=lambda: {"A"})
    code_pattern: str = ""                  # optional regex; empty = all codes
    exclude_codes: set[str] = field(default_factory=lambda: set(DEFAULT_EXCLUDE_CODES))
    sheets: set[str] | None = None          # None = all sheets
    leave_status: str = "1"
    leave_code: str = "LOP"
    is_approved: str = "TRUE"
    approved_by: str = "HR Team"
    remarks: str = "LOP"
    reason: str = "Attendance not regularized"
    session: str = "All"


def _clean(v) -> str:
    return "" if v is None else str(v).strip()


def _report_dates(rows: list[tuple]) -> tuple[date, date] | None:
    for r in rows[:10]:
        for v in r:
            m = DATE_RANGE_RE.search(_clean(v))
            if m:
                f = lambda s: datetime.strptime(s, "%d-%b-%Y").date()
                return f(m.group(1)), f(m.group(2))
    return None


def _map_day_headers(headers: list[str], start: date, end: date) -> list[date]:
    """Map '26-Thu', '27-Fri', ... onto real dates by walking the report range."""
    out, cur = [], start
    for h in headers:
        m = DAY_HEADER_RE.match(h)
        if not m:
            raise ValueError(f"Unexpected day header {h!r}")
        day = int(m.group(1))
        while cur <= end and cur.day != day:
            cur += timedelta(days=1)
        if cur > end:
            raise ValueError(f"Day header {h!r} is outside {start}..{end}")
        out.append(cur)
        cur += timedelta(days=1)
    return out


def parse_workbook(file: str | BinaryIO) -> list[Employee]:
    wb = openpyxl.load_workbook(file, read_only=True, data_only=True)
    employees: list[Employee] = []
    for ws in wb.worksheets:
        rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
        rng = _report_dates(rows)
        if rng is None:
            continue  # empty / unrelated sheet
        start, end = rng
        for i, r in enumerate(rows):
            cells = [_clean(v) for v in r]
            if "EmployeeCode" not in cells:
                continue
            k = cells.index("EmployeeCode")
            rest = [c for c in cells[k + 1:] if c]
            if "EmployeeName" in rest:
                n = rest.index("EmployeeName")
                code = rest[0] if n > 0 else ""
                name = rest[n + 1] if n + 1 < len(rest) else ""
            else:
                code, name = (rest[0] if rest else ""), ""
            if not code:
                continue

            header = [_clean(v) for v in rows[i + 1]]
            day_cols = [j for j, v in enumerate(header) if DAY_HEADER_RE.match(v)]
            days = _map_day_headers([header[j] for j in day_cols], start, end)

            statuses = None
            for j in range(i + 2, min(i + 20, len(rows))):
                lab = _clean(rows[j][k]) if k < len(rows[j]) else ""
                if lab == "EmployeeCode":
                    break
                if lab == "Status":
                    statuses = [_clean(rows[j][c]) if c < len(rows[j]) else "" for c in day_cols]
                    break
            if statuses is None:
                raise ValueError(f"No Status row found for employee {code} on sheet {ws.title}")
            employees.append(Employee(ws.title, code, name, days, statuses))
    return employees


def build_entries(employees: Iterable[Employee], s: Settings) -> list[dict]:
    pat = re.compile(s.code_pattern, re.IGNORECASE) if s.code_pattern else None
    out = []
    for e in employees:
        if s.sheets is not None and e.sheet not in s.sheets:
            continue
        if pat and not pat.search(e.code):
            continue
        if e.code in s.exclude_codes:
            continue
        for frm, to in e.absent_ranges(s.absent_statuses):
            out.append({
                "EmployeeCode": e.code,
                "LeaveStatus": s.leave_status,
                "LeaveCode": s.leave_code,
                "FromDate": frm.isoformat(),
                "ToDate": to.isoformat(),
                "IsApproved": s.is_approved,
                "ApprovedBy": s.approved_by,
                "Remarks": s.remarks,
                "Reason": s.reason,
                "Session": s.session,
                # extra info for the UI only (not written to CSV)
                "_Name": e.name,
                "_Sheet": e.sheet,
            })
    return out


def to_csv(entries: Iterable[dict]) -> str:
    buf = io.StringIO()
    w = csv.DictWriter(buf, fieldnames=OUTPUT_COLUMNS, extrasaction="ignore", lineterminator="\n")
    w.writeheader()
    for e in entries:
        w.writerow(e)
    return buf.getvalue()
