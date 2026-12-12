"""
Check-in: append a practice session row to the month sheet of the
training_sessions_<year>.xlsx workbook, via Excel COM so formulas,
formatting and cached values are preserved.
"""

import os
import re
from datetime import date, datetime

from main import EXCEL_PATH, HEBREW_MONTHS

# Some older sheets use "הכנסה צפויה לפני קיזוז:" above the final "הכנסה צפויה:" row.
FOOTER_LABEL = "הכנסה צפויה:"
FOOTER_LABEL_PREFIX = "הכנסה צפויה"
DEFAULT_TIME_OF_DAY = "בוקר"
TIME_OF_DAY_OPTIONS = ["בוקר", "צהריים", "ערב"]

# date.weekday(): Monday == 0
HEBREW_WEEKDAYS = ["שני", "שלישי", "רביעי", "חמישי", "שישי", "שבת", "ראשון"]

_EXCEL_EPOCH = date(1899, 12, 30)
_FIRST_DATA_ROW = 2
_DATE_COL, _DAY_COL, _TIME_COL = 1, 2, 3
_INCOME_COL = 2


class CheckinError(RuntimeError):
    pass


def workbook_path_for_year(year: int) -> str:
    return os.path.join(os.path.dirname(EXCEL_PATH), f"training_sessions_{year}.xlsx")


def month_sheet_name(month: int) -> str:
    return list(HEBREW_MONTHS.values())[month - 1]


def _find_sheet_name(sheet_names, month: int):
    """Match the month sheet by full name or abbreviation (older files use Jan, Sept, ...)."""
    full = month_sheet_name(month).lower()
    candidates = {full, full[:3]}
    if full == "september":
        candidates.add("sept")
    for name in sheet_names:
        if name.strip().lower() in candidates:
            return name
    return None


def _to_date(value):
    """Convert an Excel cell value (COM datetime, serial number or dd.mm.yyyy text) to a date, else None."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return date.fromordinal(_EXCEL_EPOCH.toordinal() + int(value))
    if isinstance(value, str):
        for fmt in ("%d.%m.%Y", "%d/%m/%Y"):
            try:
                return datetime.strptime(value.strip(), fmt).date()
            except ValueError:
                pass
    return None


def _open_workbook(path):
    """Return (excel_app, workbook, opened_wb, started_app)."""
    import win32com.client

    started_app = False
    try:
        app = win32com.client.GetActiveObject("Excel.Application")
    except Exception:
        app = win32com.client.DispatchEx("Excel.Application")
        app.Visible = False
        app.DisplayAlerts = False
        started_app = True

    target = os.path.normcase(os.path.abspath(path))
    for wb in app.Workbooks:
        if os.path.normcase(wb.FullName) == target:
            return app, wb, False, started_app

    try:
        return app, app.Workbooks.Open(os.path.abspath(path)), True, started_app
    except Exception:
        if started_app:
            app.Quit()
        raise


def _find_footer_row(ws) -> int:
    used = ws.UsedRange
    last = used.Row + used.Rows.Count - 1
    values = ws.Range(ws.Cells(1, _TIME_COL), ws.Cells(last, _TIME_COL)).Value2
    for i, (v,) in enumerate(values, start=1):
        if isinstance(v, str) and v.strip().startswith(FOOTER_LABEL_PREFIX):
            return i
    raise CheckinError(f"'{FOOTER_LABEL}' not found in sheet '{ws.Name}'.")


def _insert_checkin_row(ws, day: date, time_of_day: str) -> str:
    footer_row = _find_footer_row(ws)

    last_data = footer_row - 1
    while last_data >= _FIRST_DATA_ROW and not (
        ws.Cells(last_data, _DATE_COL).Value2 or ws.Cells(last_data, _DAY_COL).Value2
    ):
        last_data -= 1

    insert_at = last_data + 1
    if last_data >= _FIRST_DATA_ROW:
        # Value2 returns plain serial numbers; Value returns pywintypes datetimes,
        # which need win32timezone (missing from the PyInstaller bundle).
        dates = ws.Range(ws.Cells(_FIRST_DATA_ROW, _DATE_COL), ws.Cells(last_data, _DATE_COL)).Value2
        # A single-cell range comes back as a bare scalar, not a tuple of rows.
        if not isinstance(dates, tuple):
            dates = ((dates,),)
        for row, (v,) in enumerate(dates, start=_FIRST_DATA_ROW):
            existing = _to_date(v)
            if existing == day:
                raise CheckinError(
                    f"{day:%d/%m/%Y} already exists in sheet '{ws.Name}' (row {row})."
                )
            if existing is not None and existing > day and insert_at == last_data + 1:
                insert_at = row

    ws.Rows(insert_at).Insert()
    ws.Cells(insert_at, _DATE_COL).NumberFormat = "dd/mm/yyyy"
    ws.Cells(insert_at, _DATE_COL).Value2 = (day - _EXCEL_EPOCH).days
    ws.Cells(insert_at, _DAY_COL).Value2 = HEBREW_WEEKDAYS[day.weekday()]
    ws.Cells(insert_at, _TIME_COL).Value2 = time_of_day

    # Appending at the end does not grow the footer's ROWS(2:N) range, and inserting
    # at the top shifts it to ROWS(3:N+1); rewrite whatever range is there so it
    # always covers exactly the data rows (idempotent).
    new_last = last_data + 1
    income_cell = ws.Cells(footer_row + 1, _INCOME_COL)
    formula = income_cell.Formula
    new_formula, n = re.subn(
        r"ROWS\(\s*\d+\s*:\s*\d+\s*\)", f"ROWS(2:{new_last})", str(formula), flags=re.IGNORECASE
    )
    note = ""
    if n:
        income_cell.Formula = new_formula
    else:
        note = " (warning: expected-income formula was not recognised and was left unchanged)"

    return f"Added {day:%d/%m/%Y} ({HEBREW_WEEKDAYS[day.weekday()]}, {time_of_day}) to '{ws.Name}', row {insert_at}.{note}"


def add_checkin(day: date, time_of_day: str = DEFAULT_TIME_OF_DAY) -> str:
    """Add a row for *day* to the matching year workbook / month sheet. Returns a status message."""
    import pythoncom

    path = workbook_path_for_year(day.year)
    if not os.path.exists(path):
        raise CheckinError(f"Workbook not found:\n  {path}")

    pythoncom.CoInitialize()
    app = wb = None
    opened_wb = started_app = False
    try:
        app, wb, opened_wb, started_app = _open_workbook(path)
        sheet = _find_sheet_name([s.Name for s in wb.Worksheets], day.month)
        if sheet is None:
            raise CheckinError(
                f"Sheet for '{month_sheet_name(day.month)}' not found in {os.path.basename(path)}."
            )
        message = _insert_checkin_row(wb.Worksheets(sheet), day, time_of_day)
        wb.Save()
        return message
    finally:
        try:
            if wb is not None and opened_wb:
                wb.Close(False)
            if app is not None and started_app:
                app.Quit()
        finally:
            wb = app = None
            pythoncom.CoUninitialize()


_RATE_FORMULA = re.compile(
    r"^=\s*(\d+(?:\.\d+)?)\s*\*\s*ROWS\([^)]*\)\s*(?:([+-])\s*(\d+(?:\.\d+)?))?\s*$", re.IGNORECASE
)


def _estimate_from_formula(formula: str, n_sessions: int):
    """Evaluate '=<rate>*ROWS(..)[+-<adj>]' against the real session count, else None."""
    m = _RATE_FORMULA.match(formula.strip())
    if not m:
        return None
    total = float(m.group(1)) * n_sessions
    if m.group(2):
        total += float(m.group(3)) * (1 if m.group(2) == "+" else -1)
    return int(total) if total == int(total) else total


def get_month_attendance(year: int, month: int):
    """
    Practices logged for *month* of *year*, as (entries, estimated_income):
    entries is a list of (date, time_of_day) sorted by date; estimated_income is
    the "הכנסה צפויה:" footer figure (None if missing). A '<rate>*ROWS(..)' footer
    formula is re-evaluated against the actual number of logged rows, so a stale
    row range in the sheet can't skew it. Reads with openpyxl, so Excel is not needed.
    """
    import openpyxl

    path = workbook_path_for_year(year)
    if not os.path.exists(path):
        raise CheckinError(f"Workbook not found:\n  {path}")

    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        sheet = _find_sheet_name(wb.sheetnames, month)
        if sheet is None:
            raise CheckinError(
                f"Sheet for '{month_sheet_name(month)}' not found in {os.path.basename(path)}."
            )
        entries = []
        estimated = None
        in_footer = False
        for row in wb[sheet].iter_rows(
            min_row=_FIRST_DATA_ROW, max_col=_TIME_COL, values_only=True
        ):
            if len(row) < _TIME_COL:
                continue
            time_of_day = row[_TIME_COL - 1]
            if isinstance(time_of_day, str) and time_of_day.strip().startswith(FOOTER_LABEL_PREFIX):
                in_footer = True
                # Older sheets have a "before deduction" row first; the last one is the final figure.
                estimated = row[_INCOME_COL - 1]
                continue
            if in_footer:
                continue
            d = _to_date(row[_DATE_COL - 1])
            if d is not None:
                entries.append((d, time_of_day if isinstance(time_of_day, str) else ""))
    finally:
        wb.close()

    # Dates are formulas in many sheets, so sessions come from the cached load above;
    # the footer formula is read separately.
    formulas = openpyxl.load_workbook(path, data_only=False, read_only=True)
    try:
        footer_formula = None
        for row in formulas[sheet].iter_rows(min_row=_FIRST_DATA_ROW, max_col=_TIME_COL, values_only=True):
            label = row[_TIME_COL - 1] if len(row) >= _TIME_COL else None
            if isinstance(label, str) and label.strip().startswith(FOOTER_LABEL_PREFIX):
                footer_formula = row[_INCOME_COL - 1]
    finally:
        formulas.close()
    if isinstance(footer_formula, str):
        recomputed = _estimate_from_formula(footer_formula, len(entries))
        if recomputed is not None:
            estimated = recomputed
    return sorted(entries, key=lambda e: e[0]), estimated


def get_last_checkin(today: date = None):
    """
    Latest practice on or before *today*, as (date, time_of_day), or None.
    Searches this year's workbook, then last year's if it has nothing.
    Reads cached values with openpyxl, so Excel is not needed.
    """
    import openpyxl

    today = today or date.today()
    for year in (today.year, today.year - 1):
        path = workbook_path_for_year(year)
        if not os.path.exists(path):
            continue
        best = None
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        try:
            for month in range(1, 13):
                sheet = _find_sheet_name(wb.sheetnames, month)
                if sheet is None:
                    continue
                for row in wb[sheet].iter_rows(
                    min_row=_FIRST_DATA_ROW, max_col=_TIME_COL, values_only=True
                ):
                    if len(row) < _TIME_COL:
                        continue
                    d = _to_date(row[_DATE_COL - 1])
                    if d is not None and d <= today and (best is None or d > best[0]):
                        time_of_day = row[_TIME_COL - 1]
                        best = (d, time_of_day if isinstance(time_of_day, str) else "")
        finally:
            wb.close()
        if best:
            return best
    return None
