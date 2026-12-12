from __future__ import annotations

import calendar
from collections import defaultdict
from copy import copy
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.formula.translate import Translator
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


LATE_CUTOFF = time(10, 16)
LATE_MARK_EVERY = 4
LEAVE_CODES = {
    "lwp": "LWP",
    "lwp half": "LWP",
    "lwp-half": "LWP",
    "lwp half day": "LWP",
    "lwp half-day": "LWP",
    "lwp-half-day": "LWP",
    "cl": "CL",
    "casual leave": "CL",
    "hcl": "CL",
    "sl": "SL",
    "sick leave": "SL",
    "carry forward leave": "CFL",
}
COMPANY_HOLIDAY_RANGES = (
    (date(2026, 8, 15), date(2026, 8, 15)),
    (date(2026, 8, 28), date(2026, 8, 28)),
    (date(2026, 9, 4), date(2026, 9, 5)),
    (date(2026, 10, 20), date(2026, 10, 20)),
    (date(2026, 11, 7), date(2026, 11, 13)),
    (date(2026, 12, 25), date(2026, 12, 25)),
    (date(2027, 1, 14), date(2027, 1, 15)),
    (date(2027, 1, 26), date(2027, 1, 26)),
    (date(2027, 3, 22), date(2027, 3, 22)),
)
COMPANY_HOLIDAYS = {
    start + timedelta(days=offset)
    for start, end in COMPANY_HOLIDAY_RANGES
    for offset in range((end - start).days + 1)
}
DEFAULT_ATTENDANCE_FILL = PatternFill("solid", fgColor="FFFFFFFF")
LWP_FILL = PatternFill("solid", fgColor="FFFF0000")
LEAVE_FILL = PatternFill("solid", fgColor="FF92D050")
HALF_DAY_FILL = PatternFill("solid", fgColor="FFFFFF00")
LATE_HALF_DAY_FILL = PatternFill("solid", fgColor="FFF4B084")
HOLIDAY_FILL = PatternFill("solid", fgColor="FF00B0F0")
SUNDAY_FILL = PatternFill("solid", fgColor="FFBFBFBF")
ATTENDANCE_FILLS = {
    "A": LWP_FILL,
    "P": DEFAULT_ATTENDANCE_FILL,
    "CL": LEAVE_FILL,
    "HCL": LEAVE_FILL,
    "SL": LEAVE_FILL,
    "HD": HOLIDAY_FILL,
    "H": HALF_DAY_FILL,
    "S": SUNDAY_FILL,
}
HEADER_FILL = PatternFill("solid", fgColor="17324D")
HEADER_FONT = Font(color="FFFFFF", bold=True)


@dataclass(frozen=True)
class Presence:
    employee: str
    work_date: date
    office_in: datetime
    mark: str
    late_number: int


@dataclass(frozen=True)
class LeaveDay:
    employee: str
    work_date: date
    code: str
    days: float
    reason: str
    updated_by: str


def normalized(value: Any) -> str:
    return " ".join(str(value or "").split()).casefold()


def normalized_header(value: Any) -> str:
    text = normalized(value)
    return " ".join("".join(character if character.isalnum() else " " for character in text).split())


def parse_date(value: Any) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        text = value.strip()
        if not text:
            return None
        for fmt in ("%Y-%m-%d", "%d-%b-%Y", "%d-%b-%y", "%d/%m/%Y"):
            try:
                return datetime.strptime(text, fmt).date()
            except ValueError:
                continue
        try:
            return datetime.fromisoformat(text).date()
        except ValueError:
            return None
    return None


def parse_datetime(value: Any) -> datetime | None:
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime.combine(value, time.min)
    if not isinstance(value, str) or not value.strip():
        return None
    text = " ".join(value.strip().split())
    for fmt in (
        "%d-%b-%Y %I:%M %p",
        "%d-%b-%y %I:%M %p",
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%d/%m/%Y %I:%M %p",
    ):
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    try:
        return datetime.fromisoformat(text)
    except ValueError:
        return None


def parse_datetime_values(value: Any) -> list[datetime]:
    if not isinstance(value, str) or "," not in value:
        parsed = parse_datetime(value)
        return [parsed] if parsed is not None else []
    return [
        parsed
        for item in value.split(",")
        if (parsed := parse_datetime(item)) is not None
    ]


def find_header_row(ws: Any, required_headers: set[str], search_rows: int = 20) -> tuple[int, dict[str, int]]:
    for row_number in range(1, min(ws.max_row, search_rows) + 1):
        headers = {
            normalized_header(ws.cell(row_number, column).value): column
            for column in range(1, ws.max_column + 1)
            if ws.cell(row_number, column).value is not None
        }
        if required_headers.issubset(headers):
            return row_number, headers
    observed = []
    for row_number in range(1, min(ws.max_row, search_rows) + 1):
        values = [
            str(ws.cell(row_number, column).value).strip()
            for column in range(1, ws.max_column + 1)
            if ws.cell(row_number, column).value is not None
        ]
        if values:
            observed.append(f"row {row_number}: {', '.join(values[:12])}")
    detail = "; ".join(observed[:3]) or "no column headers were found"
    missing = ", ".join(sorted(required_headers))
    raise ValueError(
        f"Sheet '{ws.title}' is missing required columns: {missing}. "
        f"Check that the correct workbook was uploaded. Scanned headers: {detail}"
    )


def get_master_dates(ws: Any) -> list[tuple[int, date]]:
    dates: list[tuple[int, date]] = []
    for column in range(4, ws.max_column + 1):
        cell_date = parse_date(ws.cell(2, column).value)
        if cell_date is None:
            if dates:
                break
            continue
        dates.append((column, cell_date))
    if not dates:
        raise ValueError("The Master workbook needs calendar dates in row 2, starting in column D.")
    months = {(day.year, day.month) for _, day in dates}
    if len(months) != 1:
        raise ValueError("The Master workbook calendar dates must all belong to one month.")
    return dates


def read_presence(path: Path, month: tuple[int, int]) -> dict[str, dict[date, Presence]]:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.active
        header_row, headers = find_header_row(ws, {"emp name", "office in"})
        by_day: dict[tuple[str, date], tuple[str, datetime]] = {}
        for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
            employee_value = row[headers["emp name"] - 1] if len(row) >= headers["emp name"] else None
            office_in_value = row[headers["office in"] - 1] if len(row) >= headers["office in"] else None
            employee = " ".join(str(employee_value or "").split())
            office_in_values = parse_datetime_values(office_in_value)
            if not employee or not office_in_values:
                continue
            for office_in in office_in_values:
                work_date = office_in.date()
                if (work_date.year, work_date.month) != month:
                    continue
                key = (normalized(employee), work_date)
                current = by_day.get(key)
                if current is None or office_in < current[1]:
                    by_day[key] = (employee, office_in)
    finally:
        wb.close()

    late_counts: dict[str, int] = defaultdict(int)
    result: dict[str, dict[date, Presence]] = defaultdict(dict)
    for (employee_key, work_date), (employee, office_in) in sorted(
        by_day.items(), key=lambda item: (item[0][0], item[0][1])
    ):
        late_number = 0
        mark = "P"
        if office_in.time() >= LATE_CUTOFF:
            late_counts[employee_key] += 1
            late_number = late_counts[employee_key]
            if late_number % LATE_MARK_EVERY == 0:
                mark = "H"
        result[employee_key][work_date] = Presence(employee, work_date, office_in, mark, late_number)
    return result


def read_leave_days(path: Path, month: tuple[int, int]) -> list[LeaveDay]:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.active
        header_row, headers = find_header_row(
            ws,
            {"employee name", "type", "from date", "to date", "no of days", "status"},
        )
        cancellations: dict[tuple[str, str], set[date]] = defaultdict(set)
        approved_requests: list[tuple[str, str, date, date, float, str, str]] = []

        def cell(row: tuple[Any, ...], header: str) -> Any:
            column = headers.get(header)
            return row[column - 1] if column is not None and column <= len(row) else None

        for row_number, row in enumerate(ws.iter_rows(min_row=header_row + 1, values_only=True), header_row + 1):
            employee = str(cell(row, "employee name") or "").strip()
            status = normalized(cell(row, "status"))
            start = parse_date(cell(row, "from date"))
            end = parse_date(cell(row, "to date"))
            cancel_start = parse_date(cell(row, "cancel from"))
            cancel_end = parse_date(cell(row, "cancel to"))
            if not employee:
                continue
            if "cancellation approved" in status and cancel_start and cancel_end:
                leave_code = LEAVE_CODES.get(normalized(cell(row, "type")))
                if leave_code is not None:
                    current = cancel_start
                    while current <= cancel_end:
                        cancellations[(normalized(employee), leave_code)].add(current)
                        current = date.fromordinal(current.toordinal() + 1)
                continue
            leave_code = LEAVE_CODES.get(normalized(cell(row, "type")))
            if status != "approved" or leave_code is None or start is None or end is None or end < start:
                continue
            try:
                days = float(cell(row, "no of days") or 0)
            except (TypeError, ValueError) as error:
                raise ValueError(f"'No Of Days' must be numeric in the Leaves workbook, row {row_number}.") from error
            if days <= 0:
                continue
            reason = str(cell(row, "reason") or "").strip()
            updated_by = str(cell(row, "updated by") or "").strip()
            approved_requests.append((employee, leave_code, start, end, days, reason, updated_by))
    finally:
        wb.close()

    results: list[LeaveDay] = []
    for employee, code, start, end, requested_days, reason, updated_by in approved_requests:
        if (end.year, end.month) < month or (start.year, start.month) > month:
            continue
        day = start
        remaining = requested_days
        while day <= end and remaining > 0:
            allocation = min(1.0, remaining)
            cancellation_key = (normalized(employee), code)
            if (
                (day.year, day.month) == month
                and day not in cancellations[cancellation_key]
            ):
                results.append(LeaveDay(employee, day, code, allocation, reason, updated_by))
            remaining = round(remaining - allocation, 4)
            day = date.fromordinal(day.toordinal() + 1)
    return sorted(results, key=lambda leave: (leave.work_date, normalized(leave.employee), leave.code))


def master_roster(ws: Any) -> list[tuple[int, str]]:
    return [
        (row, str(ws.cell(row, 2).value).strip())
        for row in range(3, ws.max_row + 1)
        if str(ws.cell(row, 2).value or "").strip()
    ]


def add_roster_rows(ws: Any, employee_names: list[str]) -> None:
    if not employee_names:
        return

    template_row = 3
    first_new_row = ws.max_row + 1
    template = [ws.cell(template_row, column) for column in range(1, ws.max_column + 1)]
    template_height = ws.row_dimensions[template_row].height

    for offset, employee in enumerate(employee_names):
        row_number = first_new_row + offset
        ws.row_dimensions[row_number].height = template_height
        for column, source in enumerate(template, start=1):
            target = ws.cell(row_number, column)
            target._style = copy(source._style)
            if isinstance(source.value, str) and source.value.startswith("="):
                target.value = Translator(source.value, origin=source.coordinate).translate_formula(
                    target.coordinate
                )
            else:
                target.value = None

        ws.cell(row_number, 2).value = employee


def clear_attendance_conditional_formatting(ws: Any, date_columns: list[tuple[int, date]]) -> None:
    first_date_column = date_columns[0][0]
    last_date_column = date_columns[-1][0]
    for conditional_range in list(ws.conditional_formatting):
        ranges = conditional_range.sqref.ranges
        if ranges and all(
            cell_range.min_row >= 3
            and cell_range.min_col >= first_date_column
            and cell_range.max_col <= last_date_column
            for cell_range in ranges
        ):
            del ws.conditional_formatting[conditional_range.sqref]


def make_master(
    master_path: Path,
    attendance_path: Path,
    leaves_path: Path,
    output_path: Path,
) -> tuple[int, int]:
    wb = load_workbook(master_path)
    ws = wb.active
    date_columns = get_master_dates(ws)
    clear_attendance_conditional_formatting(ws, date_columns)
    month = (date_columns[0][1].year, date_columns[0][1].month)
    presence = read_presence(attendance_path, month)
    leave_days = read_leave_days(leaves_path, month)
    roster_names = {normalized(name) for _, name in master_roster(ws)}
    new_employees = sorted(
        (
            (employee_key, next(iter(days.values())).employee)
            for employee_key, days in presence.items()
            if employee_key not in roster_names and days
        ),
        key=lambda employee: employee[0],
    )
    add_roster_rows(ws, [name for _, name in new_employees])
    leave_by_employee_day: dict[tuple[str, date], list[LeaveDay]] = defaultdict(list)
    for leave in leave_days:
        leave_by_employee_day[(normalized(leave.employee), leave.work_date)].append(leave)

    roster = master_roster(ws)
    for row_number, employee in roster:
        employee_key = normalized(employee)
        marks: dict[date, str] = {}
        mark_fills: dict[date, PatternFill] = {}
        sick_leave_days: dict[date, float] = {}
        for column, work_date in date_columns:
            existing = str(ws.cell(row_number, column).value or "").strip().upper()
            if work_date in COMPANY_HOLIDAYS or existing == "HD":
                marks[work_date] = "HD"
            elif work_date.weekday() == 6 or existing == "S":
                marks[work_date] = "S"
            else:
                marks[work_date] = "A"

        for work_date, presence_record in presence.get(employee_key, {}).items():
            marks[work_date] = presence_record.mark
            if presence_record.mark == "H":
                mark_fills[work_date] = LATE_HALF_DAY_FILL
        for (leave_employee, work_date), entries in leave_by_employee_day.items():
            if leave_employee == employee_key:
                if work_date.weekday() == 6 or work_date in COMPANY_HOLIDAYS:
                    continue
                code = entries[0].code
                code_days = sum(entry.days for entry in entries if entry.code == code)
                if code == "LWP":
                    if code_days >= 1:
                        marks[work_date] = "A"
                        mark_fills[work_date] = LWP_FILL
                    else:
                        marks[work_date] = "H"
                        mark_fills[work_date] = HALF_DAY_FILL
                elif code == "CL":
                    marks[work_date] = "CL" if code_days >= 1 else "HCL"
                    mark_fills[work_date] = LEAVE_FILL
                elif code == "SL":
                    marks[work_date] = "SL"
                    mark_fills[work_date] = LEAVE_FILL
                    sick_leave_days[work_date] = min(code_days, 1.0)
                else:
                    continue

        for column, work_date in date_columns:
            cell = ws.cell(row_number, column)
            cell.value = marks[work_date]
            if work_date in mark_fills:
                cell.fill = copy(mark_fills[work_date])
            else:
                cell.fill = copy(ATTENDANCE_FILLS[marks[work_date]])

        first_date_column = get_column_letter(date_columns[0][0])
        last_date_column = get_column_letter(date_columns[-1][0])
        date_range = f"{first_date_column}{row_number}:{last_date_column}{row_number}"
        daily_cells = [
            f"{get_column_letter(column)}{row_number}"
            for column, _ in date_columns
        ]
        sick_leave_present_credit = [
            f'IF({cell}="SL",{1 - sick_leave_days[work_date]:g},0)'
            for cell, (_, work_date) in zip(daily_cells, date_columns)
            if sick_leave_days.get(work_date, 1) < 1
        ]
        present_formula = (
            f'=COUNTIF({date_range},"P")'
            f'+0.5*(COUNTIF({date_range},"H")+COUNTIF({date_range},"HCL"))'
        )
        sick_leave_adjustment = "0"
        if sick_leave_present_credit:
            sick_leave_adjustment = f'SUM({",".join(sick_leave_present_credit)})'
            present_formula += f"+{sick_leave_adjustment}"
            sick_leave_formula = (
                f'=COUNTIF({date_range},"SL")-{sick_leave_adjustment}'
            )
        else:
            sick_leave_formula = f'=COUNTIF({date_range},"SL")'

        summary_formulas = {
            36: present_formula,
            37: f'=COUNTIF({date_range},"A")',
            38: f'=COUNTIF({date_range},"CL")+0.5*COUNTIF({date_range},"HCL")',
            39: sick_leave_formula,
            40: f'=COUNTIF({date_range},"H")*0.5',
            41: f'=COUNTIF({date_range},"HD")',
            42: f'=COUNTIF({date_range},"S")',
            43: (
                f"=SUM(AJ{row_number},AL{row_number}:AM{row_number},"
                f"AO{row_number}:AP{row_number})"
            ),
        }
        for column, formula in summary_formulas.items():
            ws.cell(row_number, column).value = formula
        ws.cell(row_number, 36).number_format = "0.##;[Red]-0.##;0"
        ws.cell(row_number, 43).number_format = "0.##;[Red]-0.##;0"

    if roster:
        first_date_column = get_column_letter(date_columns[0][0])
        last_date_column = get_column_letter(date_columns[-1][0])
        attendance_range = f"{first_date_column}{roster[0][0]}:{last_date_column}{roster[-1][0]}"
        attendance_colors = {
            "A": LWP_FILL,
            "P": DEFAULT_ATTENDANCE_FILL,
            "CL": LEAVE_FILL,
            "HCL": LEAVE_FILL,
            "SL": LEAVE_FILL,
            "HD": HOLIDAY_FILL,
            "S": SUNDAY_FILL,
        }
        first_attendance_cell = f"{first_date_column}{roster[0][0]}"
        for code, fill in attendance_colors.items():
            ws.conditional_formatting.add(
                attendance_range,
                FormulaRule(
                    formula=[f'{first_attendance_cell}="{code}"'],
                    fill=copy(fill),
                ),
            )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(output_path)
    wb.close()
    return len(roster), len(new_employees)


def style_report(ws: Any) -> None:
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 30
    for column in range(1, ws.max_column + 1):
        values = [str(ws.cell(row, column).value or "") for row in range(1, min(ws.max_row, 50) + 1)]
        width = min(max(max((len(value) for value in values), default=10) + 2, 12), 34)
        ws.column_dimensions[get_column_letter(column)].width = width


def make_leaves(leaves_path: Path, output_path: Path, month: tuple[int, int]) -> float:
    leaves = read_leave_days(leaves_path, month)
    wb = Workbook()
    ws = wb.active
    ws.title = "Leaves"
    ws.append(["Employee Name", "Leave Type", "Date", "Leave Days", "Reason", "Status", "Updated By"])
    for leave in leaves:
        ws.append([leave.employee, leave.code, leave.work_date, leave.days, leave.reason, "Approved", leave.updated_by])
        if leave.code == "CFL":
            ws.cell(ws.max_row, 2).fill = copy(LEAVE_FILL)
    style_report(ws)
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["E"].width = 30
    ws.column_dimensions["C"].width = 16
    for cell in ws["C"][1:]:
        cell.number_format = "dd-mmm-yyyy"

    summary = wb.create_sheet("Daily Summary")
    summary.append(["Date", "Leave Type", "Employees", "Total Leave Days"])
    grouped: dict[tuple[date, str], list[LeaveDay]] = defaultdict(list)
    for leave in leaves:
        grouped[(leave.work_date, leave.code)].append(leave)
    for (work_date, code), entries in sorted(grouped.items()):
        summary.append([work_date, code, len({normalized(entry.employee) for entry in entries}), sum(e.days for e in entries)])
    style_report(summary)
    summary.column_dimensions["A"].width = 16
    for cell in summary["A"][1:]:
        cell.number_format = "dd-mmm-yyyy"
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    wb.close()
    return sum(leave.days for leave in leaves)


def make_present(attendance_path: Path, output_path: Path, month: tuple[int, int]) -> int:
    presence = read_presence(attendance_path, month)
    records = sorted(
        (record for days in presence.values() for record in days.values()),
        key=lambda record: (record.work_date, normalized(record.employee)),
    )
    wb = Workbook()
    ws = wb.active
    ws.title = "Present"
    ws.append(["Date", "Employee Name", "Office In", "Attendance Mark", "Late Arrival Number"])
    for record in records:
        ws.append([record.work_date, record.employee, record.office_in, record.mark, record.late_number or ""])
    style_report(ws)
    ws.column_dimensions["B"].width = 34
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["C"].width = 22
    for cell in ws["A"][1:]:
        cell.number_format = "dd-mmm-yyyy"
    for cell in ws["C"][1:]:
        cell.number_format = "dd-mmm-yyyy hh:mm AM/PM"

    summary = wb.create_sheet("Daily Summary")
    summary.append(["Date", "Present Employees", "Half-Day Marks", "Late Arrivals"])
    daily: dict[date, list[Presence]] = defaultdict(list)
    for record in records:
        daily[record.work_date].append(record)
    for work_date, entries in sorted(daily.items()):
        summary.append([
            work_date,
            len({normalized(entry.employee) for entry in entries}),
            sum(entry.mark == "H" for entry in entries),
            sum(entry.late_number > 0 for entry in entries),
        ])
    style_report(summary)
    summary.column_dimensions["A"].width = 16
    for cell in summary["A"][1:]:
        cell.number_format = "dd-mmm-yyyy"
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    wb.close()
    return len(records)


def month_label(month: tuple[int, int]) -> str:
    return f"{calendar.month_abbr[month[1]]}-{str(month[0])[-2:]}"


def read_month(master_path: Path) -> tuple[int, int]:
    wb = load_workbook(master_path, read_only=True, data_only=True)
    try:
        dates = get_master_dates(wb.active)
    finally:
        wb.close()
    return dates[0][1].year, dates[0][1].month
