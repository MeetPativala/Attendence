import tempfile
import unittest
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook

from attendance_processor import (
    find_header_row,
    make_leaves,
    make_master,
    make_present,
    read_leave_days,
    read_presence,
)


class AttendanceSalaryAppTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.root = Path(self.temp_dir.name)
        self.master_path = self.root / "master.xlsx"
        self.attendance_path = self.root / "attendance.xlsx"
        self.leaves_path = self.root / "leaves.xlsx"
        self._make_master()
        self._make_attendance()
        self._make_leaves()

    def tearDown(self):
        self.temp_dir.cleanup()

    def _make_master(self):
        wb = Workbook()
        ws = wb.active
        ws["B2"] = "Particular"
        for day in range(1, 32):
            ws.cell(2, 3 + day).value = datetime(2026, 10, day)
        ws["C3"] = "=BX3"
        ws["B3"] = "Test Employee"
        ws["D3"] = "A"
        ws["E3"] = "A"
        ws["F3"] = "HD"
        ws["G3"] = "S"
        ws["AQ3"] = "=SUM(AJ3:AP3)"
        wb.save(self.master_path)

    def _make_attendance(self):
        wb = Workbook()
        ws = wb.active
        ws.append(["Sr. No.", "Emp Name", "Office In"])
        for index, timestamp in enumerate(
            [
                datetime(2026, 10, 5, 10, 16),
                datetime(2026, 10, 6, 10, 16),
                datetime(2026, 10, 7, 10, 16),
                datetime(2026, 10, 8, 10, 16),
                datetime(2026, 10, 9, 10, 15),
            ],
            start=1,
        ):
            ws.append([index, "Test Employee", timestamp])
        wb.save(self.attendance_path)

    def _make_leaves(self):
        wb = Workbook()
        ws = wb.active
        ws.append([
            "Employee Name", "Type", "Bal", "From Date", "To Date", "No Of Days",
            "Cancel From", "Cancel To", "Reason", "Status", "Updated By",
        ])
        ws.append(["Test Employee", "Casual Leave", 1, datetime(2026, 10, 12),
                   datetime(2026, 10, 13), 2, None, None, "Personal", "Approved", "Manager"])
        ws.append(["Test Employee", "Casual Leave", None, None, None, 0,
                   datetime(2026, 10, 13), datetime(2026, 10, 13), "Personal",
                   "Cancellation Approved", "Manager"])
        ws.append(["Other Employee", "Sick Leave", 1, datetime(2026, 10, 12),
                   datetime(2026, 10, 12), 1, None, None, "Personal", "Pending", "Manager"])
        wb.save(self.leaves_path)

    def test_header_detection_accepts_excel_whitespace_and_punctuation(self):
        wb = Workbook()
        ws = wb.active
        ws.append([
            "Employee\nName ", "Type.", "From Date ", "To Date", "No. Of Days",
            "Status:",
        ])
        row, headers = find_header_row(
            ws,
            {"employee name", "type", "from date", "to date", "no of days", "status"},
        )
        self.assertEqual(row, 1)
        self.assertEqual(headers["employee name"], 1)

    def test_every_fourth_late_arrival_is_half_day_and_cutoff_is_not_late(self):
        records = read_presence(self.attendance_path, (2026, 10))
        employee = records["test employee"]
        self.assertEqual([employee[datetime(2026, 10, day).date()].mark for day in range(5, 10)],
                         ["P", "P", "P", "H", "P"])
        self.assertEqual(employee[datetime(2026, 10, 9).date()].late_number, 0)

    def test_leave_export_omits_pending_and_approved_cancellation_days(self):
        output = self.root / "leaves-output.xlsx"
        count = make_leaves(self.leaves_path, output, (2026, 10))
        wb = load_workbook(output, data_only=True)
        rows = list(wb["Leaves"].iter_rows(min_row=2, values_only=True))
        self.assertEqual(count, 1)
        self.assertEqual(rows[0][2].date(), datetime(2026, 10, 12).date())
        self.assertEqual(wb["Daily Summary"].max_row, 2)

    def test_cross_month_leave_days_are_allocated_from_the_original_start_date(self):
        wb = Workbook()
        ws = wb.active
        ws.append([
            "Employee Name", "Type", "Bal", "From Date", "To Date", "No Of Days",
            "Cancel From", "Cancel To", "Reason", "Status", "Updated By",
        ])
        ws.append(["Test Employee", "Sick Leave", 1, datetime(2026, 9, 30),
                   datetime(2026, 10, 2), 2, None, None, "Personal", "Approved", "Manager"])
        path = self.root / "cross-month-leaves.xlsx"
        wb.save(path)
        leaves = read_leave_days(path, (2026, 10))
        self.assertEqual([leave.work_date for leave in leaves], [datetime(2026, 10, 1).date()])

    def test_master_export_preserves_fixed_days_and_updates_counts(self):
        wb = load_workbook(self.leaves_path)
        wb.active.append([
            "Test Employee", "Casual Leave", None, datetime(2026, 10, 4),
            datetime(2026, 10, 4), 1, None, None, "Personal", "Approved", "Manager",
        ])
        wb.save(self.leaves_path)

        output = self.root / "master-output.xlsx"
        roster_count, unmatched = make_master(
            self.master_path, self.attendance_path, self.leaves_path, output
        )
        wb = load_workbook(output, data_only=False)
        ws = wb.active
        self.assertEqual((roster_count, unmatched), (1, 0))
        self.assertEqual([ws.cell(3, column).value for column in range(8, 13)],
                         ["P", "P", "P", "H", "P"])
        self.assertEqual(ws["F3"].value, "HD")
        self.assertEqual(ws["G3"].value, "S")
        self.assertEqual(ws["W3"].value, "HD")
        self.assertEqual(ws["AL3"].value, 2)
        self.assertEqual(ws["AQ3"].value, "=SUM(AJ3:AP3)")
        self.assertEqual(wb.calculation.calcMode, "auto")
        self.assertTrue(wb.calculation.forceFullCalc)

    def test_master_adds_unique_inout_employees_without_copying_salary_data(self):
        wb = load_workbook(self.attendance_path)
        ws = wb.active
        ws.append([6, "New Employee", datetime(2026, 10, 5, 9, 5)])
        ws.append([7, " new employee ", datetime(2026, 10, 5, 10, 0)])
        ws.append([8, "new employee", datetime(2026, 10, 6, 9, 0)])
        wb.save(self.attendance_path)

        output = self.root / "master-with-new-employees.xlsx"
        roster_count, added_count = make_master(
            self.master_path, self.attendance_path, self.leaves_path, output
        )
        result = load_workbook(output, data_only=False)
        ws = result.active
        self.assertEqual((roster_count, added_count), (2, 1))
        self.assertEqual(ws["B4"].value, "New Employee")
        self.assertEqual(ws["C4"].value, "=BX4")
        self.assertEqual(ws["AQ4"].value, "=SUM(AJ4:AP4)")
        self.assertEqual(ws["G4"].value, "S")
        self.assertEqual(ws["W4"].value, "HD")
        self.assertEqual(ws["H4"].value, "P")
        self.assertEqual(ws["I4"].value, "P")
        self.assertIsNone(ws["A4"].value)
        self.assertIsNone(ws["AR4"].value)
        self.assertIsNone(ws["AT4"].value)
        self.assertIsNone(ws["BL4"].value)
        self.assertIsNone(ws["CB4"].value)
        result.close()

    def test_sick_leave_alias_is_exported_as_sl(self):
        wb = Workbook()
        ws = wb.active
        ws.append([
            "Employee Name", "Type", "Bal", "From Date", "To Date", "No Of Days",
            "Status",
        ])
        ws.append(["Test Employee", "SL", None, datetime(2026, 10, 12),
                   datetime(2026, 10, 12), 1, "Approved"])
        ws.append(["Test Employee", "CL", None, datetime(2026, 10, 14),
                   datetime(2026, 10, 14), 1, "Approved"])
        path = self.root / "sick-leave-code.xlsx"
        wb.save(path)

        leaves = read_leave_days(path, (2026, 10))
        self.assertEqual([leave.code for leave in leaves], ["SL", "CL"])

    def test_present_export_includes_daily_detail_and_summary(self):
        output = self.root / "present-output.xlsx"
        count = make_present(self.attendance_path, output, (2026, 10))
        wb = load_workbook(output, data_only=True)
        self.assertEqual(count, 5)
        self.assertEqual(wb["Present"].max_row, 6)
        self.assertEqual(wb["Present"]["D5"].value, "H")
        self.assertEqual(wb["Daily Summary"].max_row, 6)


if __name__ == "__main__":
    unittest.main()
