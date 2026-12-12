import tempfile
import unittest
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import PatternFill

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
        ws.append(["Test Employee", "LWP", None, None, None, 0,
                   datetime(2026, 10, 12), datetime(2026, 10, 12), "Personal",
                   "Cancellation Approved", "Manager"])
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

    def test_only_1016_and_later_is_late(self):
        wb = Workbook()
        ws = wb.active
        ws.append(["Sr. No.", "Emp Name", "Office In"])
        ws.append([1, "Test Employee", datetime(2026, 10, 5, 10, 15, 59)])
        ws.append([2, "Test Employee", datetime(2026, 10, 6, 10, 16)])
        path = self.root / "late-boundary.xlsx"
        wb.save(path)

        employee = read_presence(path, (2026, 10))["test employee"]
        at_101559 = employee[datetime(2026, 10, 5).date()]
        at_1016 = employee[datetime(2026, 10, 6).date()]
        self.assertEqual((at_101559.mark, at_101559.late_number), ("P", 0))
        self.assertEqual((at_1016.mark, at_1016.late_number), ("P", 1))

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
        self.assertEqual(ws["AL3"].value, '=COUNTIF(D3:AH3,"CL")+0.5*COUNTIF(D3:AH3,"HCL")')
        self.assertEqual(ws["K3"].value, "H")
        self.assertEqual(ws["K3"].fill.fgColor.rgb, "FFF4B084")
        self.assertEqual(
            ws["AJ3"].value,
            '=COUNTIF(D3:AH3,"P")+0.5*(COUNTIF(D3:AH3,"H")+COUNTIF(D3:AH3,"HCL"))',
        )
        self.assertEqual(ws["AJ3"].number_format, "0.##;[Red]-0.##;0")
        self.assertEqual(ws["AN3"].value, '=COUNTIF(D3:AH3,"H")*0.5')
        self.assertEqual(ws["AQ3"].value, "=SUM(AJ3,AL3:AM3,AO3:AP3)")
        self.assertEqual(ws["AQ3"].number_format, "0.##;[Red]-0.##;0")
        self.assertEqual(wb.calculation.calcMode, "auto")
        self.assertTrue(wb.calculation.forceFullCalc)

    def test_master_adds_unique_inout_employees_without_copying_salary_data(self):
        wb = load_workbook(self.master_path)
        wb.active["B4"] = "Existing Employee"
        wb.active["C4"] = "=BX4"
        wb.save(self.master_path)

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
        self.assertEqual((roster_count, added_count), (3, 1))
        self.assertEqual(ws["B4"].value, "Existing Employee")
        self.assertEqual(ws["C4"].value, "=BX4")
        self.assertEqual(ws["B5"].value, "New Employee")
        self.assertEqual(ws["C5"].value, "=BX5")
        self.assertEqual(ws["AQ5"].value, "=SUM(AJ5,AL5:AM5,AO5:AP5)")
        self.assertEqual(ws["G5"].value, "S")
        self.assertEqual(ws["W5"].value, "HD")
        self.assertEqual(ws["H5"].value, "P")
        self.assertEqual(ws["I5"].value, "P")
        self.assertIsNone(ws["A5"].value)
        self.assertIsNone(ws["AR5"].value)
        self.assertIsNone(ws["AT5"].value)
        self.assertIsNone(ws["BL5"].value)
        self.assertIsNone(ws["CB5"].value)
        result.close()

    def test_master_formats_lwp_cl_sl_and_half_day_leave_marks(self):
        wb = Workbook()
        ws = wb.active
        ws.append([
            "Employee Name", "Type", "Bal", "From Date", "To Date", "No Of Days",
            "Cancel From", "Cancel To", "Reason", "Status", "Updated By",
        ])
        for day, leave_type, days in [
            (12, "LWP", 1),
            (13, "LWP", 0.5),
            (14, "Casual Leave", 1),
            (15, "Casual Leave", 0.5),
            (16, "Sick Leave", 1),
            (17, "Sick Leave", 0.5),
        ]:
            ws.append([
                "Test Employee", leave_type, None, datetime(2026, 10, day),
                datetime(2026, 10, day), days, None, None, "", "Approved", "Manager",
            ])
        master = load_workbook(self.master_path)
        master.active.conditional_formatting.add(
            "D3:AH3",
            FormulaRule(formula=['D3="SL"'], fill=PatternFill("solid", fgColor="FFFF0000")),
        )
        master.save(self.master_path)
        wb.save(self.leaves_path)

        output = self.root / "master-leave-marks.xlsx"
        make_master(self.master_path, self.attendance_path, self.leaves_path, output)
        result = load_workbook(output, data_only=False)
        ws = result.active
        self.assertEqual(ws["O3"].value, "A")
        self.assertEqual(ws["O3"].fill.fgColor.rgb, "FFFF0000")
        self.assertEqual(ws["P3"].value, "H")
        self.assertEqual(ws["P3"].fill.fgColor.rgb, "FFFFFF00")
        self.assertEqual(ws["Q3"].value, "CL")
        self.assertEqual(ws["Q3"].fill.fgColor.rgb, "FF92D050")
        self.assertEqual(ws["R3"].value, "HCL")
        self.assertEqual(ws["R3"].fill.fgColor.rgb, "FF92D050")
        self.assertEqual(ws["S3"].value, "SL")
        self.assertEqual(ws["S3"].fill.fgColor.rgb, "FF92D050")
        self.assertEqual(ws["T3"].value, "SL")
        self.assertEqual(ws["T3"].fill.fgColor.rgb, "FF92D050")
        self.assertEqual(ws["G3"].fill.fgColor.rgb, "FFBFBFBF")
        self.assertEqual(ws["W3"].fill.fgColor.rgb, "FF00B0F0")
        self.assertTrue(any(
            cell_range.min_row >= 3
            and cell_range.min_col >= 4
            and cell_range.max_col <= 34
            for conditional_range in ws.conditional_formatting
            for cell_range in conditional_range.sqref.ranges
        ))
        self.assertEqual(
            [ws.cell(3, column).value for column in range(36, 44)],
            [
                '=COUNTIF(D3:AH3,"P")+0.5*(COUNTIF(D3:AH3,"H")+COUNTIF(D3:AH3,"HCL"))+SUM(IF(T3="SL",0.5,0))',
                '=COUNTIF(D3:AH3,"A")',
                '=COUNTIF(D3:AH3,"CL")+0.5*COUNTIF(D3:AH3,"HCL")',
                '=COUNTIF(D3:AH3,"SL")-SUM(IF(T3="SL",0.5,0))',
                '=COUNTIF(D3:AH3,"H")*0.5',
                '=COUNTIF(D3:AH3,"HD")',
                '=COUNTIF(D3:AH3,"S")',
                "=SUM(AJ3,AL3:AM3,AO3:AP3)",
            ],
        )
        self.assertTrue(any(
            "D3=\"SL\"" in rule.formula[0]
            and rule.dxf.fill.fgColor.rgb == "FF92D050"
            for conditional_formatting in ws.conditional_formatting
            for rule in ws.conditional_formatting[conditional_formatting]
        ))
        result.close()

    def test_editing_daily_mark_updates_summary_formulas(self):
        output = self.root / "master-editable-summary.xlsx"
        make_master(self.master_path, self.attendance_path, self.leaves_path, output)

        wb = load_workbook(output, data_only=False)
        ws = wb.active
        ws["D3"] = "P"

        self.assertEqual(ws["AJ3"].value, '=COUNTIF(D3:AH3,"P")+0.5*(COUNTIF(D3:AH3,"H")+COUNTIF(D3:AH3,"HCL"))')
        self.assertEqual(ws["AJ3"].number_format, "0.##;[Red]-0.##;0")
        self.assertEqual(ws["AN3"].value, '=COUNTIF(D3:AH3,"H")*0.5')
        self.assertEqual(ws["AK3"].value, '=COUNTIF(D3:AH3,"A")')
        self.assertEqual(ws["AQ3"].value, "=SUM(AJ3,AL3:AM3,AO3:AP3)")
        self.assertEqual(ws["AQ3"].number_format, "0.##;[Red]-0.##;0")
        self.assertTrue(any(
            rule.formula == ['D3="P"']
            and rule.dxf.fill.fgColor.rgb == "FFFFFFFF"
            for conditional_formatting in ws.conditional_formatting
            for rule in ws.conditional_formatting[conditional_formatting]
        ))
        self.assertTrue(wb.calculation.fullCalcOnLoad)
        self.assertTrue(wb.calculation.forceFullCalc)
        wb.close()

    def test_leaves_export_count_is_fractional_leave_days_not_rows(self):
        wb = load_workbook(self.leaves_path)
        wb.active.append([
            "Test Employee", "Sick Leave", 1, datetime(2026, 10, 14),
            datetime(2026, 10, 14), 0.5, None, None, "Personal", "Approved", "Manager",
        ])
        wb.save(self.leaves_path)

        output = self.root / "fractional-leaves-output.xlsx"
        total_leave_days = make_leaves(self.leaves_path, output, (2026, 10))
        self.assertEqual(total_leave_days, 1.5)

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

    def test_carry_forward_leave_is_exported_separately_and_not_marked_in_master(self):
        wb = Workbook()
        ws = wb.active
        ws.append([
            "Employee Name", "Type", "Bal", "From Date", "To Date", "No Of Days",
            "Status",
        ])
        ws.append(["Test Employee", "Carry Forward Leave", None, datetime(2026, 10, 12),
                   datetime(2026, 10, 13), 2, "Approved"])
        path = self.root / "carry-forward-leaves.xlsx"
        wb.save(path)

        leaves = read_leave_days(path, (2026, 10))
        self.assertEqual([leave.code for leave in leaves], ["CFL", "CFL"])

        leaves_output = self.root / "carry-forward-output.xlsx"
        total_leave_days = make_leaves(path, leaves_output, (2026, 10))
        self.assertEqual(total_leave_days, 2)
        exported = load_workbook(leaves_output, data_only=True)
        self.assertEqual([row[1] for row in exported["Leaves"].iter_rows(
            min_row=2, values_only=True
        )], ["CFL", "CFL"])
        exported.close()
        styled = load_workbook(leaves_output, data_only=False)
        self.assertEqual(styled["Leaves"]["B2"].fill.fgColor.rgb, "FF92D050")
        styled.close()

        master_output = self.root / "master-with-carry-forward.xlsx"
        make_master(self.master_path, self.attendance_path, path, master_output)
        master = load_workbook(master_output, data_only=False)
        self.assertEqual(master.active["O3"].value, "A")
        self.assertEqual(master.active["P3"].value, "A")
        master.close()

    def test_present_export_includes_daily_detail_and_summary(self):
        output = self.root / "present-output.xlsx"
        count = make_present(self.attendance_path, output, (2026, 10))
        wb = load_workbook(output, data_only=True)
        self.assertEqual(count, 5)
        self.assertEqual(wb["Present"].max_row, 6)
        self.assertEqual(wb["Present"]["D5"].value, "H")
        self.assertEqual(wb["Daily Summary"].max_row, 6)

    def test_present_export_counts_duplicate_same_day_records_once(self):
        wb = load_workbook(self.attendance_path)
        wb.active.append([6, " test employee ", datetime(2026, 10, 5, 9, 0)])
        wb.save(self.attendance_path)

        output = self.root / "present-deduplicated.xlsx"
        count = make_present(self.attendance_path, output, (2026, 10))
        wb = load_workbook(output, data_only=True)
        rows = list(wb["Present"].iter_rows(min_row=2, values_only=True))
        october_fifth = [row for row in rows if row[0].date() == datetime(2026, 10, 5).date()]
        self.assertEqual(count, 5)
        self.assertEqual(len(october_fifth), 1)
        self.assertEqual(october_fifth[0][2].hour, 9)

    def test_present_export_splits_server_retry_timestamps_and_counts_employee_day_once(self):
        wb = load_workbook(self.attendance_path)
        ws = wb.active
        ws.append([
            6,
            "Retry Employee",
            "07-Oct-2026 09:10 AM,07-Oct-2026 09:08 AM",
        ])
        ws.append([7, " retry employee ", datetime(2026, 10, 7, 9, 5)])
        wb.save(self.attendance_path)

        presence = read_presence(self.attendance_path, (2026, 10))
        record = presence["retry employee"][datetime(2026, 10, 7).date()]
        self.assertEqual(record.office_in, datetime(2026, 10, 7, 9, 5))

        output = self.root / "present-retry-deduplicated.xlsx"
        count = make_present(self.attendance_path, output, (2026, 10))
        result = load_workbook(output, data_only=True)
        rows = list(result["Present"].iter_rows(min_row=2, values_only=True))
        retry_employee_rows = [row for row in rows if row[1].casefold() == "retry employee"]
        self.assertEqual(count, 6)
        self.assertEqual(len(retry_employee_rows), 1)
        self.assertEqual(retry_employee_rows[0][2], datetime(2026, 10, 7, 9, 5))
        result.close()


if __name__ == "__main__":
    unittest.main()
