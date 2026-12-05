import unittest
from datetime import datetime
from io import BytesIO
from pathlib import Path

from openpyxl import Workbook
from streamlit.testing.v1 import AppTest


APP_PATH = Path(__file__).resolve().parents[1] / "streamlit_app.py"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def workbook_bytes(build_workbook) -> bytes:
    workbook = Workbook()
    build_workbook(workbook.active)
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def master_workbook(include_date: bool = True) -> bytes:
    def build(ws):
        ws["B2"] = "Particular"
        if include_date:
            ws["D2"] = datetime(2026, 10, 1)

    return workbook_bytes(build)


def attendance_workbook() -> bytes:
    def build(ws):
        ws.append(["Emp Name", "Office In"])
        ws.append(["Test Employee", datetime(2026, 10, 5, 9, 15)])

    return workbook_bytes(build)


def leaves_workbook() -> bytes:
    def build(ws):
        ws.append([
            "Employee Name", "Type", "Bal", "From Date", "To Date", "No Of Days",
            "Status",
        ])
        ws.append([
            "Test Employee", "Casual Leave", 1, datetime(2026, 10, 5),
            datetime(2026, 10, 5), 1, "Approved",
        ])

    return workbook_bytes(build)


class StreamlitWorkflowTests(unittest.TestCase):
    def test_empty_state_and_report_selection_keep_generation_disabled(self):
        app = AppTest.from_file(str(APP_PATH)).run()

        self.assertFalse(app.exception)
        self.assertTrue(any("AttendEase" in item.value for item in app.markdown))
        self.assertEqual(
            {uploader.key for uploader in app.file_uploader},
            {"master_upload", "attendance_upload", "leaves_upload"},
        )
        self.assertTrue(app.button(key="generate_report").disabled)
        self.assertFalse(app.download_button)

        app.button(key="select_report_leaves").click().run()

        selected = {
            button.key: button.label
            for button in app.button
            if button.key.startswith("select_report_")
        }
        self.assertEqual(selected["select_report_leaves"], "Selected")
        self.assertTrue(app.button(key="generate_report").disabled)
        self.assertFalse(app.exception)

    def test_partial_upload_does_not_enable_master_report(self):
        app = AppTest.from_file(str(APP_PATH)).run()
        app.file_uploader(key="master_upload").set_value(
            ("Master.xlsx", master_workbook(), XLSX_MIME)
        ).run()

        self.assertFalse(app.exception)
        self.assertTrue(app.button(key="generate_report").disabled)
        self.assertIn("remove_master_upload", {button.key for button in app.button})
        self.assertTrue(any("1 of 3 required files connected" in item.value for item in app.caption))

    def test_present_report_requires_master_and_inout_but_not_leaves(self):
        app = AppTest.from_file(str(APP_PATH)).run()
        app.button(key="select_report_present").click().run()
        app.file_uploader(key="master_upload").set_value(
            ("Master.xlsx", master_workbook(), XLSX_MIME)
        )
        app.file_uploader(key="attendance_upload").set_value(
            ("InOut.xlsx", attendance_workbook(), XLSX_MIME)
        )
        app.run()

        self.assertFalse(app.exception)
        self.assertFalse(app.button(key="generate_report").disabled)
        self.assertIn("leaves_upload", {uploader.key for uploader in app.file_uploader})

    def test_upload_and_generate_leaves_shows_success_and_download(self):
        app = AppTest.from_file(str(APP_PATH)).run()
        app.button(key="select_report_leaves").click().run()
        app.file_uploader(key="master_upload").set_value(
            ("Master.xlsx", master_workbook(), XLSX_MIME)
        )
        app.file_uploader(key="leaves_upload").set_value(
            ("Leaves.xlsx", leaves_workbook(), XLSX_MIME)
        )
        app.run()

        self.assertFalse(app.button(key="generate_report").disabled)
        self.assertIn("remove_master_upload", {button.key for button in app.button})
        self.assertIn("remove_leaves_upload", {button.key for button in app.button})

        app.button(key="generate_report").click().run()

        self.assertFalse(app.exception)
        self.assertEqual(
            [message.value for message in app.success],
            ["Leaves sheet generated successfully."],
        )
        self.assertEqual(
            [button.label for button in app.download_button],
            ["Download Excel"],
        )
        self.assertTrue(any("1 approved leave day exported." in item.value for item in app.caption))

        app.button(key="remove_leaves_upload").click().run()
        self.assertTrue(app.button(key="generate_report").disabled)
        self.assertFalse(app.download_button)

    def test_invalid_master_shows_actionable_error(self):
        app = AppTest.from_file(str(APP_PATH)).run()
        app.button(key="select_report_leaves").click().run()
        app.file_uploader(key="master_upload").set_value(
            ("Master.xlsx", master_workbook(include_date=False), XLSX_MIME)
        )
        app.file_uploader(key="leaves_upload").set_value(
            ("Leaves.xlsx", leaves_workbook(), XLSX_MIME)
        )
        app.run()

        app.button(key="generate_report").click().run()

        self.assertFalse(app.exception)
        self.assertTrue(any("Couldn’t generate the report." in item.value for item in app.error))
        self.assertTrue(any("What to fix:" in item.value for item in app.caption))
        self.assertFalse(app.download_button)

    def test_theme_and_reduced_motion_controls_persist(self):
        app = AppTest.from_file(str(APP_PATH)).run()

        app.toggle(key="light_mode").set_value(True)
        app.toggle(key="reduce_motion").set_value(True)
        app.run()

        self.assertFalse(app.exception)
        self.assertTrue(app.session_state["light_mode"])
        self.assertTrue(app.session_state["reduce_motion"])


if __name__ == "__main__":
    unittest.main()
