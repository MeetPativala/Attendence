from __future__ import annotations

import tempfile
from pathlib import Path
from typing import Any
from zipfile import BadZipFile

import streamlit as st
from openpyxl.utils.exceptions import InvalidFileException

from attendance_processor import make_leaves, make_master, make_present, read_month


st.set_page_config(
    page_title="AttendEase",
    page_icon=":material/calendar_month:",
    layout="wide",
)


def clear_reports() -> None:
    st.session_state.pop("reports", None)


def save_upload(upload: Any, path: Path) -> Path:
    path.write_bytes(upload.getvalue())
    return path


def build_report(report_type: str, master_upload: Any, attendance_upload: Any, leaves_upload: Any) -> tuple[bytes, str, str]:
    with tempfile.TemporaryDirectory(prefix="attendease-") as temp_folder:
        temp = Path(temp_folder)
        master_path = save_upload(master_upload, temp / "master.xlsx")
        month = read_month(master_path)
        month_name = f"{month[0]}-{month[1]:02d}"

        if report_type == "master":
            attendance_path = save_upload(attendance_upload, temp / "attendance.xlsx")
            leaves_path = save_upload(leaves_upload, temp / "leaves.xlsx")
            output_path = temp / "Master.xlsx"
            roster_count, added_count = make_master(master_path, attendance_path, leaves_path, output_path)
            details = f"{roster_count} employee(s) included."
            if added_count:
                details += (
                    f" Added {added_count} unique InOut employee(s); salary and profile fields are blank."
                )
            prefix = "Master"
        elif report_type == "leaves":
            leaves_path = save_upload(leaves_upload, temp / "leaves.xlsx")
            output_path = temp / "Leaves.xlsx"
            count = make_leaves(leaves_path, output_path, month)
            day_label = "day" if count == 1 else "days"
            details = f"{count:g} approved leave {day_label} exported."
            prefix = "Leaves"
        else:
            attendance_path = save_upload(attendance_upload, temp / "attendance.xlsx")
            output_path = temp / "Present.xlsx"
            count = make_present(attendance_path, output_path, month)
            details = f"{count} attendance record(s) exported."
            prefix = "Present"

        return output_path.read_bytes(), f"{prefix}_{month_name}.xlsx", details


def process_button(report_type: str, master_upload: Any, attendance_upload: Any, leaves_upload: Any) -> None:
    required = {
        "master": {
            "Master salary workbook": master_upload,
            "InOut attendance report": attendance_upload,
            "Leaves workbook": leaves_upload,
        },
        "leaves": {
            "Master salary workbook": master_upload,
            "Leaves workbook": leaves_upload,
        },
        "present": {
            "Master salary workbook": master_upload,
            "InOut attendance report": attendance_upload,
        },
    }[report_type]
    missing = [label for label, upload in required.items() if upload is None]
    if missing:
        st.error("Upload the required workbook(s): " + ", ".join(missing))
        return

    try:
        with st.spinner("Checking workbook columns and generating your report..."):
            result = build_report(report_type, master_upload, attendance_upload, leaves_upload)
    except (OSError, ValueError, BadZipFile, InvalidFileException) as error:
        st.error(str(error))
        return

    reports = st.session_state.setdefault("reports", {})
    reports[report_type] = result


st.title("AttendEase")
st.caption("Monthly attendance, leave and salary reports")

with st.container(border=True):
    st.subheader("Upload the three Excel workbooks")
    st.caption("The report month is read from the calendar dates in row 2 of the Master workbook.")
    upload_columns = st.columns(3)
    with upload_columns[0]:
        master_upload = st.file_uploader(
            "Master salary workbook",
            type=["xlsx"],
            help="Choose the payroll Master workbook with calendar dates in row 2.",
            key="master_upload",
            on_change=clear_reports,
        )
    with upload_columns[1]:
        attendance_upload = st.file_uploader(
            "InOut attendance report",
            type=["xlsx"],
            help="Choose the InOut report containing Emp Name and Office In columns.",
            key="attendance_upload",
            on_change=clear_reports,
        )
    with upload_columns[2]:
        leaves_upload = st.file_uploader(
            "Leaves workbook",
            type=["xlsx"],
            help="Choose the leave export containing Employee Name, Type, From Date, To Date, No Of Days, and Status columns.",
            key="leaves_upload",
            on_change=clear_reports,
        )
    st.caption(
        "Master marks: full LWP = red A; half LWP = yellow H; CL, SL and half CL (HCL) = green. "
        "Carry Forward Leave appears only in the Leaves report. "
        "Sundays are marked S and the listed FY 2026-27 company holidays HD. "
        "Every 4th late check-in strictly after 10:15 AM is marked H."
    )

with st.container(border=True):
    st.subheader("Generate a report")
    button_columns = st.columns(3)
    with button_columns[0]:
        master_clicked = st.button("Master sheet", type="primary", icon=":material/table_chart:", width="stretch")
    with button_columns[1]:
        leaves_clicked = st.button("Leaves sheet", icon=":material/event_busy:", width="stretch")
    with button_columns[2]:
        present_clicked = st.button("Present sheet", icon=":material/person_check:", width="stretch")

if master_clicked:
    process_button("master", master_upload, attendance_upload, leaves_upload)
if leaves_clicked:
    process_button("leaves", master_upload, attendance_upload, leaves_upload)
if present_clicked:
    process_button("present", master_upload, attendance_upload, leaves_upload)

reports = st.session_state.get("reports", {})
if reports:
    st.subheader("Your downloads")
    with st.container(horizontal=True, horizontal_alignment="distribute"):
        for key in ("master", "leaves", "present"):
            if key in reports:
                data, filename, details = reports[key]
                st.download_button(
                    f"Download {key} workbook",
                    data=data,
                    file_name=filename,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    icon=":material/download:",
                    key=f"download_{key}",
                )
                st.caption(details)
                if key == "master" and "salary and profile fields are blank" in details:
                    st.warning(
                        "Salary and profile fields for newly added employees are left blank; enter verified "
                        "employee details before using this workbook for payroll."
                    )

st.info(
    "Privacy: uploaded workbooks are processed in temporary server storage and are not included in the GitHub project. "
    "This app has no sign-in feature; deploy privately and upload employee payroll data only if your organization authorizes it.",
    icon=":material/lock:",
)
