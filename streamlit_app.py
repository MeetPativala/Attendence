from __future__ import annotations

import tempfile
from pathlib import Path
from typing import Any
from zipfile import BadZipFile

import streamlit as st
from openpyxl.utils.exceptions import InvalidFileException

from attendance_processor import make_leaves, make_master, make_present, read_month


REPORTS = {
    "master": {
        "title": "Master sheet",
        "description": "Daily attendance marks and summary totals in your payroll workbook.",
        "icon": ":material/table_chart:",
        "uploads": ("master_upload", "attendance_upload", "leaves_upload"),
    },
    "leaves": {
        "title": "Leaves sheet",
        "description": "Approved leave dates, leave-day totals, and a daily summary.",
        "icon": ":material/event_busy:",
        "uploads": ("master_upload", "leaves_upload"),
    },
    "present": {
        "title": "Present sheet",
        "description": "One attendance entry per employee per date, with a daily summary.",
        "icon": ":material/person_check:",
        "uploads": ("master_upload", "attendance_upload"),
    },
}
UPLOADS = (
    {
        "key": "master_upload",
        "title": "Master salary workbook",
        "description": "Month dates in row 2 and employee names in column B.",
        "icon": ":material/table_chart:",
        "label": "Upload Master salary workbook",
    },
    {
        "key": "attendance_upload",
        "title": "InOut attendance report",
        "description": 'Contains the "Emp Name" and "Office In" columns.',
        "icon": ":material/schedule:",
        "label": "Upload InOut attendance report",
    },
    {
        "key": "leaves_upload",
        "title": "Leaves workbook",
        "description": "Contains Employee Name, Type, From Date, To Date, No Of Days, and Status.",
        "icon": ":material/event_note:",
        "label": "Upload Leaves workbook",
    },
)

st.set_page_config(
    page_title="AttendEase",
    page_icon=":material/calendar_month:",
    layout="wide",
)

st.markdown(
    """
    <style>
    .stMainBlockContainer {
        max-width: 1100px;
        padding-top: 2rem;
        padding-bottom: 3rem;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def clear_report() -> None:
    st.session_state.pop("report_result", None)
    st.session_state.pop("report_error", None)


def clear_reports() -> None:
    clear_report()


def remove_upload(upload_key: str) -> None:
    st.session_state.pop(upload_key, None)
    clear_report()


def choose_report(report_type: str) -> None:
    st.session_state["selected_report"] = report_type
    clear_report()


def save_upload(upload: Any, path: Path) -> Path:
    path.write_bytes(upload.getvalue())
    return path


def build_report(
    report_type: str,
    master_upload: Any,
    attendance_upload: Any,
    leaves_upload: Any,
) -> tuple[bytes, str, str]:
    with tempfile.TemporaryDirectory(prefix="attendease-") as temp_folder:
        temp = Path(temp_folder)
        master_path = save_upload(master_upload, temp / "master.xlsx")
        month = read_month(master_path)
        month_name = f"{month[0]}-{month[1]:02d}"

        if report_type == "master":
            attendance_path = save_upload(attendance_upload, temp / "attendance.xlsx")
            leaves_path = save_upload(leaves_upload, temp / "leaves.xlsx")
            output_path = temp / "Master.xlsx"
            roster_count, added_count = make_master(
                master_path, attendance_path, leaves_path, output_path
            )
            details = f"{roster_count} employee(s) included."
            if added_count:
                details += (
                    f" Added {added_count} unique InOut employee(s); "
                    "salary and profile fields are blank."
                )
            prefix = "Master"
        elif report_type == "leaves":
            leaves_path = save_upload(leaves_upload, temp / "leaves.xlsx")
            output_path = temp / "Leaves.xlsx"
            count = make_leaves(leaves_path, output_path, month)
            day_label = "day" if count == 1 else "days"
            details = f"{count:g} approved leave {day_label} exported."
            prefix = "Leaves"
        elif report_type == "present":
            attendance_path = save_upload(attendance_upload, temp / "attendance.xlsx")
            output_path = temp / "Present.xlsx"
            count = make_present(attendance_path, output_path, month)
            details = f"{count} attendance record(s) exported."
            prefix = "Present"
        else:
            raise ValueError(f"Unknown report type: {report_type}")

        return (
            output_path.read_bytes(),
            f"{prefix}_{month_name}.xlsx",
            details,
        )


def generate_selected_report() -> None:
    selected = st.session_state["selected_report"]
    uploaded = {item["key"]: st.session_state.get(item["key"]) for item in UPLOADS}
    missing = [
        key
        for key in REPORTS[selected]["uploads"]
        if uploaded.get(key) is None
    ]
    if missing:
        st.session_state["report_error"] = (
            "Upload the required workbook(s): "
            + ", ".join(
                next(item["title"] for item in UPLOADS if item["key"] == key)
                for key in missing
            )
            + "."
        )
        st.session_state.pop("report_result", None)
        return

    try:
        with st.spinner("Generating your report..."):
            result = build_report(
                selected,
                uploaded["master_upload"],
                uploaded["attendance_upload"],
                uploaded["leaves_upload"],
            )
    except (OSError, ValueError, BadZipFile, InvalidFileException) as error:
        clear_report()
        if isinstance(error, (BadZipFile, InvalidFileException)):
            message = "This file could not be opened as an Excel workbook."
            fix = "Choose the correct, unprotected .xlsx file and upload it again."
        elif isinstance(error, OSError):
            message = "The uploaded workbook could not be read."
            fix = "Close the workbook in Excel, then upload it again."
        else:
            message = str(error)
            fix = "Check that the selected workbooks and required values are correct."
        st.session_state["report_error"] = (message, fix)
        return

    st.session_state["report_result"] = (selected, result)
    st.session_state.pop("report_error", None)


def render_step_indicator(current_step: int) -> None:
    steps = ("Upload files", "Choose report", "Download")
    columns = st.columns(3)
    for index, (column, label) in enumerate(zip(columns, steps), start=1):
        complete = index < current_step
        active = index == current_step
        with column.container(border=True):
            if complete:
                st.badge(f"{index}  {label}", icon=":material/check_circle:", color="green")
            elif active:
                st.badge(f"{index}  {label}", icon=":material/radio_button_checked:", color="blue")
            else:
                st.badge(f"{index}  {label}", color="gray")


def render_upload_card(item: dict[str, str]) -> Any:
    with st.container(border=True, height="stretch"):
        st.markdown(f"### {item['icon']} {item['title']}")
        st.caption(item["description"])
        st.badge("XLSX", icon=":material/description:", color="gray")
        uploaded = st.file_uploader(
            item["label"],
            type=["xlsx"],
            key=item["key"],
            on_change=clear_reports,
        )
        if uploaded is not None:
            st.badge("File uploaded", icon=":material/check_circle:", color="green")
            st.caption(uploaded.name)
            st.button(
                "Remove file",
                key=f"remove_{item['key']}",
                icon=":material/delete:",
                on_click=remove_upload,
                args=(item["key"],),
            )
        else:
            st.caption("Drag and drop your Excel file here, or browse to choose it.")
    return uploaded


def render_report_card(report_type: str, selected_report: str) -> None:
    report = REPORTS[report_type]
    selected = report_type == selected_report
    with st.container(border=True, height="stretch"):
        st.markdown(f"### {report['icon']} {report['title']}")
        st.write(report["description"])
        st.button(
            "Selected" if selected else "Choose this report",
            key=f"select_report_{report_type}",
            type="primary" if selected else "secondary",
            icon=":material/check:" if selected else ":material/arrow_forward:",
            width="stretch",
            on_click=choose_report,
            args=(report_type,),
        )


st.session_state.setdefault("selected_report", "master")
st.session_state.setdefault("report_result", None)
st.session_state.setdefault("report_error", None)

st.title("AttendEase")
st.markdown("Monthly attendance, leave and salary reports")

required_uploads = REPORTS[st.session_state["selected_report"]]["uploads"]
has_required_uploads = all(st.session_state.get(key) is not None for key in required_uploads)
if st.session_state.get("report_result"):
    current_step = 3
elif has_required_uploads:
    current_step = 2
else:
    current_step = 1
render_step_indicator(current_step)

st.subheader("1. Upload files")
st.caption("Choose the Excel workbooks for the report you want to generate.")
upload_columns = st.columns(3, gap="medium")
uploaded_files: dict[str, Any] = {}
for column, item in zip(upload_columns, UPLOADS):
    with column:
        uploaded_files[item["key"]] = render_upload_card(item)

st.subheader("2. Choose a report")
report_columns = st.columns(3, gap="medium")
for column, report_type in zip(report_columns, REPORTS):
    with column:
        render_report_card(report_type, st.session_state["selected_report"])

st.caption(f"Selected: **{REPORTS[st.session_state['selected_report']]['title']}**")

selected_uploads_present = all(
    uploaded_files.get(key) is not None
    for key in REPORTS[st.session_state["selected_report"]]["uploads"]
)
st.button(
    "Generate report",
    key="generate_report",
    type="primary",
    icon=":material/auto_awesome:",
    width="stretch",
    disabled=not selected_uploads_present,
    on_click=generate_selected_report,
)
if not selected_uploads_present:
    st.caption("Upload the files required for your selected report to continue.")

if st.session_state.get("report_error"):
    error = st.session_state["report_error"]
    if isinstance(error, tuple):
        message, fix = error
    else:
        message, fix = error, "Upload the required workbooks and try again."
    st.error(f"Couldn’t generate the report. {message}")
    st.markdown(f"**What to fix:** {fix}")

if st.session_state.get("report_result"):
    report_type, (data, filename, details) = st.session_state["report_result"]
    st.subheader("3. Download")
    with st.container(border=True):
        st.success(f"{REPORTS[report_type]['title']} generated successfully.")
        st.caption(f"{filename} · {details}")
        st.download_button(
            "Download Excel",
            data=data,
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            icon=":material/download:",
            type="primary",
            key="download_report",
        )
        if report_type == "master" and "salary and profile fields are blank" in details:
            st.warning(
                "Salary and profile fields for newly added employees are blank. "
                "Enter verified employee details before using this workbook for payroll."
            )

with st.expander("Attendance rules", icon=":material/info:"):
    st.write("The Master sheet uses these daily marks:")
    with st.container(horizontal=True):
        st.badge("A · Absent / full unpaid leave", color="red")
        st.badge("H · Half day", color="yellow")
        st.badge("CL · Casual leave", color="green")
        st.badge("HCL · Half casual leave", color="green")
        st.badge("SL · Sick leave", color="green")
    with st.container(horizontal=True):
        st.badge("S · Sunday", color="gray")
        st.badge("HD · Company holiday", color="blue")
        st.badge("P · Present", color="blue")
    st.caption(
        "Late means strictly after 10:15 AM. Every 4th late attendance date "
        "(4th, 8th, 12th, etc.) is marked H. Carry Forward Leave (CFL) appears "
        "only in the Leaves report."
    )

st.caption(
    "Files are processed in temporary server storage. This app has no sign-in. "
    "Upload payroll data only if your organization authorizes it."
)
