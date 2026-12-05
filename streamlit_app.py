from __future__ import annotations

import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from zipfile import BadZipFile

import streamlit as st
from openpyxl.utils.exceptions import InvalidFileException

from attendance_processor import make_leaves, make_master, make_present, read_month


REPORTS = {
    "master": {
        "title": "Master sheet",
        "description": "Daily attendance marks and salary totals.",
        "icon": ":material/table_chart:",
        "uploads": ("master_upload", "attendance_upload", "leaves_upload"),
    },
    "leaves": {
        "title": "Leaves sheet",
        "description": "Approved leave dates and day totals.",
        "icon": ":material/event_busy:",
        "uploads": ("master_upload", "leaves_upload"),
    },
    "present": {
        "title": "Present sheet",
        "description": "Unique employee check-ins by date.",
        "icon": ":material/person_check:",
        "uploads": ("master_upload", "attendance_upload"),
    },
}

UPLOADS = (
    {
        "key": "master_upload",
        "title": "Master",
        "description": "Month dates in row 2 · Employees in column B",
        "icon": ":material/table_chart:",
        "label": "Upload Master salary workbook",
    },
    {
        "key": "attendance_upload",
        "title": "InOut",
        "description": 'Must include "Emp Name" and "Office In"',
        "icon": ":material/schedule:",
        "label": "Upload InOut attendance report",
    },
    {
        "key": "leaves_upload",
        "title": "Leaves",
        "description": "Employee Name · Type · From/To Date · No Of Days · Status",
        "icon": ":material/event_note:",
        "label": "Upload Leaves workbook",
    },
)

PRIVACY_NOTE = (
    "Files are processed in temporary server storage. This app has no sign-in. "
    "Upload payroll data only if your organization authorizes it."
)

st.set_page_config(
    page_title="AttendEase | Attendance Command Centre",
    page_icon=":material/calendar_month:",
    layout="wide",
    initial_sidebar_state="collapsed",
)


@dataclass(frozen=True)
class UploadedWorkbook:
    name: str
    data: bytes

    def getvalue(self) -> bytes:
        return self.data


def clear_report() -> None:
    st.session_state["report_result"] = None
    st.session_state["report_error"] = None


def accept_upload(upload_key: str) -> None:
    upload = st.session_state.get(upload_key)
    if upload is not None:
        st.session_state[f"{upload_key}_name"] = upload.name
        st.session_state[f"{upload_key}_data"] = upload.getvalue()
        clear_report()


def remove_upload(upload_key: str) -> None:
    st.session_state.pop(f"{upload_key}_name", None)
    st.session_state.pop(f"{upload_key}_data", None)
    st.session_state.pop(upload_key, None)
    clear_report()


def choose_report(report_type: str) -> None:
    st.session_state["selected_report"] = report_type
    clear_report()


def start_generation() -> None:
    st.session_state["is_generating"] = True
    clear_report()


def saved_upload(upload_key: str) -> UploadedWorkbook | None:
    data = st.session_state.get(f"{upload_key}_data")
    name = st.session_state.get(f"{upload_key}_name")
    if data is None or name is None:
        return None
    return UploadedWorkbook(name=name, data=data)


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

        return output_path.read_bytes(), f"{prefix}_{month_name}.xlsx", details


def process_selected_report() -> None:
    selected = st.session_state["selected_report"]
    uploaded = {item["key"]: saved_upload(item["key"]) for item in UPLOADS}
    missing = [
        key for key in REPORTS[selected]["uploads"] if uploaded.get(key) is None
    ]
    if missing:
        names = [
            next(item["title"] for item in UPLOADS if item["key"] == key)
            for key in missing
        ]
        st.session_state["report_error"] = (
            "Upload the required workbook(s): " + ", ".join(names) + ".",
            "Add the missing file(s) to the source nodes, then try again.",
        )
        st.session_state["is_generating"] = False
        return

    try:
        result = build_report(
            selected,
            uploaded["master_upload"],
            uploaded["attendance_upload"],
            uploaded["leaves_upload"],
        )
    except (OSError, ValueError, BadZipFile, InvalidFileException) as error:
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
        st.session_state["report_result"] = None
    else:
        st.session_state["report_result"] = (selected, result)
        st.session_state["report_error"] = None
    finally:
        st.session_state["is_generating"] = False


def format_size(size: int) -> str:
    if size < 1024:
        return f"{size} B"
    if size < 1024 * 1024:
        return f"{size / 1024:.1f} KB"
    return f"{size / (1024 * 1024):.1f} MB"


def render_upload_node(item: dict[str, str]) -> None:
    key = item["key"]
    uploaded = saved_upload(key)
    with st.container(border=True, key=f"file_node_{key}"):
        st.markdown(f"#### {item['icon']} {item['title']}")
        st.caption(item["description"])
        if uploaded is None:
            st.badge("XLSX", icon=":material/description:", color="gray")
            st.file_uploader(
                item["label"],
                type=["xlsx"],
                key=key,
                label_visibility="collapsed",
                on_change=accept_upload,
                args=(key,),
            )
        else:
            st.badge("Ready", icon=":material/check_circle:", color="green")
            st.caption(f"{uploaded.name} · {format_size(len(uploaded.data))}")
            st.button(
                "Remove",
                key=f"remove_{key}",
                icon=":material/delete:",
                help=f"Remove {item['title']} workbook",
                on_click=remove_upload,
                args=(key,),
            )


def render_report_node(report_type: str, selected_report: str) -> None:
    report = REPORTS[report_type]
    selected = report_type == selected_report
    with st.container(border=True, key=f"report_node_{report_type}"):
        st.markdown(f"#### {report['icon']} {report['title']}")
        st.caption(report["description"])
        st.button(
            "Selected" if selected else "Select report",
            key=f"select_report_{report_type}",
            type="primary" if selected else "secondary",
            icon=":material/check:" if selected else ":material/arrow_forward:",
            width="stretch",
            on_click=choose_report,
            args=(report_type,),
        )


def flow_svg(report_type: str, generating: bool) -> str:
    source_y = {
        "master_upload": 95,
        "attendance_upload": 250,
        "leaves_upload": 405,
    }
    report_y = {"master": 95, "leaves": 250, "present": 405}
    required = REPORTS[report_type]["uploads"]
    animation_class = " wire-generating" if generating else ""
    paths = []
    for key, y in source_y.items():
        active = key in required
        css_class = "wire-active" if active else "wire-dim"
        if active:
            css_class += animation_class
        paths.append(
            f'<path class="{css_class}" d="M 30 {y} C 38 {y}, 39 250, 45 250" />'
        )
    for key, y in report_y.items():
        active = key == report_type
        css_class = "wire-active" if active else "wire-dim"
        if active:
            css_class += animation_class
        paths.append(
            f'<path class="{css_class}" d="M 55 250 C 63 250, 62 {y}, 70 {y}" />'
        )
    return (
        '<div class="flow-lines" aria-hidden="true">'
        '<svg viewBox="0 0 100 500" preserveAspectRatio="none">'
        '<defs><linearGradient id="flowGradient" x1="0" x2="1">'
        '<stop offset="0%" stop-color="#3B82F6"/>'
        '<stop offset="52%" stop-color="#8B5CF6"/>'
        '<stop offset="100%" stop-color="#2DD4BF"/>'
        "</linearGradient></defs>"
        + "".join(paths)
        + "</svg></div>"
    )


def render_core_orb(phase: str) -> None:
    st.markdown(
        f"""
        <div class="ae-orb {phase}" aria-hidden="true">
          <svg viewBox="0 0 100 100">
            <circle class="orb-track" cx="50" cy="50" r="44"></circle>
            <circle class="orb-ring" cx="50" cy="50" r="44"></circle>
          </svg>
          <span class="orb-symbol">✦</span>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_theme_css(light_mode: bool, reduce_motion: bool, uploaded_keys: set[str]) -> None:
    if light_mode:
        palette = """
          --ae-bg:#F2F5FB; --ae-panel:rgba(255,255,255,.82);
          --ae-panel-strong:#FFFFFF; --ae-ink:#13243B; --ae-muted:#52647D;
          --ae-border:rgba(36,61,97,.14); --ae-line:rgba(53,78,112,.15);
          --ae-grid:rgba(38,68,106,.045); --ae-glow:rgba(59,130,246,.10);
          --ae-field:#FFFFFF; --ae-shadow:0 18px 56px rgba(37,56,86,.10);
        """
        app_background = (
            "radial-gradient(ellipse at 50% 5%, rgba(139,92,246,.08), transparent 42%),"
            "linear-gradient(145deg,#F5F7FC,#EDF2FA)"
        )
    else:
        palette = """
          --ae-bg:#070B18; --ae-panel:rgba(16,23,45,.78);
          --ae-panel-strong:rgba(16,24,47,.94); --ae-ink:#F2F6FF;
          --ae-muted:#A7B6D1; --ae-border:rgba(183,200,239,.16);
          --ae-line:rgba(151,174,220,.15); --ae-grid:rgba(147,171,221,.045);
          --ae-glow:rgba(59,130,246,.18); --ae-field:rgba(10,16,34,.76);
          --ae-shadow:0 20px 70px rgba(0,0,0,.26);
        """
        app_background = (
            "radial-gradient(ellipse at 52% 2%, rgba(59,130,246,.15), transparent 42%),"
            "radial-gradient(ellipse at 88% 40%, rgba(139,92,246,.10), transparent 38%),"
            "linear-gradient(145deg,#070B18,#090E20 54%,#080B18)"
        )

    motion_rule = (
        """
        *, *::before, *::after { animation-duration:.01ms!important;
          animation-iteration-count:1!important; scroll-behavior:auto!important;
          transition-duration:.01ms!important; }
        """
        if reduce_motion
        else ""
    )
    uploaded_glows = "".join(
        f".st-key-file_node_{key}{{border-color:rgba(45,212,191,.48)!important;"
        "box-shadow:0 0 24px rgba(45,212,191,.10)!important;}"
        for key in uploaded_keys
    )
    st.markdown(
        f"""
        <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Sora:wght@500;600;700&display=swap');
        :root {{
          {palette}
          color-scheme: {"light" if light_mode else "dark"};
        }}
        html, body, [data-testid="stAppViewContainer"], [data-testid="stMain"] {{
          background:{app_background}!important; color:var(--ae-ink)!important;
          font-family:'Inter',sans-serif;
        }}
        body {{ overflow:hidden; }}
        [data-testid="stHeader"], [data-testid="stToolbar"], footer,
        [data-testid="stSidebar"] {{ display:none!important; }}
        .stMainBlockContainer {{
          width:100%; max-width:none; min-height:100vh; box-sizing:border-box;
          padding:12px clamp(18px,2.4vw,48px) 12px;
        }}
        .stMainBlockContainer > div[data-testid="stVerticalBlock"] {{
          gap:.65rem!important;
        }}
        h1,h2,h3,h4,h5,h6 {{
          color:var(--ae-ink)!important; font-family:'Sora',sans-serif!important;
          letter-spacing:-.025em;
        }}
        p, label, [data-testid="stCaptionContainer"], .stMarkdown, small {{
          color:var(--ae-muted);
        }}
        [data-testid="stCaptionContainer"] {{ font-size:.78rem; line-height:1.35; }}
        [data-testid="stMarkdownContainer"] h4 {{
          font-size:1.02rem; margin:.05rem 0 .22rem;
        }}
        .st-key-topbar {{
          border:1px solid var(--ae-border); border-radius:16px;
          background:var(--ae-panel); box-shadow:var(--ae-shadow);
          padding:8px 18px; backdrop-filter:blur(16px);
        }}
        .st-key-topbar [data-testid="stHorizontalBlock"] {{ align-items:center; }}
        .st-key-topbar [data-testid="stMarkdownContainer"] p {{
          margin:0; font-size:.82rem;
        }}
        .st-key-topbar [data-testid="stMarkdownContainer"] strong {{
          color:var(--ae-ink); font-family:'Sora',sans-serif; font-size:1.2rem;
        }}
        .st-key-flow_canvas {{
          position:relative; isolation:isolate; overflow:hidden;
          border:1px solid var(--ae-border)!important; border-radius:20px!important;
          background:
            radial-gradient(ellipse at 50% 50%,var(--ae-glow),transparent 40%),
            var(--ae-panel)!important; box-shadow:var(--ae-shadow);
          padding:14px 16px 12px;
          backdrop-filter:blur(18px);
        }}
        .st-key-flow_canvas::before {{
          content:""; position:absolute; inset:0; z-index:-1; pointer-events:none;
          background-image:linear-gradient(var(--ae-grid) 1px,transparent 1px),
            linear-gradient(90deg,var(--ae-grid) 1px,transparent 1px);
          background-size:28px 28px;
          mask-image:linear-gradient(to bottom,black,transparent 95%);
        }}
        .canvas-heading {{
          display:flex; justify-content:space-between; align-items:center;
          gap:12px; position:relative; z-index:1; margin:0 2px 6px;
        }}
        .canvas-heading span:first-child {{
          color:var(--ae-ink); font:600 .68rem 'Inter',sans-serif;
          letter-spacing:.14em;
        }}
        .canvas-heading span:last-child {{
          color:var(--ae-muted); font:400 .7rem 'Inter',sans-serif;
        }}
        .column-label {{
          color:var(--ae-muted); font:600 .64rem 'Inter',sans-serif;
          letter-spacing:.13em; margin:0 0 6px 2px; position:relative; z-index:1;
        }}
        .flow-lines {{
          position:absolute; inset:0; width:100%; height:100%;
          z-index:0; pointer-events:none; opacity:.9;
        }}
        .flow-lines svg {{ width:100%; height:100%; overflow:visible; }}
        .flow-lines path {{
          fill:none; stroke-width:.85; vector-effect:non-scaling-stroke;
          transition:opacity .25s ease,stroke-width .25s ease;
        }}
        .flow-lines .wire-dim {{ stroke:var(--ae-line); opacity:.5; }}
        .flow-lines .wire-active {{
          stroke:url(#flowGradient); opacity:.9; stroke-dasharray:1.4 1.5;
          stroke-width:1.15; filter:drop-shadow(0 0 3px rgba(59,130,246,.48));
        }}
        .flow-lines .wire-generating {{
          stroke-dasharray:1.4 1.5; animation:flowPulse 1.1s linear infinite;
          opacity:1; stroke-width:.82;
        }}
        @keyframes flowPulse {{ to {{ stroke-dashoffset:-5.8; }} }}
        .st-key-flow_canvas > [data-testid="stVerticalBlock"] {{
          position:relative; z-index:1; gap:.45rem!important;
        }}
        .st-key-flow_canvas > [data-testid="stElementContainer"] {{
          position:relative; z-index:1;
        }}
        .st-key-flow_canvas > [data-testid="stElementContainer"]:has(.flow-lines) {{
          position:static!important; z-index:0; height:0!important;
        }}
        .st-key-flow_canvas > [data-testid="stLayoutWrapper"] {{
          position:relative; z-index:1;
        }}
        .st-key-flow_canvas .st-key-file_node_master_upload,
        .st-key-flow_canvas .st-key-file_node_attendance_upload,
        .st-key-flow_canvas .st-key-file_node_leaves_upload,
        .st-key-flow_canvas .st-key-report_node_master,
        .st-key-flow_canvas .st-key-report_node_leaves,
        .st-key-flow_canvas .st-key-report_node_present,
        .st-key-flow_canvas .st-key-core_card {{
          border:1px solid var(--ae-border)!important;
          border-radius:16px!important; background:var(--ae-panel-strong)!important;
          box-shadow:0 8px 26px rgba(0,0,0,.10);
          padding:11px 12px 9px; transition:all .25s ease;
          backdrop-filter:blur(14px);
        }}
        .st-key-flow_canvas .st-key-file_node_master_upload,
        .st-key-flow_canvas .st-key-file_node_attendance_upload,
        .st-key-flow_canvas .st-key-file_node_leaves_upload,
        .st-key-flow_canvas .st-key-report_node_master,
        .st-key-flow_canvas .st-key-report_node_leaves,
        .st-key-flow_canvas .st-key-report_node_present,
        .st-key-flow_canvas .st-key-core_card {{
          gap:.3rem!important;
        }}
        .st-key-flow_canvas .st-key-core_card {{
          border-color:rgba(139,92,246,.28)!important;
          box-shadow:0 0 48px rgba(59,130,246,.08),0 8px 30px rgba(0,0,0,.12);
          text-align:center;
        }}
        {uploaded_glows}
        .st-key-flow_canvas .st-key-report_node_master,
        .st-key-flow_canvas .st-key-report_node_leaves,
        .st-key-flow_canvas .st-key-report_node_present {{
          margin-bottom:7px;
        }}
        .st-key-flow_canvas .st-key-report_node_{st.session_state.get("selected_report", "master")} {{
          border-color:rgba(59,130,246,.56)!important;
          box-shadow:0 0 28px rgba(59,130,246,.14);
        }}
        .st-key-flow_canvas [data-testid="stFileUploaderDropzone"] {{
          min-height:56px; padding:6px 9px; border-radius:10px;
          background:var(--ae-field); border-color:var(--ae-border);
        }}
        .st-key-flow_canvas [data-testid="stFileUploaderDropzoneInstructions"] {{
          font-size:.72rem; line-height:1.2;
        }}
        .st-key-flow_canvas [data-testid="stFileUploaderDropzoneInstructions"] svg {{
          height:1.2rem; width:1.2rem;
        }}
        .st-key-flow_canvas [data-testid="stFileUploaderDropzone"] button {{
          padding:.24rem .5rem; min-height:1.7rem; font-size:.7rem;
        }}
        .st-key-flow_canvas [data-testid="stFileUploaderDropzone"] small {{
          font-size:.62rem;
        }}
        .st-key-flow_canvas .stButton button,
        .st-key-flow_canvas .stDownloadButton button {{
          border-radius:10px; transition:all .25s ease;
        }}
        .st-key-flow_canvas .stFileUploader {{ margin-top:.15rem; }}
        .st-key-flow_canvas [data-testid="stMarkdownContainer"] p {{
          margin-bottom:.22rem;
        }}
        .st-key-flow_canvas [data-testid="stBadge"] {{
          font-size:.7rem; font-weight:600;
        }}
        .ae-orb {{
          width:66px; height:66px; margin:0 auto 5px; position:relative;
          display:grid; place-items:center;
          background:radial-gradient(circle,rgba(59,130,246,.22),rgba(139,92,246,.08) 56%,transparent 72%);
          border-radius:50%;
        }}
        .ae-orb svg {{ position:absolute; inset:0; width:100%; height:100%;
          transform:rotate(-90deg); overflow:visible; }}
        .ae-orb circle {{ fill:none; stroke-width:2.4; }}
        .orb-track {{ stroke:var(--ae-border); }}
        .orb-ring {{ stroke:url(#flowGradient); stroke-dasharray:276.5;
          stroke-dashoffset:35; stroke-linecap:round; }}
        .ae-orb .orb-symbol {{ color:#91B8FF; font-size:1.4rem; }}
        .ae-orb.is-generating .orb-ring {{
          stroke-dasharray:78 198; animation:orbit 1.1s linear infinite;
        }}
        .ae-orb.is-success {{ animation:successBurst .65s ease-out; }}
        .ae-orb.is-success .orb-ring {{ stroke-dashoffset:0; }}
        @keyframes orbit {{ to {{ transform:rotate(270deg); }} }}
        @keyframes successBurst {{
          0% {{ box-shadow:0 0 0 0 rgba(45,212,191,.5); }}
          100% {{ box-shadow:0 0 0 22px rgba(45,212,191,0); }}
        }}
        .st-key-bottom_strip {{
          border:1px solid var(--ae-border); border-radius:16px;
          background:var(--ae-panel); padding:10px 15px;
          box-shadow:var(--ae-shadow); backdrop-filter:blur(16px);
        }}
        .st-key-bottom_strip h6 {{
          color:var(--ae-muted)!important; font:600 .66rem 'Inter',sans-serif!important;
          letter-spacing:.12em; margin:0 0 .35rem;
        }}
        .st-key-bottom_strip [data-testid="stCaptionContainer"] {{
          font-size:.73rem; line-height:1.38;
        }}
        .st-key-bottom_strip [data-testid="stHorizontalBlock"] {{
          gap:.3rem; margin-bottom:.18rem;
        }}
        [data-testid="stToggle"] label {{ color:var(--ae-muted)!important; }}
        [data-testid="stAlert"] {{ border-radius:12px; }}
        @media (max-height:820px) {{
          .stMainBlockContainer {{ padding-top:8px; padding-bottom:8px; }}
          .stMainBlockContainer > div[data-testid="stVerticalBlock"] {{ gap:.45rem!important; }}
          .st-key-topbar {{ padding-top:5px; padding-bottom:5px; }}
          .st-key-flow_canvas {{ padding-top:9px; padding-bottom:8px; }}
          .st-key-flow_canvas .st-key-file_node_master_upload,
          .st-key-flow_canvas .st-key-file_node_attendance_upload,
          .st-key-flow_canvas .st-key-file_node_leaves_upload,
          .st-key-flow_canvas .st-key-report_node_master,
          .st-key-flow_canvas .st-key-report_node_leaves,
          .st-key-flow_canvas .st-key-report_node_present,
          .st-key-flow_canvas .st-key-core_card {{ padding:8px 9px 7px; }}
          .ae-orb {{ width:54px; height:54px; }}
          [data-testid="stCaptionContainer"] {{ font-size:.72rem; }}
        }}
        {motion_rule}
        </style>
        """,
        unsafe_allow_html=True,
    )


for key, default in (
    ("selected_report", "master"),
    ("report_result", None),
    ("report_error", None),
    ("is_generating", False),
    ("light_mode", False),
    ("reduce_motion", False),
):
    st.session_state.setdefault(key, default)


def render_app() -> None:
    light_mode = st.session_state["light_mode"]
    reduce_motion = st.session_state["reduce_motion"]
    uploaded_keys = {item["key"] for item in UPLOADS if saved_upload(item["key"])}
    render_theme_css(light_mode, reduce_motion, uploaded_keys)

    with st.container(key="topbar"):
        logo_col, tagline_col, controls_col = st.columns([1.05, 2.05, 1.7], vertical_alignment="center")
        with logo_col:
            st.markdown(":material/flare: **AttendEase**")
        with tagline_col:
            st.caption("Monthly attendance, leave and salary reports")
        with controls_col:
            with st.container(horizontal=True, vertical_alignment="center"):
                st.toggle("Light mode", key="light_mode")
                st.toggle("Reduce motion", key="reduce_motion")

    selected_report = st.session_state["selected_report"]
    selected_uploads = REPORTS[selected_report]["uploads"]
    ready_count = sum(saved_upload(key) is not None for key in selected_uploads)
    required_count = len(selected_uploads)
    all_ready = ready_count == required_count
    generating = st.session_state["is_generating"]

    with st.container(border=True, key="flow_canvas"):
        st.markdown(
            "<div class='canvas-heading'><span>ATTENDANCE COMMAND CENTRE</span>"
            "<span>Secure, temporary workbook processing</span></div>",
            unsafe_allow_html=True,
        )
        st.markdown(
            flow_svg(selected_report, generating),
            unsafe_allow_html=True,
        )
        source_col, core_col, report_col = st.columns(
            [1.08, 1.12, 1.08], gap="medium", vertical_alignment="center"
        )
        with source_col:
            st.markdown('<div class="column-label">SOURCE FILES</div>', unsafe_allow_html=True)
            for item in UPLOADS:
                render_upload_node(item)

        with core_col:
            if generating:
                with st.spinner("Generating your report..."):
                    process_selected_report()
                generating = st.session_state["is_generating"]
            with st.container(border=True, key="core_card"):
                phase = (
                    "is-generating"
                    if generating
                    else "is-success"
                    if st.session_state.get("report_result")
                    else ""
                )
                render_core_orb(phase)
                st.caption("ATTENDEASE ENGINE")
                if generating:
                    st.markdown("#### Generating report")
                    st.caption("Processing the selected workbooks…")
                elif st.session_state.get("report_result"):
                    report_type, (data, filename, details) = st.session_state["report_result"]
                    st.markdown("#### Report ready")
                    st.success(f"{REPORTS[report_type]['title']} generated successfully.")
                    st.caption(f"{filename} · {details}")
                    st.download_button(
                        "Download Excel",
                        data=data,
                        file_name=filename,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        icon=":material/download:",
                        type="primary",
                        width="stretch",
                        key="download_report",
                    )
                    if report_type == "master" and "salary and profile fields are blank" in details:
                        st.warning(
                            "Salary and profile fields for newly added employees are blank. "
                            "Enter verified employee details before using this workbook for payroll."
                        )
                else:
                    st.markdown("#### Ready when you are")
                    st.caption(
                        f"{ready_count} of {required_count} required files connected"
                    )
                    if all_ready:
                        st.badge("All required files ready", color="green")
                    else:
                        st.badge("Waiting for files", color="gray")
                    st.caption(
                        "Requires: "
                        + " + ".join(
                            next(item["title"] for item in UPLOADS if item["key"] == key)
                            for key in selected_uploads
                        )
                    )
                    st.button(
                        "Generate report",
                        key="generate_report",
                        type="primary",
                        icon=":material/auto_awesome:",
                        width="stretch",
                        disabled=not all_ready,
                        on_click=start_generation,
                    )
                if st.session_state.get("report_error"):
                    message, fix = st.session_state["report_error"]
                    st.error(f"Couldn’t generate the report. {message}")
                    st.caption(f"What to fix: {fix}")

        with report_col:
            st.markdown('<div class="column-label">REPORT OUTPUT</div>', unsafe_allow_html=True)
            for report_type in REPORTS:
                render_report_node(report_type, selected_report)

    with st.container(border=True, key="bottom_strip"):
        legend_col, rules_col, privacy_col = st.columns([1.28, 1.08, 1.35], gap="medium")
        with legend_col:
            st.markdown("###### ATTENDANCE LEGEND")
            with st.container(horizontal=True):
                st.badge("P · Present", color="blue")
                st.badge("A · Absent / full unpaid", color="red")
                st.badge("H · Half day", color="yellow")
                st.badge("CL / HCL / SL · Leave", color="green")
            with st.container(horizontal=True):
                st.badge("S · Sunday", color="gray")
                st.badge("HD · Holiday", color="blue")
        with rules_col:
            st.markdown("###### ATTENDANCE RULES")
            st.caption(
                "Late means after 10:15 AM; every 4th late day is H. "
                "Carry Forward Leave appears only in the Leaves report."
            )
        with privacy_col:
            st.markdown("###### PRIVACY")
            st.caption(PRIVACY_NOTE)


render_app()
