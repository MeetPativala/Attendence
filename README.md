# AttendEase

AttendEase is a Streamlit app for turning a monthly Master salary workbook, InOut report, and leave workbook into three downloadable Excel reports.

## Run locally

1. Install Python 3.10 or later.
2. From this folder, install dependencies:

   ```powershell
   py -3 -m pip install -r requirements.txt
   ```

3. Start the app:

   ```powershell
   py -3 -m streamlit run streamlit_app.py
   ```

   Or double-click `run_app.bat`.

4. In the Attendance Command Centre, drop `.xlsx` files onto the source nodes on the left. Choose a report on the right, generate it from the centre panel, and select **Download Excel** when it is ready. The top bar includes light-theme and reduced-motion switches.

## Deploy on Streamlit Community Cloud

1. Create a GitHub repository and push this project’s source files to it.
2. Do **not** add employee workbooks, generated reports, or credentials to the repository. `.gitignore` excludes these file types.
3. In Streamlit Community Cloud, create an app from that repository, choose the branch, and set the main file to `streamlit_app.py`.
4. The app installs its dependencies from `requirements.txt`.
5. Set app access to **Private** and invite only approved colleagues. If your hosting plan cannot restrict access, do not process real employee payroll data there.

The app reads the report month from the Master workbook’s calendar dates in row 2. The Master export preserves existing roster rows and adds one row for each unique employee name found in the InOut report. New rows receive attendance marks and formulas, while unknown salary, identity, and profile fields stay blank for you to verify and complete.

## Attendance rules

- Approved LWP, Casual Leave (`CL`), Sick Leave (`SL`), and Carry Forward Leave requests are included in the Leaves report; Carry Forward Leave is listed separately with a green `CFL` cell and does not change Master attendance marks. Approved cancellations remove only dates for the same employee and leave type. `CL` and `SL` type codes are accepted directly too. In the Master, full LWP is marked red `A`, half LWP is yellow `H`, full Casual Leave is green `CL`, half Casual Leave is green `HCL`, and Sick Leave is green `SL`.
- Sundays are marked `S`, and the company holiday dates supplied for FY 2026-27 are marked `HD`. Approved leave does not replace those calendar marks; actual InOut attendance can still mark a worked day `P` or `H`. Dates already marked `HD` in the input Master are also retained.
- Dates without attendance, holiday, Sunday, or approved-leave marks default to `A`; attendance is `P`. The leave workbook keeps approved leave types and day quantities for detail.
- Master summary totals use Excel formulas based on each date's attendance mark. If you correct a daily mark (for example, change `A` to `P`), the Present, LWP, leave, holiday, Sunday, and Total Day Pay figures recalculate when opened in Excel. Present Days and Total Day Pay retain fractional values in their display. Total Day Pay excludes full LWP/absence days and counts an `H` as 0.5 paid day; the separate Half Day column is informational and is not added a second time. Half-day CL/HCL/SL credits count as 0.5 paid leave. Attendance cell colors also follow the selected code, including green `SL`.
- A check-in at 10:16 AM or later is late; 10:15 AM (including seconds within that minute) is on time. The 4th, 8th, 12th, etc. late check-in in the month is marked `H`, counts as 0.5 Present Day and 0.5 Half Day, and is colored peach (`#F4B084`). `H` from half-day LWP remains yellow.
- Leaves and Present workbooks each include a daily summary tab.

The configured company holidays are Independence Day (15-Aug-2026), Rakshabandhan (28-Aug-2026), Janmashtami (4-5-Sep-2026), Dussehra (20-Oct-2026), Diwali (7-13-Nov-2026), Christmas (25-Dec-2026), Utrayan (14-15-Jan-2027), Republic Day (26-Jan-2027), and Holi (22-Mar-2027). Update these dates when using a different financial-year holiday calendar.

## Privacy

This app has no sign-in feature. Uploaded workbooks are written only to temporary server storage while a report is generated, and the temporary files are removed afterward. Generated workbook data stays in the active app session to enable download. When hosted on Streamlit Community Cloud, employee data is processed on that hosting service; use an organization-approved private deployment for payroll or personal data. Never commit source workbooks or generated reports to GitHub.
