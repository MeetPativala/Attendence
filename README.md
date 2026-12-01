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

4. Upload the three `.xlsx` files, then select **Master sheet**, **Leaves sheet**, or **Present sheet** and download the generated workbook.

## Deploy on Streamlit Community Cloud

1. Create a GitHub repository and push this project’s source files to it.
2. Do **not** add employee workbooks, generated reports, or credentials to the repository. `.gitignore` excludes these file types.
3. In Streamlit Community Cloud, create an app from that repository, choose the branch, and set the main file to `streamlit_app.py`.
4. The app installs its dependencies from `requirements.txt`.
5. Set app access to **Private** and invite only approved colleagues. If your hosting plan cannot restrict access, do not process real employee payroll data there.

The app reads the report month from the Master workbook’s calendar dates in row 2. The Master export preserves existing roster rows and adds one row for each unique employee name found in the InOut report. New rows receive attendance marks and formulas, while unknown salary, identity, and profile fields stay blank for you to verify and complete.

## Attendance rules

- Approved LWP, Casual Leave, and Sick Leave requests are included; approved cancellations are removed.
- Existing `HD` (holiday) and `S` (weekly off) marks in the Master calendar are retained.
- No attendance or leave mark defaults to `A`; attendance is `P`; approved leave marks are `LWP`, `CL`, or `SL`; half day is `H`.
- A check-in strictly after 10:15 AM is late. The 4th, 8th, 12th, etc. late check-in in the month is marked `H`.
- Leaves and Present workbooks each include a daily summary tab.

## Privacy

This app has no sign-in feature. Uploaded workbooks are written only to temporary server storage while a report is generated, and the temporary files are removed afterward. Generated workbook data stays in the active app session to enable download. When hosted on Streamlit Community Cloud, employee data is processed on that hosting service; use an organization-approved private deployment for payroll or personal data. Never commit source workbooks or generated reports to GitHub.
