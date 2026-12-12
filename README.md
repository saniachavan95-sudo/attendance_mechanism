# Daymark attendance workbook generator

Daymark converts a raw attendance `.xlsx` workbook into the detailed monthly attendance-sheet layout. Detailed reports are HR-only and can be previewed, edited in the browser, and deleted. HR can create a separate simplified report from the edited detail; only that simplified report can be published for admin access.

## Set up the two accounts

Install dependencies, then run account setup once from an interactive terminal:

```powershell
npm install
npm run setup:users
```

Create one HR username/password and one admin username/password when prompted. Usernames are case-insensitive, must be different, and can contain 2-32 letters, numbers, dots, underscores, or hyphens. Choose a password of up to 256 characters. Passwords are hidden during entry and only password hashes are stored. There is no public registration.

To replace existing accounts, stop the app and run `npm run setup:users -- --reset`. This changes both login accounts and keeps saved workbooks.

By default, private account and workbook files are stored outside the project in `%LOCALAPPDATA%\DaymarkAttendance` on Windows. Set `DATA_DIR` to a persistent, access-controlled folder before setup and server startup if you need a custom location. Keep this folder private and back it up according to your organization's records policy.

## Run locally

```powershell
npm run dev
```

Open the local URL printed by Vite. A detailed report named `AttendanceRecord_Month_Year.xlsx` downloads locally and appears as HR-only on the HR page. In the report's **Edit** view, HR enters each employee's paid-leave balance in the **Paid Leaves Remaining** summary column, then creates a separate `AttendanceRecord_Simplified_Month_Year.xlsx` report. HR must click **Publish** on the simplified report before the admin can see or download it. Detailed reports are never published to the admin list.

Creating a simplified report requires a non-negative balance for every employee. The app names any missing employee balances so HR can fill them in before trying again.
Use the theme button in the header to switch between light and dark mode. Daymark remembers the choice in that browser.

## HR WFH management

The HR workspace includes **Dashboard**, **Employee mapping**, **WFH attendance**, and **Settings** views. WFH records are persisted separately in private JSON stores under `DATA_DIR`; they do not modify uploaded raw workbooks.

Create a mapping using the biometric Person ID. The employee selector can be prefilled from saved schedules and employee details in HR-owned detailed workbooks. Identity matching is by Person ID only; display names are never used for automatic matching. External identity references and Person IDs must be unique. HR can edit, disable WFH tracking, deactivate, and reactivate mappings.

HR can enter attendance with check-in and optional checkout timestamps, then correct records with a required reason. Corrections retain an audit history. Timestamps are stored in UTC and displayed in IST. The dashboard supports daily/monthly filtering, employee search, pending checkouts, camera state/coverage, and interval details.

Camera-event controls are explicitly for **simulated local testing**. They do not monitor a device or meeting. OFF intervals are counted only while OFF is confirmed; UNKNOWN, disconnected, and unavailable periods are excluded. The default allowance is 60 minutes per attendance day. Exactly 60 minutes does not trigger an HR notification; exceeding it creates or updates one notification per employee/day. There are no employee warnings, attendance deductions, or salary deductions.

The attendance-provider interface supports HR-controlled Daymark entries and a mock provider. Live Google Meet collection is disabled pending a review of permitted usage. No photos, audio, video, facial images, or biometric templates are collected. The provider-session endpoint can accept HR-authorized historical sessions where the source supports recovery; it preserves pending checkouts and consolidates sessions.

On a detailed report draft, **Sync WFH Attendance** previews proposed changes for selected employees and the report month. Review conflicts and approve eligible rows before applying. Matching is by Person ID and attendance date. Existing biometric/manual values, weekly offs, and paid leaves are preserved and flagged; missing checkout remains blank. The raw workbook is not changed. WFH remains the canonical status, existing attendance calculation helpers recalculate totals, and repeated sync is idempotent. A detailed edit marks linked simplified drafts stale; stale drafts cannot be published, and HR can regenerate a new simplified draft. Published reports are not modified by sync.

Settings expose provider selection (Google Meet remains disabled), notification enablement, allowance, retention configuration, connection status, and last successful synchronization. Retention is configuration only; automatic purging is not implemented.

## Deploy

Build and start the production server:

```powershell
npm run build
npm start
```

Use HTTPS behind a trusted reverse proxy, set `NODE_ENV=production`, and configure `DATA_DIR` as persistent private storage. If the reverse proxy is the only service that can reach the app, set `TRUST_PROXY=1`. The optional “Remember me” selection keeps a session for 30 days, including across server restarts; otherwise, the session expires after eight hours. Sign out revokes a remembered session. Session cookies are HTTP-only and same-site.

## One-click Windows shared-host package

Employee shift start and week-off settings are saved by employee ID when changed and loaded the next time HR uploads a workbook. HR can still edit either setting at any time. They are stored in `employee-schedules.json` inside `DATA_DIR`.

The WFH system uses separate private JSON files in `DATA_DIR` for attendance, employee identity mappings, simulated camera-event metadata, HR notifications, settings, and sync history. HR APIs require authentication, HR authorization, and CSRF validation for writes. The stores do not contain photographs, audio, video, or facial data, and are not copied into portable packages. Live camera and Google Meet collection are disabled.

On Windows, run `npm run package:windows` to create `release\DaymarkAttendance.zip`. The clean ZIP contains the app, workbook templates, and a bundled Node.js runtime. Extract it on the host PC, run `Setup-Daymark-Accounts.bat` once to create fresh accounts, then run `Start-Daymark.bat`. Other devices on a trusted private network can open the address shown in the server window in a browser. See `PORTABLE-README.txt` for Google Meet setup.

The portable package stores its working account, report, and employee schedule data in its own `data` folder, next to `Start-Daymark.bat`. Back up the extracted package's `data` folder to preserve its accounts, reports, and schedules.

This package uses unencrypted HTTP for a trusted private network. Only allow access on a private network you trust, do not use public Wi-Fi, and do not expose or port-forward port 3001 to the internet. If Windows Firewall asks, allow access only on private networks. The production server normally uses secure cookies; the package explicitly disables that protection to support HTTP, so do not reuse this package on an untrusted network.

## Workbook expectations

- The raw workbook has one attendance worksheet with employee blocks beginning at `Person ID`.
- Each block contains `Date`, `Check-in1`, `Check-out1`, `Late`, `Status`, and `Summary` rows.
- Cell A4 contains the reporting period as a start and end date in `YYYY-MM-DD` format.
- All employee blocks use the same days for that reporting month.

The output preserves the attendance-sheet layout, carries over employee metadata, check-in/check-out values, and daily statuses, and expands employee rows when needed. **Working Days** counts each date once when it has a parsed check-in or a counted status (`WO`, WFH, or a supported leave status). A check-in day counts regardless of shift length; weekly offs and paid leaves also count as working days. Late marks are kept separately and are never added to working days. Existing late marks come from the raw summary; schedule-based late marks are calculated using each employee's shift start. Every three late marks count as one half day, and after-late working days are calculated as `max(0, working days - half-days / 2)`.

Generated workbooks use `#FFF0D1` for working days, pale blue (`#DDEBF7`) for weekly offs, light green (`#E2F0D9`) across the check-in, check-out, and status cells of work-from-home days, light pink (`#F4CCCC`) for late marks, short shifts, and absences, `#FFC000` for paid-leave balances entered by HR, and lemon yellow (`#FFFF00`) across each employee identity row. Short or incomplete timestamp pairs and summary totals also use distinct fills.

The detailed report includes a blank **Paid Leaves Remaining** field for each employee. HR fills it in through **Edit** before generating the simplified report. Annual paid-leave status codes are `SL` (4 days), `PL` (8 days), `CL` (8 days), and `DL` (Declared Holiday, 8 days); legacy `DH` entries are counted under the same `DL` allowance. Usage is tracked across the April–March financial year, and saving is blocked if a category allowance is exceeded. Late marks are shown separately from working days; three late marks count as one half day, and each half-day deducts half a working day from after-late working days. The simplified report shows the annual allowance of 28 paid leaves per employee. The date-range heading in the simplified template is retained as provided.

HR can open **Employees** on a detailed report to select any employee and view their profile, monthly totals, and daily attendance in either infographic or table format. The employee preview also supports editing profile details, daily check-in/check-out/status cells, and paid-leave balance. The daily status editor is a dropdown that includes `PL`, `SL`, `CL`, `WFH`, and `DL` (Declared Holiday), along with blank, present/absent, and week-off statuses. HR can also choose a weekday to mark every matching date for that employee as `WO`. Saving updates the report and recalculates attendance totals.

## Checks

```powershell
npm test
npm run build
npm audit
```
