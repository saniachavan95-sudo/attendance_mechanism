# Daymark Attendance Project Context

This document is a handoff for developers and AI coding assistants. It describes the current implementation and its business rules. When behavior is unclear, inspect the source and tests; do not assume older README wording or historical chat descriptions override them.

## What the project does

Daymark is a private attendance workbook application. HR uploads a monthly raw `.xlsx` attendance workbook, chooses which employees to include, configures each selected employee's shift start and weekly off days, and generates a formatted detailed attendance report. HR can review and edit saved reports, then produce a separate simplified report. Only a simplified report that HR explicitly publishes is available to the admin account.

This is a small full-stack JavaScript application:

- Browser UI: vanilla JavaScript, HTML, and CSS.
- Workbook processing: ExcelJS in the browser.
- HTTP server: Node.js and Express.
- Persistent data: private JSON metadata files plus `.xlsx` files on disk.
- Development frontend server: Vite, proxying `/api` requests to Express.
- Windows handoff: a packaging script builds a self-contained ZIP with a portable Node runtime.

## Main user workflows

### HR

1. Sign in with the HR account.
2. Select a raw `.xlsx` attendance workbook.
3. Daymark validates its period and employee blocks.
4. All employees start selected. HR can search, select/deselect many employees, and configure each employee's shift start and weekly off weekdays. Schedule changes are automatically saved by employee ID and are loaded again on later workbook uploads; HR can still change them when needed.
5. Generate a detailed report. The browser downloads it and the server saves an HR-owned draft. The employee selection panel closes after successful generation and can be reopened to edit the selection.
6. On the HR reports list, preview a report, view employees in infographic or table form, edit a detailed workbook, delete a report, or create a simplified report.
7. Editing includes employee profile values, check-in/check-out/status cells, leave balance, setting an individual day as `WO`, and marking all matching weekdays as `WO`. Saving recalculates attendance totals and checks annual paid-leave limits.
8. A simplified report requires a non-negative `Paid Leaves Remaining` value for every employee. HR publishes it explicitly before admin access is enabled.

### Admin

Admin can list and download published simplified reports only. Admin cannot access HR-only detailed report previews, edit reports, publish reports, or see drafts.

## Attendance and workbook rules

### Raw workbook contract

- One worksheet must contain the attendance blocks; multiple matching attendance sheets are rejected.
- Cell `A4` must contain a reporting start date in `YYYY-MM-DD` form. If a date range is provided, it must cover the entire calendar month.
- Each employee block starts with `Person ID` in column A.
- Required rows in each block: `Date`, `Check-in1`, `Check-out1`, `Late`, `Status`, and `Summary`.
- The date row must list consecutive days starting at 1 and match the month length. All employee date rows must agree.
- Employee metadata is read from the template-compatible columns: person ID B, name I, department P, joining date W, position AD.
- Duplicate or missing person IDs are rejected.
- `Summary` values are semicolon-separated key/value pairs such as `Weekend: 5; Leave: 2; Late: 4`.

### Working-day total (current behavior)

Working days are counted by calendar day, never by adding late-mark counts:

- A day counts once if its check-in value parses as a timestamp, **or** its status is one of `WO`, `WEEKLY OFF`, `WEEK OFF`, `WFH`, `WORK FROM HOME`, `WORK-FROM-HOME`, `WORKFROMHOME`, `REMOTE`, `SL`, `PL`, `CL`, `DL`, or legacy `DH`.
- A check-in plus a qualifying status on the same day still counts as one.
- A check-in day counts regardless of check-out presence or shift duration. The nine-hour duration helper is used to classify shifts and calculate some late marks, not to increment the working-day total.
- Week offs, WFH, and paid-leave statuses count as working days under the current requested policy.
- In saved workbook recalculation and simplified report extraction, the result is capped by the employee's `Total Days` value.
- Late marks are kept in a separate total. They must never be added to working days.

`src/working-days.js` is the canonical helper for this rule. Keep the raw extraction, detailed report recalculation, and simplified report extraction consistent with it.

### Late marks and after-late working days

- Each employee's shift check-in defaults to `10:00`.
- With a configured shift start, check-in through `start + 10 minutes` is within the grace period and adds no schedule-based late mark.
- After the grace period through `start + 30 minutes` adds 1 mark.
- Later than `start + 30 minutes` adds 3 marks (equivalent to one half-day).
- Existing late marks from the raw workbook summary are retained as a baseline; schedule-derived marks are added to that baseline. A very-hidden `_DaymarkData` worksheet stores baselines so recalculation after editing does not count the same derived marks repeatedly.
- In addition, the current helper adds 1 mark for an on-time/within-grace paired shift shorter than nine hours. The nine-hour threshold is defined in `src/work-duration.js`. Missing/incomplete pairs do not qualify for that short-duration rule.
- Half-days from late marks: `floor(lateMarks / 3)`.
- After-late working days: `max(0, workingDays - halfDays / 2)`.
- For example, 30 working days and 90 marks yield 30 half-days and 15 after-late working days; the working-day count remains 30.

### Schedule settings and checkout

- The employee selector has one row per employee with selection, shift start, and weekdays off. Shift and week-off changes are saved in private server storage by Person ID and prefilled on future uploads. They remain editable for employee changes.
- Weekdays are represented as JavaScript weekday numbers (`0` Sunday, `1` Monday, ... `6` Saturday); no week-off days are preselected.
- Expected checkout is configured check-in plus nine hours, wrapping at midnight.
- For a configured weekly off date, generated report status is `WO` and check-in/check-out values are cleared for that day.
- If an employee has a check-in but no checkout on a non-week-off day, report generation supplies the expected checkout.
- Per-employee schedule settings are stored in the detailed workbook's very-hidden `_DaymarkData` worksheet, keyed by person ID.

### Paid leave

- Annual allowances follow an April-to-March financial year.
- `SL` (Sick Leave): 4 days.
- `PL` (Planned Leave): 8 days.
- `CL` (Casual Leave): 8 days.
- `DL` (Declared Holiday): 8 days. Legacy `DH` status entries are counted under the same allowance.
- `src/paid-leaves.js` aggregates usage from historical and current detailed reports by person ID (falling back to employee name) and reports violations when a category exceeds its allowance.
- The simplified template displays 28 total annual paid leaves. The separate `Paid Leaves Remaining` value is entered by HR and required for every employee before simplification.
- In the employee editor, the daily status is a dropdown with `PL`, `SL`, `CL`, `WFH`, and `DL`, plus blank, present/absent, and week-off options. Unrecognized statuses already present in an older workbook are retained as an option so editing does not silently erase them.

### Output workbook

- Detailed output starts from `public/attendance-template.xlsx`; simplified output starts from `public/simplified-report-template.xlsx`.
- Employee blocks expand as needed. Unused rows after the final employee are trimmed because ExcelJS `spliceRows` does not reliably update its cached row count.
- Daily columns are B:AF for up to 31 days; summary columns are AG:AN.
- A very-hidden `_DaymarkData` sheet stores schedule and late-mark baseline metadata needed for reliable later recalculation.
- Styling is centralized in `src/workbook-styles.js`; preview style normalization is in `src/workbook-preview.js`.

## Code map

### Browser and workbook logic

- `index.html`: application shell, login, HR/admin pages, report preview containers, employee selector.
- `src/main.js`: browser event handlers, login/session flow, file upload, selection and schedule controls, workbook generation, previews/editing, API calls, downloads.
- `src/attendance.js`: raw workbook validation/extraction, detailed workbook filling and resizing, metadata-sheet creation, saved-workbook total recalculation and styling.
- `src/reports.js`: detailed-workbook extraction, employee view data, simplified report creation.
- `src/work-duration.js`: Excel/time/date parsing and work-duration helpers, including the nine-hour threshold.
- `src/work-schedule.js`: check-in normalization, weekday normalization, expected checkout, date/week-off helpers.
- `src/working-days.js`: canonical date-based working-day counting.
- `src/late-marks.js`: schedule-based marks, mark baselines, half-day and after-late calculations, schedule metadata.
- `src/camera-off.js`: camera-event interval grouping, overlap merging, IST date splitting, and strict allowance calculations.
- `src/wfh-sync.js`: Person ID/date-based workbook synchronization preview, conflict handling, metadata/idempotency, and attendance recalculation.
- `src/wfh-ui.js` / `src/wfh.css`: HR-only WFH dashboard, mappings, attendance, simulated camera controls, notifications, and settings.
- `src/paid-leaves.js`: annual financial-year grouping and leave-allowance validation.
- `src/workbook-styles.js`: workbook fill palette and ExcelJS cell/row style helpers.
- `src/workbook-preview.js`: browser preview text, dimensions, and fill-color normalization.
- `src/style.css` and feature-specific CSS files: presentation and responsive layout.

### Server and package

- `server/index.js`: Express API, authentication and roles, CSRF, workbook access, static production hosting.
- `server/wfh-providers.js`: attendance-provider interface, Daymark manual/mock providers, session consolidation, and disabled Google Meet adapter.
- `server/passwords.js`: `scrypt` password hashing/verification and session-token hashing.
- `server/storage.js`: private filesystem storage, JSON validation and atomic writes, workbook index and workbook file operations.
- `scripts/setup-users.js`: interactive initial setup/reset of one HR and one admin account.
- `scripts/package-windows.js`: builds the server/setup bundles and creates `release/DaymarkAttendance.zip`; copies account hashes, saved reports, and employee schedules into the package's `data` directory, but does not copy remembered sessions or any WFH foundation stores.
- `Start-Daymark.bat`, `Setup-Daymark-Accounts.bat`: portable package launch and account setup; both point `DATA_DIR` at the extracted package's local `data` folder.
- `README.md`: installation/deployment summary. This file should stay aligned with the rules in this handoff.
- `tests/`: Node's built-in test runner tests attendance, reports, paid leaves, duration parsing, and server access controls.

## Authentication, API, and storage

There are exactly two roles/accounts: `hr` and `admin`; there is no public registration. Usernames are normalized to lowercase. Setup requires distinct usernames and passwords of at least 12 characters. Passwords are stored as salted `scrypt` hashes, not plaintext. Login is rate limited; sessions use an HTTP-only, same-site cookie and a CSRF token for writes. Normal sessions last eight hours; “Remember me” sessions last 30 days and are persisted.

Important endpoints in `server/index.js`:

- `GET /api/health`, `GET /api/session`, `POST /api/login`, `POST /api/logout`
- `GET /api/hr/employee-directory`, `GET/POST /api/hr/employee-mappings`, `PUT /api/hr/employee-mappings/:personId`
- `GET /api/hr/wfh`: private WFH dashboard data and derived camera intervals/notifications.
- `POST /api/hr/wfh/attendance`, `PUT /api/hr/wfh/attendance/:id`: HR entry and audited corrections.
- `POST /api/hr/wfh/provider-sessions`: HR-authorized historical/manual provider sessions.
- `POST /api/hr/wfh/camera-events`: simulated events only; live ingestion is disabled.
- `PUT /api/hr/wfh/notifications/:id`, `PUT /api/hr/wfh/settings`, `POST /api/hr/wfh/sync-history`
- `POST /api/workbooks`: HR saves a generated detailed draft.
- `GET /api/hr/workbooks`: HR's own report list.
- `GET /api/hr/workbooks/:id/preview`: HR fetches a workbook for preview/editing.
- `PUT /api/hr/workbooks/:id`: HR saves edits to their own detailed workbook.
- `POST /api/hr/workbooks/:id/simplified`: HR saves a simplified report sourced from their detailed workbook.
- `POST /api/hr/workbooks/:id/publish`: HR publishes their simplified report.
- `DELETE /api/hr/workbooks/:id`: HR deletes their own report.
- `GET /api/workbooks`, `GET /api/workbooks/:id/download`: admin lists/downloads published simplified reports.

Workbook uploads are limited to 25 MB. HR operations are restricted to reports created by the signed-in HR account. Use CSRF protection for state-changing requests.

By default, storage is `%LOCALAPPDATA%\\DaymarkAttendance` on Windows and `~/.local/share/daymark-attendance` elsewhere. `DATA_DIR` overrides this. Data contains `users.json`, `workbooks.json`, `sessions.json`, `employee-schedules.json`, the WFH stores (`wfh-attendance.json`, `employee-mapping.json`, `camera-events.json`, `notifications.json`, `wfh-settings.json`, and `wfh-sync-history.json`), and a `workbooks/` directory. WFH JSON files are private, validated, atomically written, and exposed only through authenticated HR APIs with private/no-store caching. Camera-event storage contains metadata only; it does not store photographs, audio, video, or facial data. Simulated camera event ingestion is enabled for local testing; live camera monitoring and Google Meet collection are disabled pending employee notice, authorization, secure connectivity, and platform usage review. JSON writes are atomic; workbook files use generated UUID names.

WFH settings include provider selection (manual or mock only), a default 3,600-second camera OFF allowance, HR threshold notifications, and a retention value. Retention is configuration only and no purge job is implemented. Camera OFF duration is derived from confirmed OFF-to-transition intervals, overlaps are merged, ongoing intervals are counted to the current time, and totals are split by Asia/Kolkata calendar date. UNKNOWN, disconnected, and unavailable monitoring time is not counted as OFF.

Detailed-report WFH synchronization is an HR-approved draft update. It matches by Person ID and date, previews conflicts, preserves biometric/manual entries, weekly offs, and paid leaves, keeps missing checkouts blank, and recalculates through the existing canonical helper. WFH status remains the status cell value. Sync markers in a very-hidden workbook sheet make repeated application idempotent and allow subsequent manual edits to be detected. Editing a detailed draft marks linked simplified drafts stale; stale drafts cannot be published, and published reports are not modified by synchronization.

The Windows ZIP is a shared-host package: one laptop runs the server and opens its own browser; clients on the same trusted private network can use the host's network URL without installing Node. The ZIP carries account hashes, saved employee reports, and employee schedules, so treat it as confidential. It uses unencrypted HTTP and is only suitable for a trusted private network; do not expose/port-forward it to the public internet.

## Development and verification

Recommended runtime: Node.js 22. From the project root:

```powershell
npm install
npm run setup:users
npm run dev
```

`npm run dev` starts Express on port 3001 and Vite on its development port; open the URL printed by Vite. `.env.example` lists `PORT`, `NODE_ENV`, and `DATA_DIR`.

Other useful commands:

```powershell
npm test
npm run build
npm run package:windows
npm run setup:users -- --reset
```

The Windows package command builds the frontend and writes `release\\DaymarkAttendance.zip`. Account setup is interactive and should be run from a real terminal.

## Guidance for future AI changes

1. Read the relevant source and tests before editing; treat this document as orientation, not as a substitute for source-of-truth.
2. For attendance arithmetic, update `src/working-days.js`, `src/late-marks.js`, `src/attendance.js`, and `src/reports.js` consistently as needed. Add a focused regression test in the existing tests.
3. Preserve the separation between attendance days, late marks, half-days, and after-late working days. Never add late marks directly to attendance days.
4. Any change to workbook cell layout must be checked against both Excel templates, saved-workbook editing/recalculation, browser preview extraction, and simplified report generation.
5. Keep HR/admin authorization, ownership filtering, CSRF checks, validation, and filesystem data private when changing the API or packaging.
6. Do not copy real account files or employee workbooks into source-controlled docs or test fixtures. The Windows ZIP is intentionally generated and contains private data.
7. Run the smallest relevant test during iteration, then `npm test` and `npm run build` for broad changes. `npm run package:windows` also builds and verifies the deployable archive.

## Current documentation caveat

The workbook-expectations section of older project documentation previously described working days as nine-hour shifts plus late marks. That description is obsolete. The implemented rule is documented above: one working day per date with a parsed check-in or a counted status; late marks are separate and only affect half-day/after-late calculations.
