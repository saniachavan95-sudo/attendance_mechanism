import { extractDetailedReportEmployees } from "../src/reports.js";
import assert from "node:assert/strict";
import { randomUUID } from "node:crypto";
import { spawn } from "node:child_process";
import { once } from "node:events";
import { createServer } from "node:net";
import { mkdir, mkdtemp, readFile, readdir, rm, writeFile } from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { test } from "node:test";
import ExcelJS from "exceljs";
import { hashPassword } from "../server/passwords.js";

const projectDirectory = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");

async function getAvailablePort() {
  const server = createServer();
  server.listen(0, "127.0.0.1");
  await once(server, "listening");
  const { port } = server.address();
  await new Promise((resolve, reject) => {
    server.close((error) => (error ? reject(error) : resolve()));
  });
  return port;
}

async function waitForServer(child, url) {
  let lastError;
  for (let attempt = 0; attempt < 100; attempt += 1) {
    if (child.exitCode !== null) throw new Error(`Server exited before becoming ready with code ${child.exitCode}.`);
    try {
      const response = await fetch(url);
      if (response.ok) return;
    } catch (error) {
      lastError = error;
    }
    await new Promise((resolve) => setTimeout(resolve, 50));
  }
  throw new Error(`Server did not become ready: ${lastError?.message ?? "timed out"}`);
}

async function signIn(baseUrl, username, password, rememberMe = false) {
  const response = await fetch(`${baseUrl}/api/login`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ username, password, rememberMe }),
  });
  return {
    response,
    session: await response.json(),
    cookie: response.headers.get("set-cookie")?.split(";")[0],
  };
}

test("enforces HR/admin access and stores downloadable workbooks", async (t) => {
  const dataDirectory = await mkdtemp(path.join(os.tmpdir(), "daymark-api-test-"));
  const port = await getAvailablePort();
  const hrPassword = "x";
  const adminPassword = "admin-test-password-456";
  const users = [
    { username: "hr.test", role: "hr", passwordHash: await hashPassword(hrPassword) },
    { username: "admin.test", role: "admin", passwordHash: await hashPassword(adminPassword) },
  ];
  await writeFile(path.join(dataDirectory, "users.json"), JSON.stringify(users), { flag: "wx" });
  const legacyNotification = {
    id: randomUUID(),
    personId: "P-WFH-API",
    attendanceDate: "2026-01-12",
    notificationType: "CAMERA_OFF_THRESHOLD_EXCEEDED",
    message: "Legacy inflated simulation alert",
    createdAt: "2026-01-12T10:30:00.000Z",
    updatedAt: "2026-01-12T10:30:00.000Z",
    isRead: false,
  };
  const notificationsPath = path.join(dataDirectory, "notifications.json");
  await writeFile(notificationsPath, JSON.stringify([legacyNotification]));
  const legacyId = randomUUID();
  const legacyBytes = Buffer.from("legacy detailed workbook");
  await mkdir(path.join(dataDirectory, "workbooks"));
  await writeFile(path.join(dataDirectory, "workbooks", `${legacyId}.xlsx`), legacyBytes);
  await writeFile(
    path.join(dataDirectory, "workbooks.json"),
    JSON.stringify([{
      id: legacyId,
      filename: "AttendanceRecord_October_2026.xlsx",
      reportMonth: "2026-10",
      employeeCount: 1,
      createdAt: new Date().toISOString(),
      createdBy: "hr.test",
      status: "published",
      publishedAt: new Date().toISOString(),
      storedFileName: `${legacyId}.xlsx`,
    }]),
  );

  const meetFixtureDate = "2026-01-12";
  const meetFixturePath = path.join(dataDirectory, "meet-fixture.mjs");
  await writeFile(meetFixturePath, [
    'const fetcher = globalThis.fetch;',
    'globalThis.fetch = (value, options) => {',
    '  const url = new URL(value);',
    '  if (url.hostname === "oauth2.googleapis.com") {',
    '    const grantType = options.body.get("grant_type");',
    '    if (grantType === "refresh_token" && options.body.get("refresh_token") === "fixture-refresh-secret") {',
    '      return Response.json({ access_token: "fixture-renewed-token", expires_in: 3600 });',
    '    }',
    '    if (grantType !== "authorization_code") throw Error("Unexpected OAuth grant");',
    '    return Response.json({ access_token: "fixture-meet-token", refresh_token: "fixture-refresh-secret", expires_in: 3600 });',
    '  }',
    '  if (url.hostname !== "meet.googleapis.com") return fetcher(value, options);',
    '  if (!["Bearer fixture-meet-token", "Bearer fixture-renewed-token"].includes(options.headers.Authorization)) throw Error("Unexpected token");',
    '  if (url.pathname === "/v2/conferenceRecords") {',
    '    return Response.json({ conferenceRecords: url.searchParams.get("filter").includes("IS NULL") ? [] : [{ name: "conferenceRecords/demo" }] });',
    '  }',
    '  if (url.pathname.endsWith("/participants")) {',
    '    return Response.json({ participants: ["mapped", "unmapped"].map((id) => ({',
    '      name: "conferenceRecords/demo/participants/" + id, signedinUser: { user: "users/" + id, displayName: id === "mapped" ? "Synthetic API Employee" : "Unmapped Person" },',
    '    })) });',
    '  }',
    '  return Response.json({ participantSessions: [',
    '    { startTime: "2026-01-12T03:30:00Z", endTime: "2026-01-12T04:00:00Z" },',
    '    { startTime: "2026-01-12T04:15:00Z", endTime: "2026-01-12T05:00:00Z" },',
    '    { startTime: "2026-01-31T18:29:00Z", endTime: "2026-01-31T18:32:00Z" },',
    '    { startTime: "2026-01-31T18:31:00Z", endTime: "2026-01-31T19:00:00Z" },',
    '  ] });',
    '};',
  ].join("\n"));

  let child;
  let serverErrors = "";
  const startServer = () => {
    const serverProcess = spawn(process.execPath, ["--import", pathToFileURL(meetFixturePath).href, "server/index.js"], {
      cwd: projectDirectory,
      env: {
        ...process.env,
        DATA_DIR: dataDirectory,
        NODE_ENV: "production",
        COOKIE_SECURE: "false",
        HOST: "127.0.0.1",
        PORT: String(port),
      },
      stdio: ["ignore", "ignore", "pipe"],
    });
    serverProcess.stderr.setEncoding("utf8");
    serverProcess.stderr.on("data", (chunk) => {
      serverErrors += chunk;
    });
    return serverProcess;
  };
  child = startServer();
  t.after(async () => {
    if (child.exitCode === null) {
      const exited = once(child, "exit");
      child.kill();
      await exited;
    }
    await rm(dataDirectory, { recursive: true, force: true });
  });

  const baseUrl = `http://127.0.0.1:${port}`;
  await waitForServer(child, `${baseUrl}/api/health`).catch((error) => {
    throw new Error(`${error.message}\n${serverErrors}`);
  });

  assert.equal((await fetch(`${baseUrl}/api/workbooks`)).status, 401);
  assert.equal((await fetch(`${baseUrl}/api/hr/employee-schedules`)).status, 401);
  const hr = await signIn(baseUrl, "HR.TEST", hrPassword);
  assert.equal(hr.response.status, 200);
  assert.equal(hr.session.user.role, "hr");
  assert.ok(hr.cookie);
  assert.doesNotMatch(hr.response.headers.get("set-cookie"), /\bSecure\b/i);

  assert.equal((await fetch(`${baseUrl}/api/hr/employee-mappings`)).status, 401);
  const mappingWithoutCsrf = await fetch(`${baseUrl}/api/hr/employee-mappings`, {
    method: "POST",
    headers: { Cookie: hr.cookie, "Content-Type": "application/json" },
    body: JSON.stringify({
      personId: "P-WFH-API",
      employeeName: "Synthetic API Employee",
      externalIdentityRef: "mock-identity",
      wfhTrackingEnabled: true,
    }),
  });
  assert.equal(mappingWithoutCsrf.status, 403);
  const mappingResponse = await fetch(`${baseUrl}/api/hr/employee-mappings`, {
    method: "POST",
    headers: {
      Cookie: hr.cookie,
      "Content-Type": "application/json",
      "X-CSRF-Token": hr.session.csrfToken,
    },
    body: JSON.stringify({
      personId: "P-WFH-API",
      employeeName: "Synthetic API Employee",
      department: "Testing",
      externalIdentityRef: "users/mapped",
      wfhTrackingEnabled: true,
    }),
  });
  assert.equal(mappingResponse.status, 201);
  assert.equal((await mappingResponse.json()).mappingStatus, "ACTIVE");
  const duplicateMapping = await fetch(`${baseUrl}/api/hr/employee-mappings`, {
    method: "POST",
    headers: {
      Cookie: hr.cookie,
      "Content-Type": "application/json",
      "X-CSRF-Token": hr.session.csrfToken,
    },
    body: JSON.stringify({
      personId: "P-WFH-API",
      employeeName: "Synthetic Duplicate",
      externalIdentityRef: "another-identity",
      wfhTrackingEnabled: true,
    }),
  });
  assert.equal(duplicateMapping.status, 409);

  const todayIst = new Intl.DateTimeFormat("en-CA", { timeZone: "Asia/Kolkata" }).format(new Date());
  const attendanceResponse = await fetch(`${baseUrl}/api/hr/wfh/attendance`, {
    method: "POST",
    headers: {
      Cookie: hr.cookie,
      "Content-Type": "application/json",
      "X-CSRF-Token": hr.session.csrfToken,
    },
    body: JSON.stringify({
      personId: "P-WFH-API",
      attendanceDate: todayIst,
      checkInAt: new Date(Date.now() - 4 * 60 * 60 * 1000).toISOString(),
      checkOutAt: null,
      remarks: "Synthetic manual entry",
    }),
  });
  assert.equal(attendanceResponse.status, 201);
  const attendanceRecord = await attendanceResponse.json();
  assert.equal(attendanceRecord.status, "WFH");
  assert.equal(attendanceRecord.checkOutAt, null);
  const correctionResponse = await fetch(`${baseUrl}/api/hr/wfh/attendance/${attendanceRecord.id}`, {
    method: "PUT",
    headers: {
      Cookie: hr.cookie,
      "Content-Type": "application/json",
      "X-CSRF-Token": hr.session.csrfToken,
    },
    body: JSON.stringify({ remarks: "Corrected synthetic entry", reason: "Test correction audit" }),
  });
  assert.equal(correctionResponse.status, 200);
  const correctedRecord = await correctionResponse.json();
  assert.equal(correctedRecord.auditHistory.length, 1);
  assert.equal(correctedRecord.auditHistory[0].changedBy, "hr.test");

  const simulatedCamera = await fetch(baseUrl + "/api/hr/wfh/camera-events", {
    method: "POST",
    headers: { Cookie: hr.cookie, "Content-Type": "application/json", "X-CSRF-Token": hr.session.csrfToken },
    body: JSON.stringify({ personId: "P-WFH-API", sessionId: "API-SIMULATED-SESSION",
      eventAt: "2026-01-12T03:30:00Z", state: "OFF", source: "MOCK_SIMULATED" }),
  });
  assert.equal(simulatedCamera.status, 404);
  assert.deepEqual(JSON.parse(await readFile(path.join(dataDirectory, "camera-events.json"), "utf8")), []);
  const attendancePath = path.join(dataDirectory, "wfh-attendance.json");
  const legacyAttendance = JSON.parse(await readFile(attendancePath, "utf8"));
  legacyAttendance[0].cameraOffDurationSeconds = 57600;
  legacyAttendance[0].monitoringCoverageStatus = "COMPLETE";
  await writeFile(attendancePath, JSON.stringify(legacyAttendance));
  const meetSetupUrl = baseUrl + "/api/hr/wfh/meet-setup";
  const meetSetupBody = {
    meeting: "https://meet.google.com/abc-defg-hij?example=1",
    clientId: "fixture.apps.googleusercontent.com",
    clientSecret: "fixture-secret",
  };
  const meetSetupHeaders = {
    Cookie: hr.cookie, "Content-Type": "application/json", "X-CSRF-Token": hr.session.csrfToken,
  };
  assert.equal((await fetch(meetSetupUrl)).status, 401);
  assert.equal((await fetch(meetSetupUrl, {
    method: "PUT", headers: { Cookie: hr.cookie, "Content-Type": "application/json" },
    body: JSON.stringify(meetSetupBody),
  })).status, 403);
  const setupSaved = await fetch(meetSetupUrl, {
    method: "PUT", headers: meetSetupHeaders, body: JSON.stringify(meetSetupBody),
  });
  assert.equal(setupSaved.status, 200);
  assert.deepEqual(await setupSaved.json(), { meetingCode: "abc-defg-hij", hasClient: true });
  assert.deepEqual(await (await fetch(meetSetupUrl, { headers: meetSetupHeaders })).json(), {
    meetingCode: "abc-defg-hij", hasClient: true, connected: false, staysLinked: false,
  });
  const meetConnectUrl = baseUrl + "/api/hr/wfh/meet-connect";
  const meetConnectRequest = {
    method: "POST",
    body: JSON.stringify({}),
    headers: { Cookie: hr.cookie, "Content-Type": "application/json" },
  };
  assert.equal((await fetch(meetConnectUrl, meetConnectRequest)).status, 403);
  meetConnectRequest.headers["X-CSRF-Token"] = hr.session.csrfToken;
  const meetConnect = await fetch(meetConnectUrl, meetConnectRequest);
  assert.equal(meetConnect.status, 200);
  const meetAuthorization = new URL((await meetConnect.json()).authorizationUrl);
  assert.equal(meetAuthorization.searchParams.get("client_id"), meetSetupBody.clientId);
  assert.equal(meetAuthorization.searchParams.has("client_secret"), false);
  const meetCallback = new URL(meetAuthorization.searchParams.get("redirect_uri"));
  meetCallback.searchParams.set("state", meetAuthorization.searchParams.get("state"));
  meetCallback.searchParams.set("error", "access_denied");
  assert.equal((await fetch(meetCallback)).status, 400);
  const meetPreviewUrl = baseUrl + "/api/hr/wfh/meet-preview";
  const meetPreviewRequest = {
    method: "POST",
    body: JSON.stringify({ date: "2026-01-12", sample: true }),
    headers: { Cookie: hr.cookie, "Content-Type": "application/json" },
  };
  assert.equal((await fetch(meetPreviewUrl, meetPreviewRequest)).status, 403);
  meetPreviewRequest.headers["X-CSRF-Token"] = hr.session.csrfToken;
  const meetPreview = await fetch(meetPreviewUrl, meetPreviewRequest);
  assert.equal(meetPreview.status, 200);
  assert.deepEqual((await meetPreview.json()).rows.map((row) => row.sessionCount), [2, 1]);
  assert.deepEqual(JSON.parse(await readFile(attendancePath, "utf8")), legacyAttendance);
  assert.deepEqual(JSON.parse(await readFile(notificationsPath, "utf8")), [legacyNotification]);

  const wfhDashboardResponse = await fetch(`${baseUrl}/api/hr/wfh`, {
    headers: { Cookie: hr.cookie },
  });
  assert.equal(wfhDashboardResponse.status, 200);
  const wfhDashboard = await wfhDashboardResponse.json();
  assert.deepEqual(wfhDashboard.notifications, []);
  assert.deepEqual(wfhDashboard.cameraEvents, []);
  assert.deepEqual(wfhDashboard.cameraOffByDay, []);
  assert.equal(wfhDashboard.attendance[0].cameraOffDurationSeconds, 0);
  assert.equal(wfhDashboard.attendance[0].monitoringCoverageStatus, "NOT_MONITORED");

  const schedulesBeforeSave = await fetch(`${baseUrl}/api/hr/employee-schedules`, {
    headers: { Cookie: hr.cookie },
  });
  assert.equal(schedulesBeforeSave.status, 200);
  assert.deepEqual(await schedulesBeforeSave.json(), {});
  const cameraIssue = await fetch(baseUrl + "/api/hr/wfh/camera-team/issue", {
    method: "POST",
    headers: { Cookie: hr.cookie, "X-CSRF-Token": hr.session.csrfToken, "Content-Type": "application/json" },
    body: JSON.stringify({ personId: "P-WFH-API" }),
  });
  assert.equal(cameraIssue.status, 200);
  const cameraCode = await cameraIssue.json();
  const cameraEnroll = (headers) => fetch(baseUrl + "/api/local/camera-team/enroll", {
    method: "POST", headers: { ...headers, "Content-Type": "application/json" },
    body: JSON.stringify({ code: cameraCode.code }),
  });
  const origin = "chrome-extension://abcdefghijklmnopabcdefghijklmnop";
  assert.equal((await cameraEnroll({})).status, 403);
  const enrolled = await cameraEnroll({ Origin: origin });
  assert.equal(enrolled.status, 200);
  const cameraToken = (await enrolled.json()).token;
  assert.equal((await cameraEnroll({ Origin: origin })).status, 401);
  const cameraEvent = await fetch(baseUrl + "/api/local/camera-team/heartbeat", {
    method: "POST",
    headers: { Origin: origin, Authorization: "Bearer " + cameraToken, "Content-Type": "application/json" },
    body: JSON.stringify({ meetingCode: cameraCode.meetingCode, sessionId: randomUUID(), state: "OFF" }),
  });
  assert.equal(cameraEvent.status, 204);

  const scheduleWithoutCsrf = await fetch(`${baseUrl}/api/hr/employee-schedules`, {
    method: "PUT",
    headers: { Cookie: hr.cookie, "Content-Type": "application/json" },
    body: JSON.stringify({ personId: "E-1", fixedCheckIn: "09:30", weekOffDays: ["0"] }),
  });
  assert.equal(scheduleWithoutCsrf.status, 403);
  const saveSchedule = await fetch(`${baseUrl}/api/hr/employee-schedules`, {
    method: "PUT",
    headers: {
      Cookie: hr.cookie,
      "Content-Type": "application/json",
      "X-CSRF-Token": hr.session.csrfToken,
    },
    body: JSON.stringify({ personId: "E-1", fixedCheckIn: "09:30", weekOffDays: ["0", "6", "0"] }),
  });
  assert.equal(saveSchedule.status, 200);
  assert.deepEqual(await saveSchedule.json(), {
    personId: "E-1",
    fixedCheckIn: "09:30",
    weekOffDays: ["0", "6"],
  });
  assert.deepEqual(
    await (await fetch(`${baseUrl}/api/hr/employee-schedules`, { headers: { Cookie: hr.cookie } })).json(),
    { "E-1": { fixedCheckIn: "09:30", weekOffDays: ["0", "6"] } },
  );
  const invalidSchedule = await fetch(`${baseUrl}/api/hr/employee-schedules`, {
    method: "PUT",
    headers: {
      Cookie: hr.cookie,
      "Content-Type": "application/json",
      "X-CSRF-Token": hr.session.csrfToken,
    },
    body: JSON.stringify({ personId: "E-1", fixedCheckIn: "27:00", weekOffDays: ["8"] }),
  });
  assert.equal(invalidSchedule.status, 400);

  const hrList = await fetch(`${baseUrl}/api/workbooks`, { headers: { Cookie: hr.cookie } });
  assert.equal(hrList.status, 403);

  const generated = new ExcelJS.Workbook();
  const employeeSheet = generated.addWorksheet("Attendance");
  employeeSheet.getCell("A1").value = "Person ID";
  employeeSheet.getCell("B1").value = "031";
  employeeSheet.getCell("I1").value = "New roster employee";
  employeeSheet.getCell("P1").value = "Operations";
  employeeSheet.getCell("A2").value = "Check-in1";
  employeeSheet.getCell("A3").value = "Check-out1";
  employeeSheet.getCell("A4").value = "2026-11-01";
  employeeSheet.getCell("A5").value = "Status";
  employeeSheet.getCell("AG5").value = 30;
  const workbookBytes = Buffer.from(await generated.xlsx.writeBuffer());
  const upload = await fetch(`${baseUrl}/api/workbooks`, {
    method: "POST",
    headers: {
      Cookie: hr.cookie,
      "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      "X-CSRF-Token": hr.session.csrfToken,
      "X-Report-Month": "2026-11",
      "X-Employee-Count": "1",
    },
    body: workbookBytes,
  });
  assert.equal(upload.status, 201);
  const draft = await upload.json();
  assert.equal(draft.filename, "AttendanceRecord_November_2026.xlsx");
  assert.equal(draft.kind, "detailed");
  assert.equal(draft.status, "draft");
  const [draftEmployee] = extractDetailedReportEmployees(generated);
  const punch = draftEmployee.cellLocations.daily[0];
  const rejectedPunch = await fetch(`${baseUrl}/api/hr/workbooks/${draft.id}/employee-edits`, {
    method: "POST",
    headers: { Cookie: hr.cookie, "Content-Type": "application/json", "X-CSRF-Token": hr.session.csrfToken },
    body: JSON.stringify({
      personId: draftEmployee.personId,
      updatedAt: draft.updatedAt ?? null,
      changes: [{ row: punch.checkInRow, column: punch.column, text: "11:00 AM" }],
    }),
  });
  assert.equal(rejectedPunch.status, 403);
  const generatedRoster = await (await fetch(baseUrl + "/api/hr/employee-mappings", { headers: { Cookie: hr.cookie } })).json();
  const newEmployee = generatedRoster.find((item) => item.personId === "031");
  assert.equal(newEmployee.employeeName, "New roster employee");
  assert.equal(newEmployee.department, "Operations");
  assert.equal(newEmployee.wfhTrackingEnabled, true);
  assert.equal(newEmployee.externalIdentityRef, null);
  const draftPreview = await fetch(`${baseUrl}/api/hr/workbooks/${draft.id}/preview`, {
    headers: { Cookie: hr.cookie },
  });
  assert.equal(draftPreview.status, 200);
  assert.equal(
    draftPreview.headers.get("content-type"),
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  );
  assert.deepEqual(Buffer.from(await draftPreview.arrayBuffer()), workbookBytes);
  assert.equal(
    (await fetch(`${baseUrl}/api/hr/workbooks`, { headers: { Cookie: hr.cookie } })).status,
    200,
  );

  const admin = await signIn(baseUrl, "admin.test", adminPassword);
  assert.equal(admin.response.status, 200);
  assert.equal(admin.session.user.role, "admin");
  assert.equal((await fetch(`${baseUrl}/api/hr/wfh`, { headers: { Cookie: admin.cookie } })).status, 403);
  assert.equal((await fetch(`${baseUrl}/api/hr/employee-mappings`, { headers: { Cookie: admin.cookie } })).status, 403);
  const liveCameraIngestion = await fetch(`${baseUrl}/api/hr/wfh/camera-events`, {
    method: "POST",
    headers: {
      Cookie: hr.cookie,
      "Content-Type": "application/json",
      "X-CSRF-Token": hr.session.csrfToken,
    },
    body: JSON.stringify({
      personId: "P-WFH-API",
      sessionId: "LIVE-NOT-ALLOWED",
      eventAt: new Date().toISOString(),
      state: "OFF",
      source: "AUTHORIZED_DEVICE",
    }),
  });
  assert.equal(liveCameraIngestion.status, 404);
  const disabledMeetProvider = await fetch(`${baseUrl}/api/hr/wfh/settings`, {
    method: "PUT",
    headers: {
      Cookie: hr.cookie,
      "Content-Type": "application/json",
      "X-CSRF-Token": hr.session.csrfToken,
    },
    body: JSON.stringify({ configuredAttendanceProvider: "GOOGLE_MEET" }),
  });
  assert.equal(disabledMeetProvider.status, 400);
  const markNotificationRead = await fetch(
    `${baseUrl}/api/hr/wfh/notifications/${encodeURIComponent(legacyNotification.id)}`,
    {
      method: "PUT",
      headers: {
        Cookie: hr.cookie,
        "Content-Type": "application/json",
        "X-CSRF-Token": hr.session.csrfToken,
      },
      body: JSON.stringify({ isRead: true }),
    },
  );
  assert.equal(markNotificationRead.status, 200);
  assert.equal((await markNotificationRead.json()).isRead, true);
  assert.equal(
    (await fetch(`${baseUrl}/api/hr/employee-schedules`, { headers: { Cookie: admin.cookie } })).status,
    403,
  );
  const forbiddenPreview = await fetch(`${baseUrl}/api/hr/workbooks/${draft.id}/preview`, {
    headers: { Cookie: admin.cookie },
  });
  assert.equal(forbiddenPreview.status, 403);
  const listBeforePublish = await fetch(`${baseUrl}/api/workbooks`, { headers: { Cookie: admin.cookie } });
  assert.equal(listBeforePublish.status, 200);
  assert.deepEqual(await listBeforePublish.json(), []);
  assert.equal(
    (await fetch(`${baseUrl}/api/workbooks/${legacyId}/download`, { headers: { Cookie: admin.cookie } })).status,
    404,
  );
  const hiddenDraftDownload = await fetch(`${baseUrl}/api/workbooks/${draft.id}/download`, {
    headers: { Cookie: admin.cookie },
  });
  assert.equal(hiddenDraftDownload.status, 404);

  const forbiddenPublish = await fetch(`${baseUrl}/api/hr/workbooks/${draft.id}/publish`, {
    method: "POST",
    headers: { Cookie: admin.cookie, "X-CSRF-Token": admin.session.csrfToken },
  });
  assert.equal(forbiddenPublish.status, 403);

  const publishDetailed = await fetch(`${baseUrl}/api/hr/workbooks/${draft.id}/publish`, {
    method: "POST",
    headers: { Cookie: hr.cookie, "X-CSRF-Token": hr.session.csrfToken },
  });
  assert.equal(publishDetailed.status, 409);

  const editedBytes = Buffer.from("edited detailed workbook bytes");
  const edit = await fetch(`${baseUrl}/api/hr/workbooks/${draft.id}`, {
    method: "PUT",
    headers: {
      Cookie: hr.cookie,
      "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      "X-CSRF-Token": hr.session.csrfToken,
    },
    body: editedBytes,
  });
  assert.equal(edit.status, 200);
  assert.equal((await edit.json()).kind, "detailed");
  const editedPreview = await fetch(`${baseUrl}/api/hr/workbooks/${draft.id}/preview`, {
    headers: { Cookie: hr.cookie },
  });
  assert.deepEqual(Buffer.from(await editedPreview.arrayBuffer()), editedBytes);

  const simplifiedBytes = Buffer.from("simplified workbook bytes");
  const simplifiedUpload = await fetch(`${baseUrl}/api/hr/workbooks/${draft.id}/simplified`, {
    method: "POST",
    headers: {
      Cookie: hr.cookie,
      "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      "X-CSRF-Token": hr.session.csrfToken,
      "X-Employee-Count": "1",
    },
    body: simplifiedBytes,
  });
  assert.equal(simplifiedUpload.status, 201);
  const simplified = await simplifiedUpload.json();
  assert.equal(simplified.kind, "simplified");
  assert.equal(simplified.status, "draft");
  assert.equal(simplified.sourceReportId, draft.id);
  assert.equal(simplified.filename, "AttendanceRecord_Simplified_November_2026.xlsx");

  const reviewUrl = `${baseUrl}/api/hr/workbooks/${simplified.id}/month-end-review`;
  assert.equal((await fetch(reviewUrl, { headers: { Cookie: admin.cookie } })).status, 403);
  const monthEndResponse = await fetch(reviewUrl, { headers: { Cookie: hr.cookie } });
  assert.equal(monthEndResponse.status, 200);
  const monthEndReview = await monthEndResponse.json();
  assert.equal(monthEndReview.reportMonth, "2026-11");
  for (const key of ["unmatched", "openSessions", "skippedWfh", "warnings"]) {
    assert.ok(Array.isArray(monthEndReview[key]));
  }
  assert.ok(monthEndReview.warnings.some((warning) => warning.includes("source detailed workbook")));

  const listBeforeSimplifiedPublish = await fetch(`${baseUrl}/api/workbooks`, {
    headers: { Cookie: admin.cookie },
  });
  assert.deepEqual(await listBeforeSimplifiedPublish.json(), []);
  const simplifiedPublish = await fetch(`${baseUrl}/api/hr/workbooks/${simplified.id}/publish`, {
    method: "POST",
    headers: { Cookie: hr.cookie, "X-CSRF-Token": hr.session.csrfToken },
  });
  assert.equal(simplifiedPublish.status, 200);
  assert.equal((await simplifiedPublish.json()).status, "published");

  const listResponse = await fetch(`${baseUrl}/api/workbooks`, { headers: { Cookie: admin.cookie } });
  assert.equal(listResponse.status, 200);
  const records = await listResponse.json();
  assert.equal(records.length, 1);
  assert.equal(records[0].kind, "simplified");
  assert.equal(records[0].id, simplified.id);
  assert.equal(records[0].createdBy, "hr.test");
  assert.equal(records[0].reportMonth, "2026-11");

  const download = await fetch(`${baseUrl}/api/workbooks/${simplified.id}/download`, {
    headers: { Cookie: admin.cookie },
  });
  assert.equal(download.status, 200);
  assert.deepEqual(Buffer.from(await download.arrayBuffer()), simplifiedBytes);

  const forbiddenDelete = await fetch(`${baseUrl}/api/hr/workbooks/${draft.id}`, {
    method: "DELETE",
    headers: { Cookie: admin.cookie, "X-CSRF-Token": admin.session.csrfToken },
  });
  assert.equal(forbiddenDelete.status, 403);
  const deleteWithoutCsrf = await fetch(`${baseUrl}/api/hr/workbooks/${draft.id}`, {
    method: "DELETE",
    headers: { Cookie: hr.cookie },
  });
  assert.equal(deleteWithoutCsrf.status, 403);
  const deleteResponse = await fetch(`${baseUrl}/api/hr/workbooks/${draft.id}`, {
    method: "DELETE",
    headers: { Cookie: hr.cookie, "X-CSRF-Token": hr.session.csrfToken },
  });
  assert.equal(deleteResponse.status, 200);
  assert.deepEqual(await deleteResponse.json(), { ok: true });
  assert.deepEqual((await readdir(path.join(dataDirectory, "workbooks"))).sort(), [`${legacyId}.xlsx`, `${simplified.id}.xlsx`].sort());
  const remainingHrReports = await (await fetch(`${baseUrl}/api/hr/workbooks`, {
    headers: { Cookie: hr.cookie },
  })).json();
  assert.equal(remainingHrReports.length, 2);
  assert.equal(remainingHrReports.find((record) => record.id === simplified.id).status, "published");
  assert.equal(
    (await fetch(`${baseUrl}/api/workbooks/${draft.id}/download`, { headers: { Cookie: admin.cookie } })).status,
    404,
  );

  const deleteSimplified = await fetch(`${baseUrl}/api/hr/workbooks/${simplified.id}`, {
    method: "DELETE",
    headers: { Cookie: hr.cookie, "X-CSRF-Token": hr.session.csrfToken },
  });
  assert.equal(deleteSimplified.status, 200);
  assert.deepEqual((await readdir(path.join(dataDirectory, "workbooks"))).sort(), [`${legacyId}.xlsx`]);
  assert.deepEqual(
    await (await fetch(`${baseUrl}/api/workbooks`, { headers: { Cookie: admin.cookie } })).json(),
    [],
  );
  assert.equal(
    (await fetch(`${baseUrl}/api/workbooks/${simplified.id}/download`, { headers: { Cookie: admin.cookie } })).status,
    404,
  );

  const adminUpload = await fetch(`${baseUrl}/api/workbooks`, {
    method: "POST",
    headers: {
      Cookie: admin.cookie,
      "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      "X-CSRF-Token": admin.session.csrfToken,
      "X-Report-Month": "2026-11",
      "X-Employee-Count": "1",
    },
    body: workbookBytes,
  });
  assert.equal(adminUpload.status, 403);

  const logout = await fetch(`${baseUrl}/api/logout`, {
    method: "POST",
    headers: { Cookie: hr.cookie, "X-CSRF-Token": hr.session.csrfToken },
  });
  assert.equal(logout.status, 200);
  const session = await fetch(`${baseUrl}/api/session`, { headers: { Cookie: hr.cookie } });
  assert.equal((await session.json()).authenticated, false);

  const rememberedAdmin = await signIn(baseUrl, "admin.test", adminPassword, true);
  assert.equal(rememberedAdmin.response.status, 200);
  assert.match(rememberedAdmin.response.headers.get("set-cookie"), /Max-Age=2592000/);

  const previousServer = child;
  const previousServerExit = once(previousServer, "exit");
  previousServer.kill();
  await previousServerExit;
  child = startServer();
  await waitForServer(child, `${baseUrl}/api/health`).catch((error) => {
    throw new Error(`${error.message}\n${serverErrors}`);
  });
  const rememberedSession = await fetch(`${baseUrl}/api/session`, {
    headers: { Cookie: rememberedAdmin.cookie },
  });
  const rememberedState = await rememberedSession.json();
  assert.equal(rememberedState.authenticated, true);
  assert.equal(rememberedState.user.role, "admin");
  const hrAfterRestart = await signIn(baseUrl, "hr.test", hrPassword);
  assert.equal(hrAfterRestart.response.status, 200);
  assert.deepEqual(await (await fetch(meetSetupUrl, { headers: { Cookie: hrAfterRestart.cookie } })).json(), {
    meetingCode: "abc-defg-hij", hasClient: true, connected: false, staysLinked: false,
  });
  const persistedWfh = await fetch(`${baseUrl}/api/hr/wfh`, {
    headers: { Cookie: hrAfterRestart.cookie },
  });
  assert.equal(persistedWfh.status, 200);
  const persistedWfhData = await persistedWfh.json();
  assert.deepEqual(persistedWfhData.notifications, []);
  assert.equal(persistedWfhData.attendance[0].cameraOffDurationSeconds, 0);
  assert.deepEqual(JSON.parse(await readFile(attendancePath, "utf8")), legacyAttendance);
  const savedNotifications = JSON.parse(await readFile(notificationsPath, "utf8"));
  assert.deepEqual(savedNotifications.map(({ id, isRead }) => ({ id, isRead })), [
    { id: legacyNotification.id, isRead: true },
  ]);

  const meetHeaders = {
    Cookie: hrAfterRestart.cookie,
    "Content-Type": "application/json",
    "X-CSRF-Token": hrAfterRestart.session.csrfToken,
  };
  const postMeet = (endpoint, body) => fetch(baseUrl + "/api/hr/wfh/" + endpoint, {
    method: "POST", headers: meetHeaders, body: JSON.stringify(body),
  });
  assert.equal((await postMeet("meet-preview", { month: "2026-01", sample: false })).status, 409);
  const freshMeetConnect = await postMeet("meet-connect", {});
  assert.equal(freshMeetConnect.status, 200);
  const freshMeetAuthorization = new URL((await freshMeetConnect.json()).authorizationUrl);
  const persistentMeet = process.platform === "win32";
  assert.equal(freshMeetAuthorization.searchParams.get("access_type"), persistentMeet ? "offline" : null);
  const freshMeetCallback = new URL(freshMeetAuthorization.searchParams.get("redirect_uri"));
  freshMeetCallback.searchParams.set("state", freshMeetAuthorization.searchParams.get("state"));
  freshMeetCallback.searchParams.set("code", "fixture-code");
  assert.equal((await fetch(freshMeetCallback)).status, 200);
  if (persistentMeet) {
    const storedSetup = await readFile(path.join(dataDirectory, ".env.daymark-meet.json"), "utf8");
    assert.ok(JSON.parse(storedSetup).protectedRefreshToken);
    assert.ok(!storedSetup.includes("fixture-refresh-secret"));
    const connectedServer = child;
    const exited = once(connectedServer, "exit");
    connectedServer.kill();
    await exited;
    child = startServer();
    await waitForServer(child, baseUrl + "/api/health");
    const newHr = await signIn(baseUrl, "hr.test", hrPassword);
    meetHeaders.Cookie = newHr.cookie;
    meetHeaders["X-CSRF-Token"] = newHr.session.csrfToken;
    const linked = await (await fetch(meetSetupUrl, { headers: meetHeaders })).json();
    assert.equal(linked.staysLinked, true);
    assert.equal(linked.connected, true);
    assert.equal((await postMeet("meet-preview", { date: meetFixtureDate, sample: false })).status, 200);
  }
  const meeting = "abc-defg-hij";
  const sampleReview = await (await postMeet("meet-preview", { date: meetFixtureDate, meeting, sample: true })).json();
  assert.equal(sampleReview.previewId, undefined);
  assert.equal((await postMeet("meet-approve", { previewId: "sample", personIds: ["P-WFH-API"] })).status, 409);

  const reviewResponse = await postMeet("meet-preview", { date: meetFixtureDate, meeting, sample: false });
  assert.equal(reviewResponse.status, 200);
  const review = await reviewResponse.json();
  assert.equal(review.rows[0].personId, "P-WFH-API");
  assert.equal(review.rows.length, 2);
  const unmatched = review.rows.find((row) => row.personId === null);
  assert.equal(unmatched.blockedReason, null);
  assert.ok(unmatched.checkInAt);
  assert.deepEqual(JSON.parse(await readFile(attendancePath, "utf8")), legacyAttendance);
  const approval = { previewId: review.previewId, personIds: ["P-WFH-API"] };
  assert.equal((await postMeet("meet-approve", { ...approval, checkInAt: "untrusted" })).status, 400);
  assert.equal((await postMeet("meet-approve", { ...approval, personIds: ["OTHER"] })).status, 400);
  const saved = await postMeet("meet-approve", approval);
  assert.equal(saved.status, 200);
  assert.deepEqual(await saved.json(), { saved: ["P-WFH-API"], skipped: [] });
  assert.deepEqual(await (await postMeet("meet-approve", approval)).json(), {
    saved: [], skipped: [{ personId: "P-WFH-API", reason: "Attendance already exists" }],
  });
  const afterApproval = await (await fetch(baseUrl + "/api/hr/wfh", { headers: meetHeaders })).json();
  const meetRecord = afterApproval.attendance.find((item) => item.attendanceDate === meetFixtureDate);
  assert.equal(meetRecord.source, "GOOGLE_MEET");
  assert.equal(meetRecord.monitoringCoverageStatus, "NOT_MONITORED");
  assert.equal(meetRecord.cameraOffDurationSeconds, 0);
  assert.deepEqual(meetRecord.meetSessions, review.rows[0].sessions);
  assert.deepEqual(JSON.parse(await readFile(notificationsPath, "utf8")), savedNotifications);

  const savedUnmatched = await postMeet("meet-approve", { previewId: review.previewId, rowIds: [unmatched.approvalId] });
  assert.equal(savedUnmatched.status, 200);
  assert.equal((await savedUnmatched.json()).saved[0].personId, unmatched.savePersonId);
  const repeatedUnmatched = await postMeet("meet-approve", { previewId: review.previewId, rowIds: [unmatched.approvalId] });
  assert.equal((await repeatedUnmatched.json()).skipped[0].reason, "Attendance already exists");
  const monthlyResponse = await postMeet("meet-preview", { fromDate: "2026-01-12", toDate: "2026-01-31", sample: false });
  assert.equal(monthlyResponse.status, 200);
  const monthly = await monthlyResponse.json();
  const mapped = monthly.rows.filter((row) => row.personId === "P-WFH-API");
  assert.deepEqual(mapped.map(({ attendanceDate, blockedReason }) => [attendanceDate, blockedReason]), [
    ["2026-01-12", "Attendance already exists"], ["2026-01-31", null],
  ]);
  assert.equal((await postMeet("meet-approve", { previewId: monthly.previewId, rowIds: [mapped[0].approvalId] })).status, 400);
  const monthApproval = await postMeet("meet-approve", { previewId: monthly.previewId, allEligible: true });
  assert.equal(monthApproval.status, 200);
  const monthlySaved = await monthApproval.json();
  assert.deepEqual(monthlySaved.skipped, []);
  assert.equal(monthlySaved.saved.length, 2);
  assert.ok(monthlySaved.saved.some((row) => row.personId === "P-WFH-API" && row.attendanceDate === "2026-01-31"));
  assert.ok(monthlySaved.saved.some((row) => row.personId.startsWith("meet:") && row.attendanceDate === "2026-01-31"));
  const savedMonth = JSON.parse(await readFile(attendancePath, "utf8"));
  assert.equal(savedMonth.filter((record) => record.source === "GOOGLE_MEET").length, 4);
  assert.equal(savedMonth.find((record) => record.personId === unmatched.savePersonId).meetParticipantName, unmatched.meetDisplayName);

  const deleteAttendanceUrl = baseUrl + "/api/hr/wfh/attendance/" + meetRecord.id;
  assert.equal((await fetch(deleteAttendanceUrl, { method: "DELETE" })).status, 401);
  assert.equal((await fetch(deleteAttendanceUrl, {
    method: "DELETE", headers: { Cookie: meetHeaders.Cookie },
  })).status, 403);
  const removedAttendance = await fetch(deleteAttendanceUrl, { method: "DELETE", headers: meetHeaders });
  assert.equal(removedAttendance.status, 200);
  assert.deepEqual(await removedAttendance.json(), { ok: true });
  assert.equal((await fetch(deleteAttendanceUrl, { method: "DELETE", headers: meetHeaders })).status, 404);
  assert.deepEqual(JSON.parse(await readFile(attendancePath, "utf8")),
    savedMonth.filter((record) => record.id !== meetRecord.id));
  assert.equal((await postMeet("meet-approve", { previewId: monthly.previewId, rowIds: [mapped[1].approvalId] })).status, 409);

  for (let attempt = 0; attempt < 9; attempt += 1) {
    const invalidLogin = await fetch(`${baseUrl}/api/login`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ username: "unknown", password: "invalid-password" }),
    });
    assert.equal(invalidLogin.status, 401);
  }
  const limitedLogin = await fetch(`${baseUrl}/api/login`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ username: "unknown", password: "invalid-password" }),
  });
  assert.equal(limitedLogin.status, 429);
  assert.match((await limitedLogin.json()).error, /Wait 5 minutes/);
  const retryAfterSeconds = Number(limitedLogin.headers.get("retry-after"));
  assert.ok(retryAfterSeconds > 0 && retryAfterSeconds <= 300);
});
