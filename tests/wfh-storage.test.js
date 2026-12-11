import assert from "node:assert/strict";
import { mkdtemp, readFile, readdir, rm, writeFile } from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { test } from "node:test";
import {
  appendWfhSyncHistory,
  createCameraEvent,
  createEmployeeMapping,
  createWfhAttendance,
  ensureStorage,
  isConfirmedCameraOffEvent,
  listCameraEvents,
  listEmployeeMappings,
  listHrNotifications,
  listWfhAttendance,
  listWfhSyncHistory,
  publishWorkbook,
  replaceDetailedWorkbook,
  readWfhSettings,
  saveWorkbook,
  updateEmployeeMapping,
  updateHrNotification,
  updateWfhAttendance,
  upsertHrNotification,
  writeWfhSettings,
} from "../server/storage.js";

const attendanceRecord = (personId = "P-100", attendanceDate = "2026-12-09") => ({
  personId,
  attendanceDate,
  checkInAt: "2026-12-09T03:30:00.000Z",
  checkOutAt: null,
  status: "PRESENT",
  source: "AUTHORIZED_SOURCE",
  cameraOffDurationSeconds: 0,
  cameraOffIntervalRefs: [],
  monitoringCoverageStatus: "NOT_MONITORED",
});

const employeeMapping = (personId, externalIdentityRef = null) => ({
  personId,
  employeeName: "Employee Example",
  externalIdentityRef,
  wfhTrackingEnabled: true,
});

const cameraEvent = (state = "UNKNOWN") => ({
  personId: "P-100",
  sessionId: "SESSION-1",
  eventAt: "2026-12-09T03:30:00.000Z",
  state,
  source: "AUTHORIZED_SOURCE",
});

test("provides private persistent WFH storage with validated records", async (t) => {
  const dataDirectory = await mkdtemp(path.join(os.tmpdir(), "daymark-wfh-storage-"));
  const originalDataDirectory = process.env.DATA_DIR;
  process.env.DATA_DIR = dataDirectory;
  t.after(async () => {
    if (originalDataDirectory === undefined) delete process.env.DATA_DIR;
    else process.env.DATA_DIR = originalDataDirectory;
    await rm(dataDirectory, { recursive: true, force: true });
  });

  await t.test("initializes all six empty private stores and default settings", async () => {
    await ensureStorage();
    assert.deepEqual((await readdir(dataDirectory)).sort(), [
      "camera-events.json",
      "employee-mapping.json",
      "notifications.json",
      "wfh-attendance.json",
      "wfh-settings.json",
      "wfh-sync-history.json",
      "workbooks",
    ]);
    assert.deepEqual(JSON.parse(await readFile(path.join(dataDirectory, "wfh-attendance.json"), "utf8")), []);
    assert.deepEqual(JSON.parse(await readFile(path.join(dataDirectory, "employee-mapping.json"), "utf8")), []);
    assert.deepEqual(JSON.parse(await readFile(path.join(dataDirectory, "camera-events.json"), "utf8")), []);
    assert.deepEqual(JSON.parse(await readFile(path.join(dataDirectory, "notifications.json"), "utf8")), []);
    assert.deepEqual(JSON.parse(await readFile(path.join(dataDirectory, "wfh-sync-history.json"), "utf8")), []);
    assert.deepEqual(await readWfhSettings(), {
      dailyCameraOffAllowanceSeconds: 3600,
      hrCameraOffThresholdNotificationsEnabled: true,
      employeeWarningNotificationsEnabled: false,
      automaticAttendanceDeductionsEnabled: false,
      automaticSalaryDeductionsEnabled: false,
      timeZone: "Asia/Kolkata",
      configuredAttendanceProvider: "DAYMARK_MANUAL",
      monitoringConnectionStatus: "DISABLED",
      dataRetentionDays: 365,
      lastSuccessfulSynchronizationAt: null,
    });
  });

  await t.test("persists attendance creation with generated UTC timestamps", async () => {
    const created = await createWfhAttendance(attendanceRecord());
    const stored = JSON.parse(await readFile(path.join(dataDirectory, "wfh-attendance.json"), "utf8"));
    assert.equal(stored.length, 1);
    assert.equal(stored[0].id, created.id);
    assert.equal(created.personId, "P-100");
    assert.match(created.createdAt, /^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d\.\d{3}Z$/);
    assert.equal(created.createdAt, created.updatedAt);
    assert.deepEqual(await listWfhAttendance(), [created]);
  });

  await t.test("updates attendance while preserving its identity and creation time", async () => {
    const [existing] = await listWfhAttendance();
    const updated = await updateWfhAttendance(existing.id, {
      checkOutAt: "2026-12-09T12:30:00.000Z",
      status: "WFH",
      cameraOffDurationSeconds: 24,
      cameraOffIntervalRefs: ["interval-1"],
      monitoringCoverageStatus: "PARTIAL",
    });
    assert.equal(updated.id, existing.id);
    assert.equal(updated.createdAt, existing.createdAt);
    assert.equal(updated.status, "WFH");
    assert.equal(updated.cameraOffDurationSeconds, 24);
    assert.deepEqual(updated.cameraOffIntervalRefs, ["interval-1"]);
    assert.equal(updated.monitoringCoverageStatus, "PARTIAL");
    assert.equal(await updateWfhAttendance("123e4567-e89b-42d3-a456-426614174000", { status: "PRESENT" }), null);
  });

  await t.test("prevents duplicate attendance and employee identity mappings", async () => {
    await assert.rejects(createWfhAttendance(attendanceRecord()), /already exists/);
    const mapping = await createEmployeeMapping(employeeMapping("P-200", "identity-200"));
    assert.equal(mapping.personId, "P-200");
    await assert.rejects(createEmployeeMapping(employeeMapping("P-200", "identity-other")), /already mapped/);
    await assert.rejects(createEmployeeMapping(employeeMapping("P-201", "identity-200")), /already mapped/);
    await createEmployeeMapping(employeeMapping("P-201", "identity-201"));
    assert.equal((await listEmployeeMappings()).length, 2);
  });

  await t.test("rejects invalid records and settings", async () => {
    await assert.rejects(
      createWfhAttendance({ ...attendanceRecord(), attendanceDate: "2026-02-30" }),
      /valid YYYY-MM-DD/,
    );
    await assert.rejects(
      createWfhAttendance({ ...attendanceRecord("P-101", "2026-12-10"), cameraOffDurationSeconds: -1 }),
      /non-negative integer/,
    );
    await assert.rejects(
      createWfhAttendance({ ...attendanceRecord("P-101", "2026-12-10"), photo: "not allowed" }),
      /unsupported fields/,
    );
    await assert.rejects(
      createCameraEvent({ ...cameraEvent(), state: "OFFLINE" }),
      /ON, OFF, UNKNOWN/,
    );
    await assert.rejects(
      writeWfhSettings({ ...(await readWfhSettings()), timeZone: "Not/A_Timezone" }),
      /time zone is invalid/,
    );
  });

  await t.test("serializes concurrent record writes without losing updates", async () => {
    await Promise.all(Array.from({ length: 24 }, (_, index) =>
      createEmployeeMapping(employeeMapping(`P-${300 + index}`, `identity-${300 + index}`)),
    ));
    assert.equal((await listEmployeeMappings()).length, 26);
    await Promise.all(Array.from({ length: 24 }, (_, index) =>
      createWfhAttendance(attendanceRecord(`P-${300 + index}`, "2026-12-10")),
    ));
    assert.equal((await listWfhAttendance()).length, 25);
    const duplicates = await Promise.allSettled([
      createEmployeeMapping(employeeMapping("P-CONCURRENT-1", "same-identity")),
      createEmployeeMapping(employeeMapping("P-CONCURRENT-2", "same-identity")),
    ]);
    assert.equal(duplicates.filter((result) => result.status === "fulfilled").length, 1);
    assert.equal((await listEmployeeMappings()).length, 27);
  });

  await t.test("upserts one threshold notification per employee and attendance day", async () => {
    const notification = {
      personId: "P-100",
      attendanceDate: "2026-12-09",
      notificationType: "CAMERA_OFF_THRESHOLD_EXCEEDED",
      message: "Camera OFF allowance exceeded.",
    };
    const first = await upsertHrNotification(notification);
    const markedRead = await updateHrNotification(first.id, { isRead: true });
    const updated = await upsertHrNotification({ ...notification, message: "Updated confirmed duration." });
    assert.equal(updated.id, first.id);
    assert.equal(updated.createdAt, first.createdAt);
    assert.equal(updated.message, "Updated confirmed duration.");
    assert.equal(updated.isRead, true);
    assert.equal((await listHrNotifications()).length, 1);
    assert.ok(new Date(updated.updatedAt) >= new Date(markedRead.updatedAt));
  });

  await t.test("keeps UNKNOWN camera events distinct from confirmed OFF events", async () => {
    const unknown = await createCameraEvent(cameraEvent("UNKNOWN"));
    const duplicate = await createCameraEvent(cameraEvent("UNKNOWN"));
    const off = await createCameraEvent(cameraEvent("OFF"));
    assert.equal(unknown.id, duplicate.id);
    assert.equal(unknown.state, "UNKNOWN");
    assert.equal(isConfirmedCameraOffEvent(unknown), false);
    assert.equal(isConfirmedCameraOffEvent(off), true);
    assert.equal((await listCameraEvents()).length, 2);
  });

  await t.test("keeps WFH records isolated from legacy workbook storage", async () => {
    const legacyWorkbookIndex = JSON.stringify([{ id: "legacy", createdAt: "2026-12-01T00:00:00.000Z" }]);
    await writeFile(path.join(dataDirectory, "workbooks.json"), legacyWorkbookIndex);
    const history = await appendWfhSyncHistory({
      startedAt: "2026-12-09T03:30:00.000Z",
      completedAt: "2026-12-09T03:31:00.000Z",
      status: "COMPLETED",
      source: "AUTHORIZED_SOURCE",
      recordsProcessed: 2,
    });
    assert.match(history.id, /^[0-9a-f-]{36}$/i);
    assert.deepEqual(await listWfhSyncHistory(), [history]);
    assert.equal(await readFile(path.join(dataDirectory, "workbooks.json"), "utf8"), legacyWorkbookIndex);
    assert.deepEqual(await listWfhAttendance().then((records) => records.map(({ personId }) => personId)), [
      "P-100",
      ...Array.from({ length: 24 }, (_, index) => `P-${300 + index}`),
    ]);
  });

  await t.test("refuses to create private storage inside the public directory", async () => {
    const publicDataDirectory = path.join(
      path.resolve(path.dirname(fileURLToPath(import.meta.url)), ".."),
      "public",
      "wfh-storage-test",
    );
    process.env.DATA_DIR = publicDataDirectory;
    try {
      await assert.rejects(ensureStorage(), /cannot be inside the public directory/);
    } finally {
      process.env.DATA_DIR = dataDirectory;
    }
  });

  await t.test("validates employee mapping updates", async () => {
    const updated = await updateEmployeeMapping("P-200", {
      employeeName: "Updated Employee",
      wfhTrackingEnabled: false,
    });
    assert.equal(updated.employeeName, "Updated Employee");
    assert.equal(updated.wfhTrackingEnabled, false);
    assert.equal(await updateEmployeeMapping("P-MISSING", { employeeName: "Nobody" }), null);
  });

  await t.test("marks simplified drafts stale after detailed edits and blocks stale publishing", async () => {
    const detailed = await saveWorkbook(Buffer.from("synthetic detailed"), {
      kind: "detailed",
      reportMonth: "2026-04",
      employeeCount: 1,
      createdBy: "hr.test",
    });
    const simplified = await saveWorkbook(Buffer.from("synthetic simplified"), {
      kind: "simplified",
      reportMonth: "2026-04",
      employeeCount: 1,
      createdBy: "hr.test",
      sourceReportId: detailed.id,
    });
    assert.ok(await replaceDetailedWorkbook(detailed.id, "hr.test", Buffer.from("updated detailed")));
    const reports = JSON.parse(await readFile(path.join(dataDirectory, "workbooks.json"), "utf8"));
    assert.equal(reports.find((item) => item.id === simplified.id).stale, true);
    assert.equal(await publishWorkbook(simplified.id, "hr.test"), null);
  });

  await t.test("does not replace published detailed workbook records", async () => {
    const report = await saveWorkbook(Buffer.from("synthetic published"), {
      kind: "detailed",
      reportMonth: "2026-05",
      employeeCount: 1,
      createdBy: "hr.test",
    });
    const indexPath = path.join(dataDirectory, "workbooks.json");
    const reports = JSON.parse(await readFile(indexPath, "utf8"));
    reports.find((item) => item.id === report.id).status = "published";
    await writeFile(indexPath, JSON.stringify(reports));
    assert.equal(await replaceDetailedWorkbook(report.id, "hr.test", Buffer.from("must not replace")), null);
  });
});
