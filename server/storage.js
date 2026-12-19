import { reviewedFile } from "./owner-approval.js";
import { createHash, randomUUID } from "node:crypto";
import { promises as fs } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { probationEndFromJoiningDate } from "../src/paid-leaves.js";
import { normalizedMeetName } from "./google-meet-preview.js";
import { validateMeetDesktopClient } from "./meet-desktop-auth.js";

const projectDirectory = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const wfhSettingsDefaults = {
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
};
const uuidPattern = /^[0-9a-f]{8}-[0-9a-f]{4}-[1-8][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i;
const attendanceCoverageStatuses = new Set(["COMPLETE", "PARTIAL", "NOT_MONITORED", "UNKNOWN"]);
const cameraEventStates = new Set(["ON", "OFF", "UNKNOWN", "DISCONNECTED", "MONITORING_UNAVAILABLE"]);
const notificationTypes = new Set(["CAMERA_OFF_THRESHOLD_EXCEEDED", "LIVE_CAMERA_OFF_THRESHOLD_EXCEEDED"]);
const syncStatuses = new Set(["RUNNING", "COMPLETED", "FAILED"]);

function getDataDirectory() {
  if (process.env.DATA_DIR) return path.resolve(process.env.DATA_DIR);
  if (process.env.LOCALAPPDATA) {
    return path.join(process.env.LOCALAPPDATA, "DaymarkAttendance");
  }
  return path.join(os.homedir(), ".local", "share", "daymark-attendance");
}

export async function readPaidLeaveClosingBalances() {
  return readJsonFile(reviewedFile(getDataDirectory(), "paid-leave-closing-balances.json"), []);
}

export async function readPaidLeaveProbation() {
  const [mappings, overrides] = await Promise.all([
    listEmployeeMappings(),
    readJsonFile(reviewedFile(getDataDirectory(), "paid-leave-probation.json"), {}),
  ]);
  const dates = Object.fromEntries(mappings.filter((row) => row.employeeType === "probation")
    .map((row) => [row.personId, probationEndFromJoiningDate(row.joiningDate)]));
  return { ...dates, ...overrides };
}

export function savePaidLeaveProbation(personId, endDate) {
  const timestamp = typeof endDate === "string" ? Date.parse(endDate + "T00:00:00Z") : NaN;
  if (endDate !== null && (!/^\d{4}-\d{2}-\d{2}$/.test(endDate) || !Number.isFinite(timestamp) ||
      new Date(timestamp).toISOString().slice(0, 10) !== endDate)) throw new TypeError("Enter a valid probation end date.");
  return serializeWfhWrite(async () => {
    const mappings = await listEmployeeMappings();
    if (!mappings.some((row) => row.personId === personId && row.mappingStatus === "ACTIVE")) {
      throw new TypeError("The employee must be in the active roster.");
    }
    const file = reviewedFile(getDataDirectory(), "paid-leave-probation.json");
    const records = new Map(Object.entries(await readJsonFile(file, {})));
    records.set(personId, endDate);
    await writeJsonAtomically(file, Object.fromEntries(records));
  });
}

export async function readRegisteredMeetEmails() {
  const records = await readJsonFile(reviewedFile(getDataDirectory(), "registered-meet-emails.json"), []);
  return new Map(records.map(({ personId, email }) => [personId, email]));
}

export function saveRegisteredMeetEmail(personId, email) {
  if (typeof email !== "string" || email.length > 254 ||
      (email !== "" && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email))) {
    throw new TypeError("Enter a valid email address.");
  }
  return serializeWfhWrite(async () => {
    const mappings = await listEmployeeMappings();
    if (!mappings.some((row) => row.personId === personId && row.mappingStatus === "ACTIVE")) {
      throw new TypeError("Select an active roster employee.");
    }
    const emails = await readRegisteredMeetEmails();
    if (email) emails.set(personId, email);
    else emails.delete(personId);
    const records = [...emails].map(([personId, email]) => ({ personId, email }));
    await writeJsonAtomically(reviewedFile(getDataDirectory(), "registered-meet-emails.json"), records);
  });
}

export async function readCameraReceiverLogins() {
  return readJsonFile(reviewedFile(getDataDirectory(), "camera-receiver-logins.json"), {});
}

export function saveCameraReceiverLogin(personId, email) {
  email = email.trim().toLowerCase();
  if (email.length > 254 || (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email))) {
    throw new TypeError("Enter a valid Tailscale login email.");
  }
  return serializeWfhWrite(async () => {
    if (!(await listEmployeeMappings()).some((row) => row.personId === personId && row.mappingStatus === "ACTIVE")) {
      throw new TypeError("Select an active roster employee.");
    }
    const logins = new Map(Object.entries(await readCameraReceiverLogins()));
    if (email && [...logins].some(([id, login]) => id !== personId && login === email)) {
      throw new TypeError("That Tailscale login is already assigned to another employee.");
    }
    if (email) logins.set(personId, email);
    else logins.delete(personId);
    await writeJsonAtomically(reviewedFile(getDataDirectory(), "camera-receiver-logins.json"), Object.fromEntries(logins));
    return email;
  });
}

function getPaths() {
  const directory = getDataDirectory();
  return {
    directory,
    users: path.join(directory, "users.json"),
    workbooks: reviewedFile(directory, "workbooks.json"),
    sessions: path.join(directory, "sessions.json"),
    employeeSchedules: reviewedFile(directory, "employee-schedules.json"),
    retiredEmployees: reviewedFile(directory, "retired-employee-ids.json"),
    wfhAttendance: reviewedFile(directory, "wfh-attendance.json"),
    employeeMappings: reviewedFile(directory, "employee-mapping.json"),
    meetLinkReset: reviewedFile(directory, "meet-link-reset.json"),
    cameraEvents: path.join(directory, "camera-events.json"),
    cameraTeam: reviewedFile(directory, "camera-team.json"),
    notifications: path.join(directory, "notifications.json"),
    wfhSettings: reviewedFile(directory, "wfh-settings.json"),
    meetSetup: reviewedFile(directory, ".env.daymark-meet.json"),
    wfhSyncHistory: reviewedFile(directory, "wfh-sync-history.json"),
    files: reviewedFile(directory, "workbooks"),
  };
}

function pathIsWithin(parent, candidate) {
  const relativePath = path.relative(parent, candidate);
  return relativePath === "" || (!relativePath.startsWith(`..${path.sep}`) && relativePath !== ".." && !path.isAbsolute(relativePath));
}

function assertPrivateDataDirectory(directory) {
  for (const publicDirectory of [
    path.join(projectDirectory, "public"),
    path.join(projectDirectory, "dist"),
  ]) {
    if (pathIsWithin(publicDirectory, directory)) {
      throw new Error("Private data storage cannot be inside the public directory or frontend distribution.");
    }
  }
}

let storageInitializationQueue = Promise.resolve();

export function ensureStorage() {
  const operation = storageInitializationQueue.then(async () => {
    const paths = getPaths();
    assertPrivateDataDirectory(paths.directory);
    await fs.mkdir(paths.files, { recursive: true, mode: 0o700 });
    const initialFiles = [
      [paths.wfhAttendance, []],
      [paths.employeeMappings, []],
      [paths.cameraEvents, []],
      [paths.notifications, []],
      [paths.wfhSettings, wfhSettingsDefaults],
      [paths.wfhSyncHistory, []],
    ];
    for (const [filePath, value] of initialFiles) {
      try {
        await fs.access(filePath);
      } catch (error) {
        if (error.code !== "ENOENT") throw error;
        await writeJsonAtomically(filePath, value);
      }
      await fs.chmod(filePath, 0o600);
    }
  });
  storageInitializationQueue = operation.catch(() => undefined);
  return operation;
}

async function readJsonFile(filePath, fallback) {
  try {
    return JSON.parse(await fs.readFile(filePath, "utf8"));
  } catch (error) {
    if (error.code === "ENOENT") return fallback;
    throw new Error(`Could not read the private data file ${path.basename(filePath)}.`);
  }
}

async function writeJsonAtomically(filePath, value) {
  const temporaryPath = `${filePath}.${randomUUID()}.tmp`;
  try {
    await fs.writeFile(temporaryPath, `${JSON.stringify(value, null, 2)}\n`, {
      encoding: "utf8",
      flag: "wx",
      mode: 0o600,
    });
    for (let attempt = 0; ; attempt += 1) {
      try {
        await fs.rename(temporaryPath, filePath);
        break;
      } catch (error) {
        if (!["EPERM", "EACCES", "EBUSY"].includes(error.code) || attempt >= 5) throw error;
        await new Promise((resolve) => setTimeout(resolve, 10 * (attempt + 1)));
      }
    }
  } catch (error) {
    await fs.rm(temporaryPath, { force: true });
    throw error;
  }
}

function assertObject(value, label) {
  if (!value || typeof value !== "object" || Array.isArray(value)) {
    throw new TypeError(`${label} must be an object.`);
  }
}

function assertKeys(value, requiredKeys, optionalKeys, label) {
  assertObject(value, label);
  const allowed = new Set([...requiredKeys, ...optionalKeys]);
  if (
    requiredKeys.some((key) => !Object.hasOwn(value, key)) ||
    Object.keys(value).some((key) => !allowed.has(key))
  ) {
    throw new TypeError(`${label} contains missing or unsupported fields.`);
  }
}

function validatedText(value, label, maximumLength, pattern = null) {
  if (
    typeof value !== "string" ||
    value.trim() !== value ||
    value.length === 0 ||
    value.length > maximumLength ||
    /[\u0000-\u001f\u007f]/.test(value) ||
    (pattern && !pattern.test(value))
  ) {
    throw new TypeError(`${label} is invalid.`);
  }
  return value;
}

function validatedAttendanceDate(value) {
  if (
    typeof value !== "string" ||
    !/^\d{4}-\d{2}-\d{2}$/.test(value) ||
    Number.isNaN(Date.parse(`${value}T00:00:00.000Z`)) ||
    new Date(`${value}T00:00:00.000Z`).toISOString().slice(0, 10) !== value
  ) {
    throw new TypeError("The WFH attendance date must be a valid YYYY-MM-DD date in Asia/Kolkata.");
  }
  return value;
}

function validatedUtcTimestamp(value, label) {
  if (
    typeof value !== "string" ||
    !/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}Z$/.test(value) ||
    Number.isNaN(Date.parse(value)) ||
    new Date(value).toISOString() !== value
  ) {
    throw new TypeError(`${label} must be a UTC ISO timestamp.`);
  }
  return value;
}

function validatedUuid(value, label) {
  if (typeof value !== "string" || !uuidPattern.test(value)) {
    throw new TypeError(`${label} is invalid.`);
  }
  return value;
}

function validatedNonNegativeInteger(value, label) {
  if (!Number.isSafeInteger(value) || value < 0) {
    throw new TypeError(`${label} must be a non-negative integer.`);
  }
  return value;
}

function validateAttendanceInput(value) {
  const requiredKeys = [
    "personId",
    "attendanceDate",
    "checkInAt",
    "checkOutAt",
    "status",
    "source",
    "cameraOffDurationSeconds",
    "cameraOffIntervalRefs",
    "monitoringCoverageStatus",
  ];
  assertKeys(value, requiredKeys, ["remarks", "meetSessions"], "The WFH attendance record");
  const personId = validatedText(value.personId, "The WFH person ID", 128);
  const attendanceDate = validatedAttendanceDate(value.attendanceDate);
  const checkInAt = value.checkInAt === null
    ? null
    : validatedUtcTimestamp(value.checkInAt, "The check-in timestamp");
  const checkOutAt = value.checkOutAt === null
    ? null
    : validatedUtcTimestamp(value.checkOutAt, "The check-out timestamp");
  if (checkOutAt && (!checkInAt || checkOutAt < checkInAt)) {
    throw new TypeError("The check-out timestamp cannot precede check-in.");
  }
  if (!Array.isArray(value.cameraOffIntervalRefs) || value.cameraOffIntervalRefs.some(
    (reference) => typeof reference !== "string" || reference.length === 0 || reference.length > 128 ||
      /[\u0000-\u001f\u007f]/.test(reference),
  )) {
    throw new TypeError("The camera OFF interval references are invalid.");
  }
  if (new Set(value.cameraOffIntervalRefs).size !== value.cameraOffIntervalRefs.length) {
    throw new TypeError("The camera OFF interval references must be unique.");
  }
  if (!attendanceCoverageStatuses.has(value.monitoringCoverageStatus)) {
    throw new TypeError("The monitoring coverage status is invalid.");
  }
  let meetSessions;
  if (value.meetSessions !== undefined) {
    if (value.source !== "GOOGLE_MEET" || !Array.isArray(value.meetSessions) ||
        !value.meetSessions.length || value.meetSessions.length > 1000) {
      throw new TypeError("The saved Meet sessions are invalid.");
    }
    meetSessions = value.meetSessions.map((session) => {
      assertKeys(session, ["checkInAt", "checkOutAt"], [], "The Meet session");
      const checkInAt = validatedUtcTimestamp(session.checkInAt, "The Meet join timestamp");
      const checkOutAt = validatedUtcTimestamp(session.checkOutAt, "The Meet leave timestamp");
      if (checkOutAt < checkInAt) throw new TypeError("The Meet leave timestamp cannot precede its join.");
      return { checkInAt, checkOutAt };
    });
  }
  return {
    personId,
    attendanceDate,
    checkInAt,
    checkOutAt,
    status: validatedText(value.status, "The attendance status", 32, /^[A-Z][A-Z0-9_-]*$/),
    source: validatedText(value.source, "The attendance source", 64, /^[A-Za-z0-9][A-Za-z0-9._:-]*$/),
    cameraOffDurationSeconds: validatedNonNegativeInteger(
      value.cameraOffDurationSeconds,
      "The camera OFF duration",
    ),
    cameraOffIntervalRefs: [...value.cameraOffIntervalRefs],
    monitoringCoverageStatus: value.monitoringCoverageStatus,
    ...(meetSessions && { meetSessions }),
    remarks: value.remarks == null || value.remarks === ""
      ? ""
      : validatedText(value.remarks, "The attendance remarks", 2000),
  };
}

function validateStoredAttendance(value) {
  assertKeys(
    value,
    [
      "id", "personId", "attendanceDate", "checkInAt", "checkOutAt", "status", "source",
      "cameraOffDurationSeconds", "cameraOffIntervalRefs", "monitoringCoverageStatus",
      "createdAt", "updatedAt",
    ],
    ["remarks", "auditHistory", "meetSessions", "meetParticipantName"],
    "The stored WFH attendance record",
  );
  const fields = validateAttendanceInput({
    personId: value.personId,
    attendanceDate: value.attendanceDate,
    checkInAt: value.checkInAt,
    checkOutAt: value.checkOutAt,
    status: value.status,
    source: value.source,
    cameraOffDurationSeconds: value.cameraOffDurationSeconds,
    cameraOffIntervalRefs: value.cameraOffIntervalRefs,
    monitoringCoverageStatus: value.monitoringCoverageStatus,
    remarks: value.remarks ?? "",
    meetSessions: value.meetSessions,
  });
  const auditHistory = value.auditHistory ?? [];
  if (!Array.isArray(auditHistory) || auditHistory.some((entry) =>
    !entry || typeof entry !== "object" || typeof entry.changedBy !== "string" ||
    typeof entry.reason !== "string" || !entry.changedAt || !entry.changes ||
    typeof entry.changes !== "object" || Array.isArray(entry.changes)
  )) {
    throw new TypeError("The WFH attendance audit history is invalid.");
  }
  return {
    id: validatedUuid(value.id, "The WFH attendance record ID"),
    ...fields,
    ...(value.meetParticipantName !== undefined && {
      meetParticipantName: validatedText(value.meetParticipantName, "The Meet participant name", 2000),
    }),
    auditHistory,
    createdAt: validatedUtcTimestamp(value.createdAt, "The record creation timestamp"),
    updatedAt: validatedUtcTimestamp(value.updatedAt, "The record update timestamp"),
  };
}

function validateMappingInput(value) {
  assertKeys(
    value,
    ["personId", "employeeName", "wfhTrackingEnabled"],
    ["externalIdentityRef", "department", "mappingStatus", "joiningDate", "employeeType"],
    "The employee mapping",
  );
  const externalIdentityRef = value.externalIdentityRef ?? null;
  const profile = {};
  if (value.joiningDate !== undefined || value.employeeType !== undefined) {
    if (!["permanent", "probation"].includes(value.employeeType)) throw new TypeError("Select an employee type.");
    if (value.employeeType === "probation" || value.joiningDate !== "") probationEndFromJoiningDate(value.joiningDate);
    Object.assign(profile, { joiningDate: value.joiningDate, employeeType: value.employeeType });
  }
  return {
    ...profile,
    personId: validatedText(value.personId, "The employee person ID", 128),
    employeeName: validatedText(value.employeeName, "The employee name", 160),
    externalIdentityRef: externalIdentityRef === null
      ? null
      : validatedText(externalIdentityRef, "The external identity reference", 256),
    department: value.department == null || value.department === ""
      ? null
      : validatedText(value.department, "The employee department", 128),
    mappingStatus: value.mappingStatus ?? "ACTIVE",
    wfhTrackingEnabled: value.wfhTrackingEnabled,
  };
}

function validateStoredMapping(value) {
  assertKeys(
    value,
    [
      "personId", "employeeName", "externalIdentityRef", "wfhTrackingEnabled", "createdAt", "updatedAt",
    ],
    ["department", "mappingStatus", "joiningDate", "employeeType", "verifiedMeetDisplayName", "workEmailPending"],
    "The stored employee mapping",
  );
  const fields = validateMappingInput({
    personId: value.personId,
    employeeName: value.employeeName,
    externalIdentityRef: value.externalIdentityRef,
    department: value.department,
    mappingStatus: value.mappingStatus,
    joiningDate: value.joiningDate,
    employeeType: value.employeeType,
    wfhTrackingEnabled: value.wfhTrackingEnabled,
  });
  if (
    typeof fields.wfhTrackingEnabled !== "boolean" ||
    !["ACTIVE", "INACTIVE"].includes(fields.mappingStatus)
  ) {
    throw new TypeError("The WFH tracking setting must be a boolean.");
  }
  return {
    ...fields,
    ...(value.workEmailPending === true && { workEmailPending: true }),
    ...(fields.externalIdentityRef && value.verifiedMeetDisplayName && {
      verifiedMeetDisplayName: validatedText(value.verifiedMeetDisplayName, "The confirmed Meet display name", 160),
    }),
    createdAt: validatedUtcTimestamp(value.createdAt, "The mapping creation timestamp"),
    updatedAt: validatedUtcTimestamp(value.updatedAt, "The mapping update timestamp"),
  };
}

function validateCameraEventInput(value) {
  assertKeys(
    value,
    ["personId", "sessionId", "eventAt", "state", "source"],
    [],
    "The camera event",
  );
  if (!cameraEventStates.has(value.state)) {
    throw new TypeError("The camera event state must be ON, OFF, UNKNOWN, DISCONNECTED, or MONITORING_UNAVAILABLE.");
  }
  return {
    personId: validatedText(value.personId, "The camera event person ID", 128),
    sessionId: validatedText(value.sessionId, "The camera event session ID", 128),
    eventAt: validatedUtcTimestamp(value.eventAt, "The camera event timestamp"),
    state: value.state,
    source: validatedText(value.source, "The camera event source", 64, /^[A-Za-z0-9][A-Za-z0-9._:-]*$/),
  };
}

function validateStoredCameraEvent(value) {
  assertKeys(
    value,
    ["id", "personId", "sessionId", "eventAt", "state", "source", "createdAt"],
    [],
    "The stored camera event",
  );
  return {
    id: validatedUuid(value.id, "The camera event ID"),
    ...validateCameraEventInput({
      personId: value.personId,
      sessionId: value.sessionId,
      eventAt: value.eventAt,
      state: value.state,
      source: value.source,
    }),
    createdAt: validatedUtcTimestamp(value.createdAt, "The camera event creation timestamp"),
  };
}

function validateNotificationInput(value) {
  assertKeys(
    value,
    ["personId", "attendanceDate", "notificationType", "message"],
    ["employeeName", "allowedDurationSeconds", "actualDurationSeconds", "excessDurationSeconds", "thresholdCrossedAt"],
    "The HR notification",
  );
  if (!notificationTypes.has(value.notificationType)) {
    throw new TypeError("The HR notification type is invalid.");
  }
  return {
    personId: validatedText(value.personId, "The notification person ID", 128),
    attendanceDate: validatedAttendanceDate(value.attendanceDate),
    notificationType: value.notificationType,
    message: validatedText(value.message, "The notification message", 1000),
    employeeName: value.employeeName == null
      ? "Unknown employee"
      : validatedText(value.employeeName, "The notification employee name", 160),
    allowedDurationSeconds: validatedNonNegativeInteger(value.allowedDurationSeconds ?? 3600, "The allowed camera OFF duration"),
    actualDurationSeconds: validatedNonNegativeInteger(value.actualDurationSeconds ?? 0, "The actual camera OFF duration"),
    excessDurationSeconds: validatedNonNegativeInteger(value.excessDurationSeconds ?? 0, "The excess camera OFF duration"),
    thresholdCrossedAt: value.thresholdCrossedAt == null
      ? null
      : validatedUtcTimestamp(value.thresholdCrossedAt, "The threshold crossing timestamp"),
  };
}

function validateStoredNotification(value) {
  assertKeys(
    value,
    [
      "id", "personId", "attendanceDate", "notificationType", "message", "createdAt", "updatedAt", "isRead",
    ],
    ["employeeName", "allowedDurationSeconds", "actualDurationSeconds", "excessDurationSeconds", "thresholdCrossedAt"],
    "The stored HR notification",
  );
  const fields = validateNotificationInput({
    personId: value.personId,
    attendanceDate: value.attendanceDate,
    notificationType: value.notificationType,
    message: value.message,
    employeeName: value.employeeName,
    allowedDurationSeconds: value.allowedDurationSeconds,
    actualDurationSeconds: value.actualDurationSeconds,
    excessDurationSeconds: value.excessDurationSeconds,
    thresholdCrossedAt: value.thresholdCrossedAt,
  });
  if (typeof value.isRead !== "boolean") {
    throw new TypeError("The HR notification read status must be a boolean.");
  }
  return {
    id: validatedUuid(value.id, "The notification ID"),
    ...fields,
    createdAt: validatedUtcTimestamp(value.createdAt, "The notification creation timestamp"),
    updatedAt: validatedUtcTimestamp(value.updatedAt, "The notification update timestamp"),
    isRead: value.isRead,
  };
}

function validateSettings(value) {
  const keys = Object.keys(wfhSettingsDefaults);
  assertKeys(value, keys.slice(0, 6), keys.slice(6), "The WFH settings");
  const settings = { ...wfhSettingsDefaults, ...value };
  if (
    !Number.isSafeInteger(settings.dailyCameraOffAllowanceSeconds) ||
    settings.dailyCameraOffAllowanceSeconds < 0 ||
    keys.slice(1, 5).some((key) => typeof settings[key] !== "boolean") ||
    typeof settings.timeZone !== "string" ||
    !["DAYMARK_MANUAL", "MOCK"].includes(settings.configuredAttendanceProvider) ||
    !["DISABLED", "AVAILABLE", "UNAVAILABLE"].includes(settings.monitoringConnectionStatus) ||
    !Number.isSafeInteger(settings.dataRetentionDays) ||
    settings.dataRetentionDays < 1 ||
    settings.dataRetentionDays > 3650
  ) {
    throw new TypeError("The WFH settings are invalid.");
  }
  try {
    new Intl.DateTimeFormat("en-US", { timeZone: settings.timeZone });
  } catch {
    throw new TypeError("The WFH time zone is invalid.");
  }
  if (settings.lastSuccessfulSynchronizationAt !== null) {
    validatedUtcTimestamp(settings.lastSuccessfulSynchronizationAt, "The last synchronization timestamp");
  }
  return settings;
}

function validateSyncHistoryInput(value) {
  assertKeys(
    value,
    ["startedAt", "completedAt", "status", "source", "recordsProcessed"],
    [],
    "The WFH sync history record",
  );
  if (!syncStatuses.has(value.status)) {
    throw new TypeError("The WFH sync history status is invalid.");
  }
  const startedAt = validatedUtcTimestamp(value.startedAt, "The sync start timestamp");
  const completedAt = value.completedAt === null
    ? null
    : validatedUtcTimestamp(value.completedAt, "The sync completion timestamp");
  if ((value.status === "RUNNING") !== (completedAt === null) || (completedAt && completedAt < startedAt)) {
    throw new TypeError("The WFH sync history timestamps do not match its status.");
  }
  return {
    startedAt,
    completedAt,
    status: value.status,
    source: validatedText(value.source, "The sync source", 64, /^[A-Za-z0-9][A-Za-z0-9._:-]*$/),
    recordsProcessed: validatedNonNegativeInteger(value.recordsProcessed, "The processed record count"),
  };
}

function validateStoredSyncHistory(value) {
  assertKeys(value, ["id", "startedAt", "completedAt", "status", "source", "recordsProcessed"], [], "The stored WFH sync history record");
  return {
    id: validatedUuid(value.id, "The sync history ID"),
    ...validateSyncHistoryInput({
      startedAt: value.startedAt,
      completedAt: value.completedAt,
      status: value.status,
      source: value.source,
      recordsProcessed: value.recordsProcessed,
    }),
  };
}

async function readWfhCollection(filePath, validateRecord, label) {
  const records = await readJsonFile(filePath, []);
  if (!Array.isArray(records)) throw new Error(`The private ${label} store is invalid.`);
  return records.map(validateRecord);
}

let wfhWriteQueue = Promise.resolve();

function serializeWfhWrite(operation) {
  const result = wfhWriteQueue.then(operation);
  wfhWriteQueue = result.catch(() => undefined);
  return result;
}

export async function listWfhAttendance() {
  await ensureStorage();
  return readWfhCollection(getPaths().wfhAttendance, validateStoredAttendance, "WFH attendance");
}

export async function createWfhAttendance(record) {
  const fields = validateAttendanceInput(record);
  if (!fields.checkInAt) {
    throw new TypeError("A new WFH attendance record must include a check-in timestamp.");
  }
  await ensureStorage();
  return serializeWfhWrite(async () => {
    const paths = getPaths();
    const records = await readWfhCollection(paths.wfhAttendance, validateStoredAttendance, "WFH attendance");
    if (records.some((item) =>
      item.personId === fields.personId &&
      item.attendanceDate === fields.attendanceDate &&
      (item.source === "MOCK_SIMULATED") === (fields.source === "MOCK_SIMULATED")
    )) {
      throw new Error("A WFH attendance record already exists for this employee and date.");
    }
    const now = new Date().toISOString();
    const created = validateStoredAttendance({ id: randomUUID(), ...fields, createdAt: now, updatedAt: now });
    await writeJsonAtomically(paths.wfhAttendance, [...records, created]);
    return created;
  });
}

export function meetAttendancePersonId(row) {
  return row.personId ?? "meet:" + createHash("sha256").update(row.googleUser).digest("hex");
}

export async function saveApprovedMeetAttendance(approvedRows, { mergeSessions = false } = {}) {
  await ensureStorage();
  return serializeWfhWrite(async () => {
    const paths = getPaths();
    const [records, mappings] = await Promise.all([
      readWfhCollection(paths.wfhAttendance, validateStoredAttendance, "WFH attendance"),
      readWfhCollection(paths.employeeMappings, validateStoredMapping, "employee mapping"),
    ]);
    const existing = new Map(records.filter((item) =>
      item.source !== "MOCK_SIMULATED"
    ).map((item) => [item.personId + ":" + item.attendanceDate, item]));
    const created = [];
    const updated = [];
    const skipped = [];
    const now = new Date().toISOString();
    const retired = new Set(await readRetiredEmployeeIds());
    for (const row of approvedRows) {
      const personId = meetAttendancePersonId(row);
      const key = personId + ":" + row.attendanceDate;
      const mapping = mappings.find((item) => !retired.has(row.personId) && item.personId === row.personId &&
        item.externalIdentityRef === row.googleUser && item.mappingStatus === "ACTIVE" && item.wfhTrackingEnabled);
      const mappingChanged = Boolean(row.personId && !mapping);
      const current = existing.get(key);
      if (!mappingChanged && mergeSessions && current?.source === "GOOGLE_MEET" &&
          !current.auditHistory.length && row.checkInAt && row.checkOutAt) {
        const priorSessions = current.meetSessions ?? [current];
        const sessions = [...new Map([...priorSessions, ...row.sessions].map(({ checkInAt, checkOutAt }) =>
          [checkInAt + ":" + checkOutAt, { checkInAt, checkOutAt }],
        )).values()].sort((a, b) => a.checkInAt.localeCompare(b.checkInAt));
        if (sessions.length > priorSessions.length && sessions.length <= 1000) {
          const record = validateStoredAttendance({
            ...current,
            checkInAt: sessions[0].checkInAt,
            checkOutAt: sessions.map((session) => session.checkOutAt).sort().at(-1),
            meetSessions: sessions,
            updatedAt: now,
          });
          records[records.indexOf(current)] = record;
          existing.set(key, record);
          updated.push(record);
        }
        continue;
      }
      if (mappingChanged || current || !row.checkInAt || !row.checkOutAt) {
        skipped.push({
          personId,
          attendanceDate: row.attendanceDate,
          reason: mappingChanged ? "Employee mapping changed" : existing.has(key)
            ? "Attendance already exists" : "A Meet session is still open",
        });
        continue;
      }
      const record = validateStoredAttendance({
        id: randomUUID(),
        personId,
        ...(!row.personId && { meetParticipantName: (row.meetDisplayName || "Name unavailable").slice(0, 2000) }),
        attendanceDate: row.attendanceDate,
        checkInAt: row.checkInAt,
        checkOutAt: row.checkOutAt,
        status: "WFH",
        source: "GOOGLE_MEET",
        meetSessions: row.sessions,
        cameraOffDurationSeconds: 0,
        cameraOffIntervalRefs: [],
        monitoringCoverageStatus: "NOT_MONITORED",
        createdAt: now,
        updatedAt: now,
      });
      existing.set(key, record);
      created.push(record);
    }
    if (created.length || updated.length) await writeJsonAtomically(paths.wfhAttendance, [...records, ...created]);
    return { saved: [...created, ...updated].map(({ personId, attendanceDate }) => ({ personId, attendanceDate })), skipped };
  });
}

export async function deleteWfhAttendance(id) {
  validatedUuid(id, "The WFH attendance record ID");
  await ensureStorage();
  return serializeWfhWrite(async () => {
    const { wfhAttendance } = getPaths();
    const records = await readWfhCollection(wfhAttendance, validateStoredAttendance, "WFH attendance");
    const remaining = records.filter((record) => record.id !== id);
    if (remaining.length === records.length) return false;
    await writeJsonAtomically(wfhAttendance, remaining);
    return true;
  });
}

export async function updateWfhAttendance(id, changes, audit = null) {
  validatedUuid(id, "The WFH attendance record ID");
  assertKeys(
    changes,
    [],
    [
      "attendanceDate", "checkInAt", "checkOutAt", "status", "source", "cameraOffDurationSeconds",
      "cameraOffIntervalRefs", "monitoringCoverageStatus", "remarks",
    ],
    "The WFH attendance update",
  );
  if (audit !== null) {
    assertKeys(audit, ["changedBy", "reason"], [], "The WFH attendance audit entry");
    validatedText(audit.changedBy, "The correction username", 64);
    validatedText(audit.reason, "The correction reason", 500);
  }
  await ensureStorage();
  return serializeWfhWrite(async () => {
    const paths = getPaths();
    const records = await readWfhCollection(paths.wfhAttendance, validateStoredAttendance, "WFH attendance");
    const index = records.findIndex((item) => item.id === id);
    if (index < 0) return null;
    const current = records[index];
    const updated = validateStoredAttendance({
      ...current,
      ...validateAttendanceInput({
        personId: current.personId,
        attendanceDate: Object.hasOwn(changes, "attendanceDate") ? changes.attendanceDate : current.attendanceDate,
        checkInAt: Object.hasOwn(changes, "checkInAt") ? changes.checkInAt : current.checkInAt,
        checkOutAt: Object.hasOwn(changes, "checkOutAt") ? changes.checkOutAt : current.checkOutAt,
        status: Object.hasOwn(changes, "status") ? changes.status : current.status,
        source: Object.hasOwn(changes, "source") ? changes.source : current.source,
        cameraOffDurationSeconds: Object.hasOwn(changes, "cameraOffDurationSeconds")
          ? changes.cameraOffDurationSeconds
          : current.cameraOffDurationSeconds,
        cameraOffIntervalRefs: Object.hasOwn(changes, "cameraOffIntervalRefs")
          ? changes.cameraOffIntervalRefs
          : current.cameraOffIntervalRefs,
        monitoringCoverageStatus: Object.hasOwn(changes, "monitoringCoverageStatus")
          ? changes.monitoringCoverageStatus
          : current.monitoringCoverageStatus,
        remarks: Object.hasOwn(changes, "remarks") ? changes.remarks : current.remarks,
      }),
      auditHistory: audit
        ? [...current.auditHistory, {
          changedAt: new Date().toISOString(),
          changedBy: audit.changedBy,
          reason: audit.reason,
          changes: Object.fromEntries(Object.entries(changes).map(([key, value]) => [
            key,
            { from: current[key], to: value },
          ])),
        }]
        : current.auditHistory,
      updatedAt: new Date().toISOString(),
    });
    if (records.some((item, itemIndex) =>
      itemIndex !== index &&
      item.personId === updated.personId &&
      item.attendanceDate === updated.attendanceDate &&
      (item.source === "MOCK_SIMULATED") === (updated.source === "MOCK_SIMULATED")
    )) {
      throw new Error("A WFH attendance record already exists for this employee and date.");
    }
    records[index] = updated;
    await writeJsonAtomically(paths.wfhAttendance, records);
    return updated;
  });
}

export async function listEmployeeMappings() {
  await ensureStorage();
  const retired = new Set(await readRetiredEmployeeIds());
  const rows = await readWfhCollection(getPaths().employeeMappings, validateStoredMapping, "employee mapping");
  return rows.filter((row) => !retired.has(row.personId));
}

export async function readRetiredEmployeeIds() {
  const paths = getPaths();
  assertPrivateDataDirectory(paths.directory);
  const ids = await readJsonFile(paths.retiredEmployees, []);
  if (!Array.isArray(ids) || ids.some((id) => typeof id !== "string" || !id)) {
    throw new Error("The retired employee list is invalid.");
  }
  return ids;
}

export async function removeEmployeeFromRoster(personId) {
  const id = validatedText(personId, "Person ID", 128);
  await ensureStorage();
  return serializeWfhWrite(async () => {
    const retired = await readRetiredEmployeeIds();
    if (retired.includes(id)) return true;
    const mappings = await readWfhCollection(getPaths().employeeMappings, validateStoredMapping, "employee mapping");
    if (!mappings.some((row) => row.personId === id)) return false;
    await writeJsonAtomically(getPaths().retiredEmployees, [...retired, id]);
    return true;
  });
}

// Run with the Daymark server stopped so other writers cannot restore deleted records.
export async function purgeRetiredEmployeeRecords(personIds) {
  await ensureStorage();
  const paths = getPaths();
  const ids = new Set(personIds.map((id) => validatedText(id, "Person ID", 128)));
  if (!ids.size) throw new TypeError("Provide at least one Person ID.");
  const retired = new Set([...await readRetiredEmployeeIds(), ...ids]);
  const changes = [];
  const schedules = await readEmployeeSchedules();
  const remainingSchedules = Object.fromEntries(Object.entries(schedules).filter(([id]) => !ids.has(id)));
  changes.push({ key: "employeeSchedules", rows: remainingSchedules, removed: Object.keys(schedules).length - Object.keys(remainingSchedules).length });
  for (const key of ["employeeMappings", "wfhAttendance", "cameraEvents", "cameraTeam", "notifications"]) {
    const rows = await readJsonFile(paths[key], []);
    if (!Array.isArray(rows)) throw new Error("The employee record store is invalid: " + key);
    const remaining = rows.filter((row) => !ids.has(row.personId));
    changes.push({ key, rows: remaining, removed: rows.length - remaining.length });
  }
  await writeJsonAtomically(paths.retiredEmployees, [...retired]);
  for (const { key, rows, removed } of changes) {
    if (removed) await writeJsonAtomically(paths[key], rows);
  }
  return Object.fromEntries(changes.map(({ key, removed }) => [key, removed]));
}

export async function enableWfhRoster(directory) {
  await ensureStorage();
  return serializeWfhWrite(async () => {
    const file = getPaths().employeeMappings;
    const retired = new Set(await readRetiredEmployeeIds());
    const original = await readWfhCollection(file, validateStoredMapping, "employee mapping");
    const records = original.filter((record) => !retired.has(record.personId));
    const byPersonId = new Map(records.map((record) => [record.personId, record]));
    const now = new Date().toISOString();
    let changed = original.length !== records.length;
    for (const record of records) {
      if (record.mappingStatus !== "ACTIVE" || !record.wfhTrackingEnabled) {
        record.mappingStatus = "ACTIVE";
        record.wfhTrackingEnabled = true;
        record.updatedAt = now;
        changed = true;
      }
    }
    for (const employee of directory) {
      if (!employee.employeeName || retired.has(employee.personId) || byPersonId.has(employee.personId) ||
          employee.personId.length > 128 || employee.employeeName.length > 160) continue;
      const record = validateStoredMapping({
        personId: employee.personId, employeeName: employee.employeeName,
        department: employee.department?.slice(0, 128), externalIdentityRef: null,
        mappingStatus: "ACTIVE", wfhTrackingEnabled: true, createdAt: now, updatedAt: now,
      });
      records.push(record);
      byPersonId.set(record.personId, record);
      changed = true;
    }
    if (changed) await writeJsonAtomically(file, records);
    return records;
  });
}

export async function createEmployeeMapping(mapping) {
  const fields = validateMappingInput(mapping);
  if (typeof fields.wfhTrackingEnabled !== "boolean") {
    throw new TypeError("The WFH tracking setting must be a boolean.");
  }
  await ensureStorage();
  return serializeWfhWrite(async () => {
    const paths = getPaths();
    const records = await readWfhCollection(paths.employeeMappings, validateStoredMapping, "employee mapping");
    if ((await readRetiredEmployeeIds()).includes(fields.personId)) {
      throw new TypeError("This Person ID belongs to a removed employee.");
    }
    if (records.some((item) =>
      item.personId === fields.personId ||
      (fields.externalIdentityRef !== null && item.externalIdentityRef === fields.externalIdentityRef)
    )) {
      throw new Error("The employee person ID or external identity reference is already mapped.");
    }
    const now = new Date().toISOString();
    const created = validateStoredMapping({ ...fields, createdAt: now, updatedAt: now });
    await writeJsonAtomically(paths.employeeMappings, [...records, created]);
    return created;
  });
}

export async function resetMeetRosterLinks() {
  await ensureStorage();
  return serializeWfhWrite(async () => {
    const paths = getPaths();
    const mappings = await readWfhCollection(paths.employeeMappings, validateStoredMapping, "employee mapping");
    const resetAt = new Date().toISOString();
    const linked = mappings.filter((row) => row.externalIdentityRef !== null);
    if (linked.length) {
      const backup = path.join(paths.directory, "meet-link-backup-" + randomUUID() + ".json");
      await writeJsonAtomically(backup, linked.map(({ personId, externalIdentityRef }) => ({ personId, externalIdentityRef })));
    }
    await writeJsonAtomically(paths.meetLinkReset, { resetAt });
    for (const row of linked) {
      row.externalIdentityRef = null;
      delete row.verifiedMeetDisplayName;
      row.updatedAt = resetAt;
    }
    if (linked.length) await writeJsonAtomically(paths.employeeMappings, mappings);
    return { cleared: linked.length, rosterCount: mappings.length, resetAt };
  });
}

export async function linkMeetAccountsByName(observations) {
  await ensureStorage();
  return serializeWfhWrite(async () => {
    const file = getPaths().employeeMappings;
    const mappings = await readWfhCollection(file, validateStoredMapping, "employee mapping");
    const retired = new Set(await readRetiredEmployeeIds());
    const active = mappings.filter((row) =>
      row.mappingStatus === "ACTIVE" && row.wfhTrackingEnabled && !retired.has(row.personId));
    const rosterByName = Map.groupBy(active, (row) => normalizedMeetName(row.employeeName));
    const claimed = new Set(mappings.map((row) => row.externalIdentityRef).filter(Boolean));
    const reset = await readJsonFile(getPaths().meetLinkReset, null);
    const resetAt = reset ? Date.parse(reset.resetAt) : null;
    if (reset && !Number.isFinite(resetAt)) throw new Error("The Meet linking reset timestamp is invalid.");
    const namesByAccount = new Map();
    const accountsByName = new Map();
    for (const { user, displayName, checkInAt } of observations) {
      if (resetAt !== null && !(Date.parse(checkInAt) >= resetAt)) continue;
      if (typeof user !== "string" || !/^users\/[0-9]+$/.test(user)) continue;
      const name = normalizedMeetName(displayName);
      if (!namesByAccount.has(user)) namesByAccount.set(user, new Set());
      namesByAccount.get(user).add(name);
      if (!accountsByName.has(name)) accountsByName.set(name, new Set());
      accountsByName.get(name).add(user);
    }
    let linkedCount = 0;
    const now = new Date().toISOString();
    for (const [name, accounts] of accountsByName) {
      const roster = rosterByName.get(name);
      if (!name || roster?.length !== 1 || accounts.size !== 1) continue;
      const [user] = accounts;
      const [employee] = roster;
      if (employee.externalIdentityRef || claimed.has(user) || namesByAccount.get(user).size !== 1) continue;
      employee.externalIdentityRef = user;
      employee.updatedAt = now;
      claimed.add(user);
      linkedCount += 1;
    }
    if (linkedCount) await writeJsonAtomically(file, mappings);
    return { mappings, linkedCount };
  });
}

export async function importVerifiedMeetRoster(roster) {
  if (!Array.isArray(roster) || roster.length === 0) throw new TypeError("Provide a nonempty verified employee roster.");
  const entries = roster.map((entry) => {
    if (typeof entry?.externalIdentityRef !== "string" || !/^users\/[0-9]+$/.test(entry.externalIdentityRef)) {
      throw new TypeError("Each employee needs a verified Google Meet ID in users/<number> format.");
    }
    return validateMappingInput({ ...entry, wfhTrackingEnabled: true });
  });
  if (new Set(entries.map((entry) => entry.personId)).size !== entries.length ||
      new Set(entries.map((entry) => entry.externalIdentityRef)).size !== entries.length) {
    throw new TypeError("The roster contains duplicate Person IDs or Google Meet IDs.");
  }
  await ensureStorage();
  return serializeWfhWrite(async () => {
    const file = getPaths().employeeMappings;
    const records = await readWfhCollection(file, validateStoredMapping, "employee mapping");
    const now = new Date().toISOString();
    let added = 0;
    let linked = 0;
    for (const entry of entries) {
      const current = records.find((record) => record.personId === entry.personId);
      if (records.some((record) => record.personId !== entry.personId && record.externalIdentityRef === entry.externalIdentityRef)
        || (current?.externalIdentityRef && current.externalIdentityRef !== entry.externalIdentityRef)) {
        throw new TypeError("The roster conflicts with an existing mapping for Person ID " + entry.personId + ".");
      }
      if (!current) {
        records.push(validateStoredMapping({ ...entry, createdAt: now, updatedAt: now }));
        added += 1;
      } else if (!current.externalIdentityRef) {
        current.externalIdentityRef = entry.externalIdentityRef;
        current.updatedAt = now;
        linked += 1;
      }
    }
    if (added || linked) await writeJsonAtomically(file, records);
    return { added, linked, unchanged: entries.length - added - linked };
  });
}

export async function updateEmployeeMapping(personId, changes) {
  validatedText(personId, "The employee person ID", 128);
  assertKeys(
    changes,
    [],
    ["employeeName", "externalIdentityRef", "department", "wfhTrackingEnabled", "mappingStatus", "joiningDate", "employeeType", "verifiedMeetDisplayName", "workEmailPending"],
    "The employee mapping update",
  );
  if (Object.hasOwn(changes, "workEmailPending") && typeof changes.workEmailPending !== "boolean") {
    throw new TypeError("Choose whether the employee is waiting for a work email.");
  }
  await ensureStorage();
  return serializeWfhWrite(async () => {
    const paths = getPaths();
    const records = await readWfhCollection(paths.employeeMappings, validateStoredMapping, "employee mapping");
    const index = records.findIndex((item) => item.personId === personId);
    if (index < 0 || (await readRetiredEmployeeIds()).includes(personId)) return null;
    const current = records[index];
    const updated = validateStoredMapping({
      ...current,
      ...validateMappingInput({
        personId,
        joiningDate: changes.joiningDate ?? current.joiningDate,
        employeeType: changes.employeeType ?? current.employeeType,
        employeeName: Object.hasOwn(changes, "employeeName") ? changes.employeeName : current.employeeName,
        externalIdentityRef: Object.hasOwn(changes, "externalIdentityRef")
          ? changes.externalIdentityRef
          : current.externalIdentityRef,
        department: Object.hasOwn(changes, "department") ? changes.department : current.department,
        wfhTrackingEnabled: Object.hasOwn(changes, "wfhTrackingEnabled")
          ? changes.wfhTrackingEnabled
          : current.wfhTrackingEnabled,
        mappingStatus: Object.hasOwn(changes, "mappingStatus") ? changes.mappingStatus : current.mappingStatus,
      }),
      workEmailPending: changes.workEmailPending ?? current.workEmailPending,
      verifiedMeetDisplayName: changes.verifiedMeetDisplayName ??
        (Object.hasOwn(changes, "externalIdentityRef") && changes.externalIdentityRef !== current.externalIdentityRef
          ? undefined : current.verifiedMeetDisplayName),
      updatedAt: new Date().toISOString(),
    });
    if (records.some((item, itemIndex) =>
      itemIndex !== index &&
      updated.externalIdentityRef !== null &&
      item.externalIdentityRef === updated.externalIdentityRef
    )) {
      throw new Error("The external identity reference is already mapped.");
    }
    records[index] = updated;
    await writeJsonAtomically(paths.employeeMappings, records);
    if (Object.hasOwn(changes, "employeeType") || Object.hasOwn(changes, "joiningDate")) {
      const file = reviewedFile(paths.directory, "paid-leave-probation.json");
      const overrides = await readJsonFile(file, {});
      if (Object.hasOwn(overrides, personId)) {
        delete overrides[personId];
        await writeJsonAtomically(file, overrides);
      }
    }
    return updated;
  });
}

export async function listCameraEvents() {
  await ensureStorage();
  return readWfhCollection(getPaths().cameraEvents, validateStoredCameraEvent, "camera event");
}

export async function createCameraEvent(event) {
  const fields = validateCameraEventInput(event);
  await ensureStorage();
  return serializeWfhWrite(async () => {
    const paths = getPaths();
    const records = await readWfhCollection(paths.cameraEvents, validateStoredCameraEvent, "camera event");
    const duplicate = records.find((item) =>
      item.personId === fields.personId &&
      item.sessionId === fields.sessionId &&
      item.eventAt === fields.eventAt &&
      item.state === fields.state &&
      item.source === fields.source
    );
    if (duplicate) return duplicate;
    const created = validateStoredCameraEvent({
      id: randomUUID(),
      ...fields,
      createdAt: new Date().toISOString(),
    });
    await writeJsonAtomically(paths.cameraEvents, [...records, created]);
    return created;
  });
}

export function isConfirmedCameraOffEvent(event) {
  return event?.state === "OFF";
}

export function parseMeetCode(value) {
  if (typeof value !== "string") return null;
  return /^(?:https:\/\/meet\.google\.com\/)?([a-z]{3}-[a-z]{4}-[a-z]{3})(?:[/?#].*)?$/.exec(value.trim().toLowerCase())?.[1] ?? null;
}

async function readMeetSetupFile(filePath) {
  const value = await readJsonFile(filePath, null);
  if (value === null) return null;
  assertKeys(value, ["meetingCode", "clientId", "clientSecret"], ["protectedRefreshToken"], "The saved Meet setup");
  if (!value.meetingCode || parseMeetCode(value.meetingCode) !== value.meetingCode) {
    throw new TypeError("The saved Meet meeting code is invalid.");
  }
  validateMeetDesktopClient(value.clientId, value.clientSecret);
  if (value.protectedRefreshToken !== undefined && (typeof value.protectedRefreshToken !== "string" ||
      !/^[A-Za-z0-9+/=]{1,16384}$/.test(value.protectedRefreshToken))) {
    throw new TypeError("The saved Google Meet authorization is invalid.");
  }
  return value;
}

export async function readMeetSetup() {
  const paths = getPaths();
  assertPrivateDataDirectory(paths.directory);
  return readMeetSetupFile(paths.meetSetup);
}

export async function saveMeetSetup({ meeting, clientId, clientSecret }) {
  const meetingCode = parseMeetCode(meeting);
  if (!meetingCode) throw new TypeError("Enter the recurring Google Meet link or meeting code.");
  const replacingClient = clientId !== undefined || clientSecret !== undefined;
  if (replacingClient) validateMeetDesktopClient(clientId, clientSecret);

  await ensureStorage();
  return serializeWfhWrite(async () => {
    const { meetSetup: filePath } = getPaths();
    const current = replacingClient ? null : await readMeetSetupFile(filePath);
    if (!replacingClient && !current) throw new TypeError("Choose your Google Desktop client JSON file.");
    const client = replacingClient ? { clientId, clientSecret } : current;
    await writeJsonAtomically(filePath, { ...client, meetingCode });
    return { meetingCode, hasClient: true };
  });
}

export async function updateMeetAuthorization(expected, protectedRefreshToken) {
  await ensureStorage();
  return serializeWfhWrite(async () => {
    const { meetSetup: file } = getPaths();
    const current = await readMeetSetupFile(file);
    if (!current || current.clientId !== expected.clientId || current.clientSecret !== expected.clientSecret ||
      current.protectedRefreshToken !== expected.protectedRefreshToken) return false;
    if (protectedRefreshToken === undefined) delete current.protectedRefreshToken;
    else current.protectedRefreshToken = protectedRefreshToken;
    await writeJsonAtomically(file, current);
    return true;
  });
}

export async function readWfhSettings() {
  await ensureStorage();
  return validateSettings(await readJsonFile(getPaths().wfhSettings, wfhSettingsDefaults));
}

export async function writeWfhSettings(settings) {
  const validated = validateSettings(settings);
  await ensureStorage();
  return serializeWfhWrite(async () => {
    await writeJsonAtomically(getPaths().wfhSettings, validated);
    return validated;
  });
}

export async function listHrNotifications() {
  await ensureStorage();
  return readWfhCollection(getPaths().notifications, validateStoredNotification, "HR notification");
}

export async function upsertHrNotification(notification) {
  const fields = validateNotificationInput(notification);
  await ensureStorage();
  return serializeWfhWrite(async () => {
    const paths = getPaths();
    const records = await readWfhCollection(paths.notifications, validateStoredNotification, "HR notification");
    const existingIndex = records.findIndex((item) =>
      item.personId === fields.personId &&
      item.attendanceDate === fields.attendanceDate &&
      item.notificationType === fields.notificationType
    );
    const now = new Date().toISOString();
    if (existingIndex >= 0) {
      const updated = validateStoredNotification({
        ...records[existingIndex],
        ...fields,
        thresholdCrossedAt: records[existingIndex].thresholdCrossedAt ?? fields.thresholdCrossedAt,
        updatedAt: now,
      });
      records[existingIndex] = updated;
      await writeJsonAtomically(paths.notifications, records);
      return updated;
    }
    const created = validateStoredNotification({
      id: randomUUID(),
      ...fields,
      createdAt: now,
      updatedAt: now,
      isRead: false,
    });
    await writeJsonAtomically(paths.notifications, [...records, created]);
    return created;
  });
}

export async function updateHrNotification(id, changes) {
  validatedUuid(id, "The notification ID");
  assertKeys(changes, [], ["message", "isRead"], "The HR notification update");
  await ensureStorage();
  return serializeWfhWrite(async () => {
    const paths = getPaths();
    const records = await readWfhCollection(paths.notifications, validateStoredNotification, "HR notification");
    const index = records.findIndex((item) => item.id === id);
    if (index < 0) return null;
    const updated = validateStoredNotification({
      ...records[index],
      ...changes,
      updatedAt: new Date().toISOString(),
    });
    records[index] = updated;
    await writeJsonAtomically(paths.notifications, records);
    return updated;
  });
}

export async function listWfhSyncHistory() {
  await ensureStorage();
  return readWfhCollection(getPaths().wfhSyncHistory, validateStoredSyncHistory, "WFH sync history");
}

export async function appendWfhSyncHistory(record) {
  const fields = validateSyncHistoryInput(record);
  await ensureStorage();
  return serializeWfhWrite(async () => {
    const paths = getPaths();
    const records = await readWfhCollection(paths.wfhSyncHistory, validateStoredSyncHistory, "WFH sync history");
    const created = validateStoredSyncHistory({ id: randomUUID(), ...fields });
    await writeJsonAtomically(paths.wfhSyncHistory, [...records, created]);
    return created;
  });
}

export async function readUsers() {
  const paths = getPaths();
  const users = await readJsonFile(paths.users, []);
  if (!Array.isArray(users) || users.length > 3) {
    throw new Error("The private user store is invalid. Stop the server and rerun account setup.");
  }
  for (const user of users) {
    if (
      !user ||
      typeof user.username !== "string" ||
      !["hr", "admin", "owner"].includes(user.role) ||
      typeof user.passwordHash !== "string"
    ) {
      throw new Error("The private user store contains an invalid account record.");
    }
  }
  if (
    new Set(users.map((user) => user.role)).size !== users.length ||
    new Set(users.map((user) => user.username)).size !== users.length
  ) {
    throw new Error("The private user store must have unique usernames and roles.");
  }
  return users;
}

export async function writeUsers(users) {
  const paths = getPaths();
  await ensureStorage();
  await writeJsonAtomically(paths.users, users);
}

export async function readSessions() {
  const paths = getPaths();
  const sessions = await readJsonFile(paths.sessions, []);
  if (!Array.isArray(sessions)) {
    throw new Error("The private session store is invalid.");
  }
  for (const session of sessions) {
    if (
      !session ||
      typeof session.key !== "string" ||
      !/^[0-9a-f]{64}$/.test(session.key) ||
      typeof session.username !== "string" ||
      !["hr", "admin", "owner"].includes(session.role) ||
      typeof session.csrfToken !== "string" ||
      !Number.isFinite(session.expiresAt)
    ) {
      throw new Error("The private session store contains an invalid session record.");
    }
  }
  return sessions;
}

export async function writeSessions(sessions) {
  const operation = sessionWriteQueue.then(async () => {
    const paths = getPaths();
    await ensureStorage();
    await writeJsonAtomically(paths.sessions, sessions);
  });
  sessionWriteQueue = operation.catch(() => undefined);
  return operation;
}

let sessionWriteQueue = Promise.resolve();

export async function readEmployeeSchedules() {
  const paths = getPaths();
  const schedules = await readJsonFile(paths.employeeSchedules, {});
  if (!schedules || typeof schedules !== "object" || Array.isArray(schedules)) {
    throw new Error("The private employee schedule store is invalid.");
  }
  for (const [personId, schedule] of Object.entries(schedules)) {
    if (
      !personId ||
      !schedule ||
      typeof schedule.fixedCheckIn !== "string" ||
      !/^(?:[01]\d|2[0-3]):[0-5]\d$/.test(schedule.fixedCheckIn) ||
      !Array.isArray(schedule.weekOffDays) ||
      schedule.weekOffDays.some((day) => !["0", "1", "2", "3", "4", "5", "6"].includes(day))
    ) {
      throw new Error("The private employee schedule store contains an invalid schedule.");
    }
  }
  return schedules;
}

let employeeScheduleWriteQueue = Promise.resolve();

export function writeEmployeeSchedule(personId, schedule) {
  const operation = employeeScheduleWriteQueue.then(async () => {
    const paths = getPaths();
    await ensureStorage();
    const schedules = await readEmployeeSchedules();
    if ((await readRetiredEmployeeIds()).includes(personId)) throw new TypeError("This employee is no longer in the attendance roster.");
    schedules[personId] = schedule;
    await writeJsonAtomically(paths.employeeSchedules, schedules);
  });
  employeeScheduleWriteQueue = operation.catch(() => undefined);
  return operation;
}

export async function listWorkbooks() {
  const paths = getPaths();
  const records = await readJsonFile(paths.workbooks, []);
  if (!Array.isArray(records)) {
    throw new Error("The private workbook index is invalid.");
  }
  return records.sort((left, right) => right.createdAt.localeCompare(left.createdAt));
}

let writeQueue = Promise.resolve();

function reportFilename(reportMonth, kind) {
  const [yearText, monthText] = reportMonth.split("-");
  const year = Number(yearText);
  const month = Number(monthText);
  const monthName = new Intl.DateTimeFormat("en-US", { month: "long", timeZone: "UTC" })
    .format(new Date(Date.UTC(year, month - 1, 1)));
  const prefix = kind === "simplified" ? "AttendanceRecord_Simplified" : "AttendanceRecord";
  return `${prefix}_${monthName}_${year}.xlsx`;
}

export function saveWorkbook(buffer, metadata) {
  const operation = writeQueue.then(async () => {
    const paths = getPaths();
    await ensureStorage();
    const id = randomUUID();
    const storedFileName = `${id}.xlsx`;
    const filePath = path.join(paths.files, storedFileName);
    const record = {
      id,
      filename: reportFilename(metadata.reportMonth, metadata.kind),
      kind: metadata.kind === "simplified" ? "simplified" : "detailed",
      reportMonth: metadata.reportMonth,
      employeeCount: metadata.employeeCount,
      createdAt: new Date().toISOString(),
      createdBy: metadata.createdBy,
      status: "draft",
      stale: false,
      publishedAt: null,
      storedFileName,
    };
    if (metadata.sourceReportId) record.sourceReportId = metadata.sourceReportId;

    await fs.writeFile(filePath, buffer, { flag: "wx", mode: 0o600 });
    try {
      const records = await listWorkbooks();
      await writeJsonAtomically(paths.workbooks, [record, ...records]);
    } catch (error) {
      await fs.rm(filePath, { force: true });
      throw error;
    }
    return record;
  });
  writeQueue = operation.catch(() => undefined);
  return operation;
}

export function replaceDetailedWorkbook(id, username, buffer, expectedBuffer) {
  const operation = writeQueue.then(async () => {
    const paths = getPaths();
    const records = await listWorkbooks();
    const record = records.find((item) =>
      item.id === id &&
      item.createdBy === username &&
      (item.status === "draft" || (expectedBuffer && item.status === undefined)) &&
      (item.kind === undefined || item.kind === "detailed"),
    );
    if (!record || record.storedFileName !== `${id}.xlsx`) return null;

    const filePath = path.join(paths.files, record.storedFileName);
    if (expectedBuffer && !(await fs.readFile(filePath)).equals(expectedBuffer)) return null;
    const temporaryPath = path.join(paths.files, `${id}.${randomUUID()}.tmp`);
    const backupPath = path.join(paths.files, `${id}.${randomUUID()}.bak`);
    await fs.writeFile(temporaryPath, buffer, { flag: "wx", mode: 0o600 });
    let originalMoved = false;
    try {
      await fs.rename(filePath, backupPath);
      originalMoved = true;
      await fs.rename(temporaryPath, filePath);
      record.updatedAt = new Date().toISOString();
      for (const related of records) {
        if (
          related.kind === "simplified" &&
          related.sourceReportId === id &&
          related.status === "draft"
        ) {
          related.stale = true;
        }
      }
      await writeJsonAtomically(paths.workbooks, records);
    } catch (error) {
      if (originalMoved) {
        await fs.rm(filePath, { force: true });
        try {
          await fs.rename(backupPath, filePath);
        } catch (rollbackError) {
          throw new AggregateError([error, rollbackError], "The edited report could not be saved or restored.");
        }
      }
      await fs.rm(temporaryPath, { force: true });
      throw error;
    }
    await fs.rm(backupPath);
    return record;
  });
  writeQueue = operation.catch(() => undefined);
  return operation;
}

export function publishWorkbook(id, username) {
  const operation = writeQueue.then(async () => {
    const paths = getPaths();
    const records = await listWorkbooks();
    const record = records.find((item) =>
      item.id === id &&
      item.createdBy === username &&
      item.kind === "simplified",
    );
    if (!record || record.stale === true) return null;
    if (record.status === "draft") {
      record.status = "published";
      record.publishedAt = new Date().toISOString();
      await writeJsonAtomically(paths.workbooks, records);
    }
    return record;
  });
  writeQueue = operation.catch(() => undefined);
  return operation;
}

export function deleteWorkbook(id, username) {
  const operation = writeQueue.then(async () => {
    const paths = getPaths();
    const records = await listWorkbooks();
    const record = records.find((item) => item.id === id && item.createdBy === username);
    if (!record) return false;
    if (record.storedFileName !== `${id}.xlsx`) {
      throw new Error("The workbook record points to an invalid private file.");
    }

    const filePath = path.join(paths.files, record.storedFileName);
    const deletedFilePath = path.join(paths.files, `${id}.${randomUUID()}.deleted`);
    await fs.rename(filePath, deletedFilePath);
    try {
      await writeJsonAtomically(paths.workbooks, records.filter((item) => item.id !== id));
    } catch (error) {
      try {
        await fs.rename(deletedFilePath, filePath);
      } catch (rollbackError) {
        throw new AggregateError([error, rollbackError], "The report could not be deleted or restored.");
      }
      throw error;
    }

    try {
      await fs.rm(deletedFilePath);
    } catch (error) {
      try {
        await writeJsonAtomically(paths.workbooks, records);
        await fs.rename(deletedFilePath, filePath);
      } catch (rollbackError) {
        throw new AggregateError([error, rollbackError], "The report could not be deleted or restored.");
      }
      throw new Error("The report could not be deleted; it has been restored.", { cause: error });
    }
    return true;
  });
  writeQueue = operation.catch(() => undefined);
  return operation;
}

export async function readWorkbook(id) {
  const paths = getPaths();
  const records = await listWorkbooks();
  const record = records.find((item) => item.id === id);
  if (!record || record.storedFileName !== `${id}.xlsx`) return null;

  try {
    return { record, buffer: await fs.readFile(path.join(paths.files, record.storedFileName)) };
  } catch (error) {
    if (error.code === "ENOENT") {
      throw new Error("The workbook file is missing from private storage.");
    }
    throw error;
  }
}

export async function readCameraTeam() {
  const paths = getPaths();
  assertPrivateDataDirectory(paths.directory);
  const records = await readJsonFile(paths.cameraTeam, []);
  if (!Array.isArray(records)) throw new Error("The private camera enrollment store is invalid.");
  return records;
}

let cameraTeamWriteQueue = Promise.resolve();

export function updateCameraTeam(change, saveNotifications) {
  const result = cameraTeamWriteQueue.then(async () => {
    await ensureStorage();
    const records = await readCameraTeam();
    const before = JSON.stringify(records);
    const value = change(records);
    const file = getPaths().cameraTeam;
    if (JSON.stringify(records) !== before) await writeJsonAtomically(file, records);
    if (saveNotifications && value?.alerts?.length) {
      await saveNotifications(value, records);
      await writeJsonAtomically(file, records);
    }
    return value;
  });
  cameraTeamWriteQueue = result.catch(() => undefined);
  return result;
}
