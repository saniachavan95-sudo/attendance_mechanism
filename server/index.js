import { extractDetailedReportEmployees } from "../src/reports.js";
import { recalculateWorkingDayTotals } from "../src/attendance.js";
import { pilotReceiverRequest, addPilotCameraTotals, addPilotCameraStatus } from "./camera-receiver-pilot.js";
import { applyWfhWorkbookSync, previewWfhWorkbookSync } from "../src/wfh-sync.js";
import { applyWorkbookPaidLeaveBalances } from "../src/workbook-paid-leave.js";
import { Readable } from "node:stream";
import { pipeline } from "node:stream/promises";
import { createApprovalReview } from "./owner-approval.js";
import { createViewerPairing } from "./viewer-sync.js";
import dotenv from "dotenv";
import { APPROVED_HALF_DAY, probationEndFromJoiningDate } from "../src/paid-leaves.js";
import { randomBytes } from "node:crypto";
import { promises as fs } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import cookieParser from "cookie-parser";
import express from "express";
import { rateLimit } from "express-rate-limit";
import helmet from "helmet";
import ExcelJS from "exceljs";
import { hashPassword, hashSessionToken, verifyPassword } from "./passwords.js";
import { closeMeetConnection, connectMeetDesktop, hasSavedMeetAuthorization, meetAccessToken, refreshSavedMeetAccess } from "./meet-desktop-auth.js";
import { previewGoogleMeetAttendance, missingCameraDataReason } from "./google-meet-preview.js";
import { acceptCameraHeartbeat, cameraPilotSnapshot, isLocalCameraRequest, readCameraPilotNotification, startCameraPilot, stopCameraPilot } from "./camera-pilot.js";
import { cameraOffTotalsForMeetRows, cameraTeamStatus, enrollCamera, issueCameraCode, revokeCamera, teamCameraHeartbeat } from "./camera-team.js";
import { getAttendanceProvider } from "./wfh-providers.js";
import {
  appendWfhSyncHistory,
  createEmployeeMapping,
  createWfhAttendance,
  deleteWorkbook,
  deleteWfhAttendance,
  ensureStorage,
  enableWfhRoster,
  listEmployeeMappings,
  linkMeetAccountsByName,
  listWorkbooks,
  listWfhAttendance,
  listWfhSyncHistory,
  publishWorkbook,
  parseMeetCode,
  readMeetSetup,
  readRegisteredMeetEmails,
  readCameraReceiverLogins,
  saveCameraReceiverLogin,
  saveRegisteredMeetEmail,
  readPaidLeaveClosingBalances,
  readPaidLeaveProbation,
  savePaidLeaveProbation,
  readRetiredEmployeeIds,
  removeEmployeeFromRoster,
  readWfhSettings,
  readEmployeeSchedules,
  readSessions,
  readWorkbook,
  readUsers,
  replaceDetailedWorkbook,
  saveWorkbook,
  saveApprovedMeetAttendance,
  meetAttendancePersonId,
  saveMeetSetup,
  updateEmployeeMapping,
  updateMeetAuthorization,
  updateHrNotification,
  updateWfhAttendance,
  writeWfhSettings,
  writeEmployeeSchedule,
  writeSessions,
} from "./storage.js";

dotenv.config();
if (process.env.NODE_ENV !== "production" && process.env.DAYMARK_PILOT_KEY_FILE && !process.env.DAYMARK_PILOT_KEY) {
  const key = (await fs.readFile(process.env.DAYMARK_PILOT_KEY_FILE, "utf8")).trim();
  if (!/^[0-9a-f]{64}$/.test(key)) throw new Error("The HTTPS camera pilot key file is invalid.");
  process.env.DAYMARK_PILOT_KEY = key;
}

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const projectDirectory = path.resolve(__dirname, "..");
const app = express();
const viewerMode = process.env.DAYMARK_VIEWER === "1";
const viewerBase = "https://reebootz.taile41167.ts.net:8443/viewer-sync";
const dataDirectory = path.resolve(process.env.DATA_DIR ||
  path.join(process.env.LOCALAPPDATA || path.join(os.homedir(), ".local", "share"),
    process.env.LOCALAPPDATA ? "DaymarkAttendance" : "daymark-attendance"));
const viewerPairing = createViewerPairing(dataDirectory);
const ownerApproval = createApprovalReview(dataDirectory);
const port = Number(process.env.PORT || 3001);
const production = process.env.NODE_ENV === "production";
const hostedPortal = production && process.env.DAYMARK_HOSTED === "1" && !viewerMode;
const host = process.env.HOST || (production ? "0.0.0.0" : "127.0.0.1");
const secureCookies = production && process.env.COOKIE_SECURE !== "false";
const sessionCookieName = "daymark_session";
const sessionLifetimeMs = 8 * 60 * 60 * 1000;
const rememberedSessionLifetimeMs = 30 * 24 * 60 * 60 * 1000;
const workbookMimeType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const workbookIdPattern = /^[0-9a-f]{8}-[0-9a-f]{4}-[1-8][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i;
const sessions = new Map();
let ownerConfigured = false;
const meetPreviews = new Map();
const dummyPasswordHash = await hashPassword(randomBytes(32).toString("base64"));
const asyncRoute = (handler) => (req, res, next) => Promise.resolve(handler(req, res, next)).catch(next);

async function persistRememberedSessions() {
  const records = [...sessions.entries()]
    .filter(([, session]) => session.rememberMe && session.expiresAt > Date.now())
    .map(([key, session]) => ({ key, ...session }));
  await writeSessions(records);
}

if (process.env.TRUST_PROXY === "1") app.set("trust proxy", 1);
app.disable("x-powered-by");
app.use(helmet());
app.use(cookieParser());
app.post("/api/hr/workbooks/:id/sync-wfh", express.json({ limit: "150kb" }));
app.use(express.json({ limit: "10kb" }));

const loginRateLimit = rateLimit({
  windowMs: 5 * 60 * 1000,
  limit: 10,
  standardHeaders: "draft-8",
  legacyHeaders: false,
  message: { error: "Too many sign-in attempts. Wait 5 minutes and try again." },
});

function getSession(req) {
  if (req.pairedSession) return req.pairedSession;
  const token = req.cookies[sessionCookieName];
  if (!token) return null;
  const key = hashSessionToken(token);
  const session = sessions.get(key);
  if (!session) return null;
  if (session.expiresAt <= Date.now()) {
    sessions.delete(key);
    closeMeetConnection(key);
    return null;
  }
  return { ...session, key };
}

function requireAuthentication(req, res, next) {
  const session = getSession(req);
  if (!session) return res.status(401).json({ error: "Sign in to continue." });
  req.session = session;
  next();
}

function requireRole(role) {
  return (req, res, next) => {
    if (req.session.role !== role && !(role === "hr" && req.session.role === "owner")) {
      return res.status(403).json({ error: "You do not have permission to access this resource." });
    }
    next();
  };
}

function isLocalMeetRequest(req) {
  return ["127.0.0.1", "::1", "::ffff:127.0.0.1"].includes(req.socket.remoteAddress) &&
    ["localhost", "127.0.0.1", "[::1]"].includes(req.hostname);
}

function requireLocalMeetSetup(req, res, next) {
  if (!isLocalMeetRequest(req)) {
    return res.status(403).json({ error: "Open Daymark on localhost to set up Google Meet." });
  }
  next();
}

function requireCsrfToken(req, res, next) {
  if (req.pairedSession) return next();
  const token = req.get("x-csrf-token");
  if (!token || token !== req.session.csrfToken) {
    return res.status(403).json({ error: "The security token is missing or expired. Refresh the page and sign in again." });
  }
  next();
}

function setSessionCookie(res, token) {
  const session = sessions.get(hashSessionToken(token));
  res.cookie(sessionCookieName, token, {
    httpOnly: true,
    secure: secureCookies,
    sameSite: "strict",
    maxAge: session?.rememberMe ? rememberedSessionLifetimeMs : sessionLifetimeMs,
    path: "/",
  });
}

function sessionResponse(session) {
  return {
    authenticated: true,
    hostedPortal,
    viewerMode,
    canManage: session.role === "owner" || (session.role === "hr" && !ownerConfigured && !viewerMode),
    csrfToken: session.csrfToken,
    user: {
      username: session.username,
      role: session.role,
    },
  };
}

function canSyncWfh(record) {
  return record.kind !== "simplified" && (record.status === "draft" || record.status === undefined);
}

function workbookResponse(record) {
  return {
    id: record.id,
    filename: record.filename,
    kind: record.kind ?? "detailed",
    sourceReportId: record.sourceReportId ?? null,
    reportMonth: record.reportMonth,
    employeeCount: record.employeeCount,
    createdAt: record.createdAt,
    updatedAt: record.updatedAt ?? null,
    createdBy: record.createdBy,
    status: record.status ?? "published",
    stale: record.stale === true,
    canSyncWfh: canSyncWfh(record),
    publishedAt: record.publishedAt ?? (record.status === "draft" ? null : record.createdAt),
  };
}

function isPublished(record) {
  return record.status === "published" || record.status === undefined;
}

function isPublishedSimplified(record) {
  return record.kind === "simplified" && isPublished(record);
}

function containsOnlyKeys(value, allowedKeys) {
  return value !== null &&
    typeof value === "object" &&
    !Array.isArray(value) &&
    Object.keys(value).every((key) => allowedKeys.includes(key));
}

async function readWorkbookEmployees(buffer) {
  const workbook = new ExcelJS.Workbook();
  try {
    await workbook.xlsx.load(buffer);
  } catch {
    return []; // An unreadable report cannot contribute employees to the directory.
  }
  const sheet = workbook.worksheets[0];
  if (!sheet) return [];
  const employees = [];
  for (let row = 1; row <= sheet.rowCount; row += 1) {
    if (String(sheet.getCell(row, 1).value ?? "").trim().toLowerCase() !== "person id") continue;
    const personId = String(sheet.getCell(row, 2).text || sheet.getCell(row, 2).value || "").trim();
    if (!personId) continue;
    employees.push({
      personId,
      employeeName: sheet.getCell(row, 9).text.trim(),
      department: sheet.getCell(row, 16).text.trim(),
      reportAvailable: true,
    });
  }
  return employees;
}

async function hrEmployeeDirectory(username) {
  const [schedules, records, retiredIds] = await Promise.all([readEmployeeSchedules(), listWorkbooks(), readRetiredEmployeeIds()]);
  const retired = new Set(retiredIds);
  const directory = new Map(Object.keys(schedules).filter((id) => !retired.has(id)).map((personId) => [
    personId,
    { personId, employeeName: "", department: "", scheduleAvailable: true },
  ]));
  const reports = records.filter((record) =>
    (ownerConfigured || record.createdBy === username) &&
    (record.kind === undefined || record.kind === "detailed"),
  );
  for (const record of reports) {
    const stored = await readWorkbook(record.id);
    if (!stored) continue;
    for (const employee of await readWorkbookEmployees(stored.buffer)) {
      if (retired.has(employee.personId)) continue;
      const current = directory.get(employee.personId);
      directory.set(employee.personId, {
        ...current, ...employee,
        employeeName: employee.employeeName || current?.employeeName || "",
        department: employee.department || current?.department || "",
      });
    }
  }
  return [...directory.values()].sort((a, b) => a.personId.localeCompare(b.personId));
}

const hrReadPaths = new Set([
  "/api/hr/wfh", "/api/hr/wfh/meet-setup", "/api/hr/employee-directory", "/api/hr/employee-mappings",
  "/api/hr/employee-schedules", "/api/hr/retired-employee-ids", "/api/hr/paid-leave-probation",
  "/api/hr/paid-leave-closing-balances", "/api/hr/workbooks", "/api/hr/wfh/meet-archive",
]);
function pairedRequestRole(method, pathname) {
  if (method === "GET" && (pathname === "/api/workbooks" ||
      /^\/api\/workbooks\/[a-f0-9-]+\/download$/i.test(pathname))) return "admin";
  if ((method === "GET" && (hrReadPaths.has(pathname) || /^\/api\/hr\/workbooks\/[a-f0-9-]+\/(preview|month-end-review)$/i.test(pathname))) ||
      (method === "POST" && (["/api/workbooks", "/api/hr/wfh/meet-preview", "/api/hr/wfh/meet-approve"].includes(pathname) ||
        /^\/api\/hr\/workbooks\/[a-f0-9-]+\/(simplified|publish|sync-wfh|employee-edits)$/i.test(pathname))) ||
      (method === "DELETE" && /^\/api\/hr\/workbooks\/[a-f0-9-]+$/i.test(pathname)) ||
      (method === "PUT" && (pathname === "/api/hr/employee-schedules" ||
        /^\/api\/hr\/(employee-mappings|paid-leave-probation)\/[^/]+$/.test(pathname)))) return "hr";
  return null;
}

app.use(asyncRoute(async (req, res, next) => {
  if (req.get("X-Daymark-Paired-Request") !== "1") return next();
  if (viewerMode || !ownerConfigured || !isLocalMeetRequest(req)) return res.sendStatus(403);
  const role = pairedRequestRole(req.method, req.path);
  if (!role) return res.sendStatus(403);
  if (!(await viewerPairing.ownerFor(req.get("Authorization")))) return res.sendStatus(401);
  const account = (await readUsers()).find((user) => user.role === role);
  if (!account) return res.sendStatus(403);
  req.pairedSession = { role, username: account.username, key: hashSessionToken(req.get("Authorization")) };
  next();
}));

app.get("/api/health", (_req, res) => res.json({ ok: true }));

app.get(
  "/api/session",
  asyncRoute(async (req, res) => {
    const session = getSession(req);
    if (session) return res.json(sessionResponse(session));
    const users = await readUsers();
    return res.json({ authenticated: false, setupRequired: !["hr", "admin"].every((role) => users.some((user) => user.role === role)) });
  }),
);

app.post(
  "/api/login",
  loginRateLimit,
  asyncRoute(async (req, res) => {
    const username = typeof req.body?.username === "string" ? req.body.username.trim().toLowerCase() : "";
    const password = typeof req.body?.password === "string" ? req.body.password : "";
    const rememberMe = req.body?.rememberMe === true;
    if (!username || !password || username.length > 64 || password.length > 256) {
      return res.status(400).json({ error: "Enter your username and password." });
    }

    const users = await readUsers();
    if (!["hr", "admin"].every((role) => users.some((user) => user.role === role))) {
      return res.status(503).json({ error: "The two accounts have not been set up on this server." });
    }

    const user = users.find((item) => item.username === username);
    const passwordMatches = await verifyPassword(password, user?.passwordHash ?? dummyPasswordHash);
    if (!user || !passwordMatches) {
      return res.status(401).json({ error: "Invalid username or password." });
    }

    const token = randomBytes(32).toString("base64url");
    const key = hashSessionToken(token);
    const session = {
      username: user.username,
      role: user.role,
      csrfToken: randomBytes(32).toString("base64url"),
      expiresAt: Date.now() + (rememberMe ? rememberedSessionLifetimeMs : sessionLifetimeMs),
      rememberMe,
    };
    sessions.set(key, session);
    if (rememberMe) {
      try {
        await persistRememberedSessions();
      } catch (error) {
        sessions.delete(key);
        throw error;
      }
    }
    setSessionCookie(res, token);
    return res.json(sessionResponse(session));
  }),
);

app.post(
  "/api/logout",
  requireAuthentication,
  requireCsrfToken,
  asyncRoute(async (req, res) => {
    sessions.delete(req.session.key);
    closeMeetConnection(req.session.key);
    meetPreviews.delete(req.session.key);
    await persistRememberedSessions();
    res.clearCookie(sessionCookieName, {
      httpOnly: true,
      secure: secureCookies,
      sameSite: "strict",
      path: "/",
    });
    res.json({ ok: true });
  }),
);

const requireLocalSync = (req, res, next) => {
  if (!isLocalMeetRequest(req)) return res.sendStatus(403);
  next();
};

app.post("/api/viewer/pair", requireLocalSync, requireAuthentication, requireCsrfToken, asyncRoute(async (req, res) => {
  if (!viewerMode) return res.sendStatus(404);
  if (req.session.role !== "hr") return res.sendStatus(403);
  try {
    await viewerPairing.connect(viewerBase, req.body?.code);
    res.json({ paired: true });
  } catch (error) {
    res.status(400).json({ error: error instanceof TypeError && !error.cause ? error.message :
      "Could not reach the shared Daymark PC. Check your Tailscale connection." });
  }
}));

app.get("/api/viewer/connection", requireLocalSync, requireAuthentication, asyncRoute(async (_req, res) => {
  res.json({ paired: viewerMode && await viewerPairing.connected() });
}));

app.use("/api", asyncRoute(async (req, res, next) => {
  if (!viewerMode) return next();
  const session = getSession(req);
  if (!session) return res.status(401).json({ error: "Sign in to continue." });
  const pathname = req.originalUrl.split("?")[0];
  if (pairedRequestRole(req.method, pathname) !== session.role) {
    return res.status(403).json({ error: "You do not have access to this feature." });
  }
  if (req.method !== "GET" && req.get("X-CSRF-Token") !== session.csrfToken) {
    return res.status(403).json({ error: "Refresh the page and sign in again." });
  }
  const headers = {};
  for (const key of ["content-type", "x-employee-count", "x-report-month"]) {
    if (req.get(key)) headers[key] = req.get(key);
  }
  const options = { method: req.method, headers };
  if (req.is(workbookMimeType)) Object.assign(options, { body: Readable.toWeb(req), duplex: "half" });
  else if (req.method !== "GET") {
    headers["content-type"] = "application/json";
    options.body = JSON.stringify(req.body ?? {});
  }
  let upstream;
  try { upstream = await viewerPairing.request(viewerBase, req.originalUrl, options); }
  catch { return res.status(503).json({ error: "The shared Daymark PC is unavailable. Check Tailscale and try again." }); }
  if (!upstream) return res.status(409).json({ error: "Pair this laptop with the main Daymark PC." });
  if (upstream.status === 401) {
    await upstream.body?.cancel();
    return res.status(409).json({ error: "This connection was revoked. Enter a new Daymark pairing code." });
  }
  for (const key of ["content-type", "content-disposition"]) {
    if (upstream.headers.has(key)) res.setHeader(key, upstream.headers.get(key));
  }
  res.setHeader("Cache-Control", "private, no-store");
  res.status(upstream.status);
  if (upstream.body) await pipeline(Readable.fromWeb(upstream.body), res);
  else res.end();
}));

app.post("/api/hr/viewer-code", requireLocalSync, requireAuthentication, requireRole("hr"), requireCsrfToken,
  (req, res) => {
    if (hostedPortal) return res.sendStatus(404);
    if (req.session.role !== "owner") return res.sendStatus(403);
    res.setHeader("Cache-Control", "private, no-store");
    res.json({ code: viewerPairing.issue(req.session.username) });
  },
);
app.delete("/api/hr/viewer-code", requireLocalSync, requireAuthentication, requireRole("hr"), requireCsrfToken,
  asyncRoute(async (req, res) => {
    if (req.session.role !== "owner") return res.sendStatus(403);
    await viewerPairing.revokeAll();
    res.json({ ok: true });
  }),
);
app.post("/api/private-viewer/pair", requireLocalSync, asyncRoute(async (req, res) => {
  res.setHeader("Cache-Control", "no-store");
  if (!ownerConfigured) return res.sendStatus(403);
  const token = await viewerPairing.redeem(req.body?.code);
  if (!token) return res.sendStatus(401);
  res.json({ token });
}));
function requireOwner(req, res, next) {
  if (req.session.role !== "owner" || viewerMode) {
    return res.status(403).json({ error: "You do not have access to this feature." });
  }
  next();
}

function requireOwnerReviewConnection(req, res, next) {
  if (hostedPortal && req.secure) return next();
  return requireLocalSync(req, res, next);
}
app.get("/api/owner/hr-activity", requireOwnerReviewConnection, requireAuthentication, requireOwner,
  asyncRoute(async (_req, res) => {
    res.setHeader("Cache-Control", "private, no-store");
    res.json(await ownerApproval.lock(() => ownerApproval.hrActivity()));
  }),
);
app.post("/api/owner/hr-activity/:id/review", requireOwnerReviewConnection, requireAuthentication, requireOwner, requireCsrfToken,
  asyncRoute(async (req, res) => {
    const { status, ...payload } = await ownerApproval.lock(() => ownerApproval.markHrActivityReviewed(req.params.id));
    return res.status(status).json(payload);
  }),
);
app.post("/api/owner/hr-activity/:id/undo", requireOwnerReviewConnection, requireAuthentication, requireOwner, requireCsrfToken,
  asyncRoute(async (req, res) => {
    const { status, ...payload } = await ownerApproval.lock(() => ownerApproval.undoHrActivity(req.params.id));
    return res.status(status).json(payload);
  }),
);
app.get("/api/owner/review", requireOwnerReviewConnection, requireAuthentication, requireOwner,
  asyncRoute(async (_req, res) => {
    res.setHeader("Cache-Control", "private, no-store");
    res.json(await ownerApproval.lock(() => ownerApproval.list()));
  }),
);
app.post("/api/owner/review/:id", requireOwnerReviewConnection, requireAuthentication, requireOwner, requireCsrfToken,
  asyncRoute(async (req, res) => {
    const { status, ...payload } = await ownerApproval.lock(() =>
      ownerApproval.reviewChange(req.params.id, req.body?.choices));
    return res.status(status).json(payload);
  }),
);
app.use("/api", asyncRoute(async (req, res, next) => {
  if (!ownerConfigured || viewerMode) return next();
  await ownerApproval.route(req, res, next, getSession(req));
}));

app.use("/api/hr", (req, res, next) => {
  const session = getSession(req);
  if (ownerConfigured && session?.role === "hr") {
    const allowed = pairedRequestRole(req.method, req.originalUrl.split("?")[0]) === "hr";
    if (!allowed) return res.status(403).json({ error: "You do not have access to this feature." });
    if (req.method === "PUT" && req.path.startsWith("/employee-mappings/") &&
        !containsOnlyKeys(req.body, ["employeeName", "joiningDate", "employeeType", "department"])) {
      return res.status(403).json({ error: "HR can edit employee profile fields only." });
    }
  }
  res.setHeader("Cache-Control", "private, no-store");
  next();
});

app.get(
  "/api/hr/employee-schedules",
  requireAuthentication,
  requireRole("hr"),
  asyncRoute(async (_req, res) => {
    res.json(await readEmployeeSchedules());
  }),
);

app.put(
  "/api/hr/employee-schedules",
  requireAuthentication,
  requireRole("hr"),
  requireCsrfToken,
  asyncRoute(async (req, res) => {
    const personId = typeof req.body?.personId === "string" ? req.body.personId.trim() : "";
    const fixedCheckIn = req.body?.fixedCheckIn;
    const weekOffDays = req.body?.weekOffDays;
    const validWeekdays = new Set(["0", "1", "2", "3", "4", "5", "6"]);
    if (!personId || personId.length > 128 || /[\u0000-\u001f]/.test(personId)) {
      return res.status(400).json({ error: "The employee ID is invalid." });
    }
    if (typeof fixedCheckIn !== "string" || !/^(?:[01]\d|2[0-3]):[0-5]\d$/.test(fixedCheckIn)) {
      return res.status(400).json({ error: "The employee shift check-in time is invalid." });
    }
    if (
      !Array.isArray(weekOffDays) ||
      weekOffDays.some((day) => typeof day !== "string" || !validWeekdays.has(day))
    ) {
      return res.status(400).json({ error: "The employee week-off days are invalid." });
    }
    const schedule = { fixedCheckIn, weekOffDays: [...new Set(weekOffDays)] };
    try {
      await writeEmployeeSchedule(personId, schedule);
    } catch (error) {
      if (error instanceof TypeError) return res.status(400).json({ error: error.message });
      throw error;
    }
    return res.json({ personId, ...schedule });
  }),
);

app.get("/api/hr/retired-employee-ids", requireAuthentication, requireRole("hr"),
  asyncRoute(async (_req, res) => res.json(await readRetiredEmployeeIds())),
);

app.get(
  "/api/hr/employee-directory",
  requireAuthentication,
  requireRole("hr"),
  asyncRoute(async (req, res) => {
    res.json(await hrEmployeeDirectory(req.session.username));
  }),
);

app.get(
  "/api/hr/employee-mappings",
  requireAuthentication,
  requireRole("hr"),
  asyncRoute(async (_req, res) => {
    res.json(await listEmployeeMappings());
  }),
);

app.post(
  "/api/hr/employee-mappings",
  requireAuthentication,
  requireRole("hr"),
  requireCsrfToken,
  asyncRoute(async (req, res) => {
    if (!containsOnlyKeys(req.body, [
      "personId", "employeeName", "department", "externalIdentityRef", "wfhTrackingEnabled", "joiningDate", "employeeType",
    ])) {
      return res.status(400).json({ error: "The employee mapping contains unsupported fields." });
    }
    try {
      const mapping = await createEmployeeMapping({
        personId: req.body?.personId,
        employeeName: req.body?.employeeName,
        joiningDate: req.body?.joiningDate,
        employeeType: req.body?.employeeType,
        department: req.body?.department || null,
        externalIdentityRef: req.body?.externalIdentityRef || null,
        wfhTrackingEnabled: req.body?.wfhTrackingEnabled,
      });
      return res.status(201).json(mapping);
    } catch (error) {
      if (error instanceof TypeError) return res.status(400).json({ error: error.message });
      if (error.message.includes("already mapped")) return res.status(409).json({ error: error.message });
      throw error;
    }
  }),
);

app.delete("/api/hr/employee-mappings/:personId", requireAuthentication, requireRole("hr"), requireCsrfToken,
  asyncRoute(async (req, res) => {
    if (!(await removeEmployeeFromRoster(req.params.personId))) {
      return res.status(404).json({ error: "Employee not found." });
    }
    return res.json({ removed: true });
  }),
);

app.put(
  "/api/hr/employee-mappings/:personId",
  requireAuthentication,
  requireRole("hr"),
  requireCsrfToken,
  asyncRoute(async (req, res) => {
    if (!containsOnlyKeys(req.body, [
      "employeeName", "department", "externalIdentityRef", "wfhTrackingEnabled", "mappingStatus", "joiningDate", "employeeType", "workEmailPending",
    ])) {
      return res.status(400).json({ error: "The employee mapping update contains unsupported fields." });
    }
    if (Object.hasOwn(req.body ?? {}, "workEmailPending") && req.session.role !== "owner") return res.sendStatus(403);
    try {
      const changes = {};
      for (const key of ["employeeName", "department", "externalIdentityRef", "wfhTrackingEnabled", "mappingStatus", "joiningDate", "employeeType", "workEmailPending"]) {
        if (Object.hasOwn(req.body ?? {}, key)) changes[key] = req.body[key];
      }
      const mapping = await updateEmployeeMapping(req.params.personId, changes);
      if (!mapping) return res.status(404).json({ error: "Employee mapping not found." });
      return res.json(mapping);
    } catch (error) {
      if (error instanceof TypeError) return res.status(400).json({ error: error.message });
      if (error.message.includes("already mapped")) return res.status(409).json({ error: error.message });
      throw error;
    }
  }),
);

app.post("/api/hr/wfh/camera-test", requireAuthentication, requireRole("hr"), requireCsrfToken,
  asyncRoute(async (req, res) => {
    if (!isLocalCameraRequest(req)) return res.sendStatus(403);
    const [setup, mappings, settings] = await Promise.all([readMeetSetup(), listEmployeeMappings(), readWfhSettings()]);
    if (!setup) return res.status(409).json({ error: "Save the recurring Meet in Google Meet setup first." });
    if (!settings.hrCameraOffThresholdNotificationsEnabled) {
      return res.status(409).json({ error: "Enable and save HR threshold notifications first." });
    }
    const mapping = mappings.find((item) =>
      item.personId === req.body?.personId && item.wfhTrackingEnabled && item.mappingStatus === "ACTIVE" && item.externalIdentityRef);
    if (!mapping) return res.status(400).json({ error: "Enter the Person ID of an active WFH employee with a Google Meet identity." });
    res.set("Cache-Control", "no-store").json(startCameraPilot({ ...mapping, meetingCode: setup.meetingCode }));
  }),
);

app.post("/api/hr/wfh/camera-test/stop", requireAuthentication, requireRole("hr"), requireCsrfToken, (req, res) => {
  if (!isLocalCameraRequest(req)) return res.sendStatus(403);
  stopCameraPilot();
  return res.json({ stopped: true });
});

app.post("/api/local/camera-test/heartbeat", asyncRoute(async (req, res) => {
  if (!isLocalCameraRequest(req) || !/^chrome-extension:\/\/[a-p]{32}$/.test(req.get("Origin") ?? "")) {
    return res.sendStatus(403);
  }
  const token = /^Bearer ([a-f0-9]{64})$/.exec(req.get("Authorization") ?? "")?.[1];
  if (!token) return res.sendStatus(401);
  const settings = await readWfhSettings();
  return res.sendStatus(acceptCameraHeartbeat(token, req.body, settings.hrCameraOffThresholdNotificationsEnabled));
}));

app.post("/api/hr/wfh/camera-team/issue", requireAuthentication, requireRole("hr"), requireCsrfToken,
  asyncRoute(async (req, res) => {
    const [setup, mappings] = await Promise.all([readMeetSetup(), listEmployeeMappings()]);
    if (!setup) return res.status(409).json({ error: "Save the recurring Meet in Google Meet setup first." });
    const employee = mappings.find((item) => item.personId === req.body?.personId
      && item.mappingStatus === "ACTIVE" && item.wfhTrackingEnabled);
    if (!employee) return res.status(400).json({ error: "Choose an active WFH employee." });
    return res.set("Cache-Control", "no-store").json(process.env.DAYMARK_PILOT_KEY ? await pilotReceiverRequest("/admin/invite", {
      personId: employee.personId, meetingCode: setup.meetingCode,
    }) : await issueCameraCode(employee.personId, setup.meetingCode));
  }),
);

app.post("/api/hr/wfh/camera-team/revoke", requireAuthentication, requireRole("hr"), requireCsrfToken,
  asyncRoute(async (req, res) => {
    if (typeof req.body?.personId !== "string") return res.status(400).json({ error: "Choose an employee." });
    if (process.env.DAYMARK_PILOT_KEY) await pilotReceiverRequest("/admin/revoke", { personId: req.body.personId });
    await revokeCamera(req.body.personId);
    return res.json({ revoked: true });
  }),
);

function requireLocalCameraExtension(req, res, next) {
  if (!isLocalCameraRequest(req) || !/^chrome-extension:\/\/[a-p]{32}$/.test(req.get("Origin") ?? "")) {
    return res.status(403).json({ error: "Use the Daymark Chrome extension on this PC." });
  }
  next();
}

app.post("/api/local/camera-team/enroll", requireLocalCameraExtension, asyncRoute(async (req, res) => {
  const enrollment = await enrollCamera(req.body?.code);
  if (!enrollment) return res.status(401).json({ error: "Enrollment code is expired, invalid, or already used." });
  return res.set("Cache-Control", "no-store").json(enrollment);
}));

app.post("/api/local/camera-team/heartbeat", requireLocalCameraExtension, asyncRoute(async (req, res) => {
  const token = /^Bearer ([a-f0-9]{64})$/.exec(req.get("Authorization") ?? "")?.[1];
  if (!token) return res.sendStatus(401);
  const [setup, mappings, settings] = await Promise.all([readMeetSetup(), listEmployeeMappings(), readWfhSettings()]);
  return res.sendStatus(await teamCameraHeartbeat(token, req.body, setup?.meetingCode, mappings, settings));
}));

app.get(
  "/api/hr/wfh",
  requireAuthentication,
  requireRole("hr"),
  asyncRoute(async (req, res) => {
    const [attendance, mappings, settings, syncHistory, cameraTeam, emails, probationEnds, cameraLogins] = await Promise.all([
      listWfhAttendance(),
      hrEmployeeDirectory(req.session.username).then(enableWfhRoster),
      readWfhSettings(),
      listWfhSyncHistory(),
      cameraTeamStatus().then(addPilotCameraStatus),
      readRegisteredMeetEmails(),
      readPaidLeaveProbation(),
      readCameraReceiverLogins(),
    ]);
    const cameraTest = isLocalCameraRequest(req) ? cameraPilotSnapshot() : null;
    const cameraSetup = req.session.role === "owner"
      ? process.env.DAYMARK_PILOT_KEY ? await addPilotCameraStatus([]).catch(() => null) : cameraTeam
      : null;
    return res.json({
      attendance: attendance.filter((record) => record.source !== "MOCK_SIMULATED").map((record) => ({
        ...record,
        cameraOffDurationSeconds: 0,
        cameraOffIntervalRefs: [],
        monitoringCoverageStatus: "NOT_MONITORED",
      })),
      mappings: mappings.map((mapping) => ({
        ...mapping,
        registeredEmail: emails.get(mapping.personId) ?? null,
        probationEndDate: probationEnds[mapping.personId] ?? null,
        cameraReceiverLogin: cameraLogins[mapping.personId] ?? null,
      })),
      cameraEvents: [],
      cameraOffByDay: [],
      notifications: [],
      cameraTeam,
      cameraSetup,
      canManageEmployeeSetup: req.session.role === "owner",
      cameraTest: cameraTest && { active: cameraTest.active, connected: cameraTest.connected },
      settings,
      syncHistory,
      providers: [
        { name: "DAYMARK_MANUAL", enabled: true },
        { name: "GOOGLE_MEET", enabled: false, reason: "Usage-permission review required." },
      ],
    });
  }),
);

app.post(
  "/api/hr/wfh/attendance",
  requireAuthentication,
  requireRole("hr"),
  requireCsrfToken,
  asyncRoute(async (req, res) => {
    if (!containsOnlyKeys(req.body, ["personId", "attendanceDate", "checkInAt", "checkOutAt", "remarks"])) {
      return res.status(400).json({ error: "The WFH attendance entry contains unsupported fields." });
    }
    try {
      const mapping = (await listEmployeeMappings()).find((item) =>
        item.personId === req.body?.personId && item.mappingStatus === "ACTIVE" && item.wfhTrackingEnabled,
      );
      if (!mapping) return res.status(409).json({ error: "Enable WFH tracking for an active employee mapping first." });
      const record = await createWfhAttendance({
        personId: req.body.personId,
        attendanceDate: req.body.attendanceDate,
        checkInAt: req.body.checkInAt,
        checkOutAt: req.body.checkOutAt ?? null,
        status: "WFH",
        source: "DAYMARK_MANUAL",
        cameraOffDurationSeconds: 0,
        cameraOffIntervalRefs: [],
        monitoringCoverageStatus: "NOT_MONITORED",
        remarks: req.body.remarks ?? "",
      });
      return res.status(201).json(record);
    } catch (error) {
      if (error instanceof TypeError) return res.status(400).json({ error: error.message });
      if (error.message.includes("already exists")) return res.status(409).json({ error: error.message });
      throw error;
    }
  }),
);

app.post(
  "/api/hr/wfh/provider-sessions",
  requireAuthentication,
  requireRole("hr"),
  requireCsrfToken,
  asyncRoute(async (req, res) => {
    if (!containsOnlyKeys(req.body, ["provider", "personId", "sessions"])) {
      return res.status(400).json({ error: "The attendance provider request contains unsupported fields." });
    }
    const settings = await readWfhSettings();
    const providerName = req.body?.provider;
    if (providerName === "MOCK") {
      return res.status(409).json({ error: "Simulated attendance entry is unavailable." });
    }
    const configuredProvider = settings.configuredAttendanceProvider === "MOCK"
      ? "DAYMARK_MANUAL" : settings.configuredAttendanceProvider;
    let provider;
    try {
      provider = getAttendanceProvider(providerName);
    } catch (error) {
      return res.status(400).json({ error: error.message });
    }
    if (!provider.enabled || providerName !== configuredProvider) {
      return res.status(409).json({ error: "The requested attendance provider is disabled or not configured." });
    }
    if (!Array.isArray(req.body?.sessions) || req.body.sessions.length > 1000) {
      return res.status(400).json({ error: "Provide at most 1,000 attendance sessions." });
    }
    const mapping = (await listEmployeeMappings()).find((item) =>
      item.personId === req.body?.personId && item.mappingStatus === "ACTIVE" && item.wfhTrackingEnabled,
    );
    if (!mapping) return res.status(409).json({ error: "Enable WFH tracking for an active employee mapping first." });
    try {
      const dailyRecords = provider.normalizeSessions(req.body.sessions, settings.timeZone);
      const created = [];
      const conflicts = [];
      for (const daily of dailyRecords) {
        if (!daily.checkInAt) {
          conflicts.push({ attendanceDate: daily.attendanceDate, reason: "No check-in timestamp was provided." });
          continue;
        }
        try {
          created.push(await createWfhAttendance({
            personId: mapping.personId,
            attendanceDate: daily.attendanceDate,
            checkInAt: daily.checkInAt,
            checkOutAt: daily.checkOutAt,
            status: "WFH",
            source: "DAYMARK_MANUAL",
            cameraOffDurationSeconds: 0,
            cameraOffIntervalRefs: [],
            monitoringCoverageStatus: "NOT_MONITORED",
            remarks: daily.hasPendingCheckout ? "Checkout pending." : "",
          }));
        } catch (error) {
          if (error.message.includes("already exists")) {
            conflicts.push({ attendanceDate: daily.attendanceDate, reason: error.message });
          } else {
            throw error;
          }
        }
      }
      return res.status(201).json({ records: created, conflicts });
    } catch (error) {
      if (error instanceof TypeError) return res.status(400).json({ error: error.message });
      throw error;
    }
  }),
);

app.delete(
  "/api/hr/wfh/attendance/:id",
  requireAuthentication,
  requireRole("hr"),
  requireCsrfToken,
  asyncRoute(async (req, res) => {
    try {
      if (!await deleteWfhAttendance(req.params.id)) {
        return res.status(404).json({ error: "WFH attendance record not found." });
      }
      meetPreviews.delete(req.session.key);
      return res.json({ ok: true });
    } catch (error) {
      if (error instanceof TypeError) return res.status(400).json({ error: error.message });
      throw error;
    }
  }),
);

app.put(
  "/api/hr/wfh/attendance/:id",
  requireAuthentication,
  requireRole("hr"),
  requireCsrfToken,
  asyncRoute(async (req, res) => {
    if (!containsOnlyKeys(req.body, ["attendanceDate", "checkInAt", "checkOutAt", "status", "remarks", "reason"])) {
      return res.status(400).json({ error: "The attendance correction contains unsupported fields." });
    }
    try {
      const allowed = ["attendanceDate", "checkInAt", "checkOutAt", "status", "remarks"];
      const changes = Object.fromEntries(allowed
        .filter((key) => Object.hasOwn(req.body ?? {}, key))
        .map((key) => [key, req.body[key]]));
      const reason = typeof req.body?.reason === "string" ? req.body.reason.trim() : "";
      if (!reason || reason.length > 500) {
        return res.status(400).json({ error: "Enter a correction reason of at most 500 characters." });
      }
      const record = await updateWfhAttendance(req.params.id, changes, {
        changedBy: req.session.username,
        reason,
      });
      if (!record) return res.status(404).json({ error: "WFH attendance record not found." });
      return res.json(record);
    } catch (error) {
      if (error instanceof TypeError) return res.status(400).json({ error: error.message });
      if (error.message.includes("already exists")) return res.status(409).json({ error: error.message });
      throw error;
    }
  }),
);

app.put(
  "/api/hr/wfh/notifications/:id",
  requireAuthentication,
  requireRole("hr"),
  requireCsrfToken,
  asyncRoute(async (req, res) => {
    if (!containsOnlyKeys(req.body, ["isRead"])) {
      return res.status(400).json({ error: "The HR notification update contains unsupported fields." });
    }
    if (req.body?.isRead !== true) return res.status(400).json({ error: "Notifications can only be marked as read." });
    try {
      const localTest = isLocalCameraRequest(req) && readCameraPilotNotification(req.params.id);
      if (localTest) return res.json(localTest);
      const notification = await updateHrNotification(req.params.id, { isRead: true });
      if (!notification) return res.status(404).json({ error: "HR notification not found." });
      return res.json(notification);
    } catch (error) {
      if (error instanceof TypeError) return res.status(400).json({ error: error.message });
      throw error;
    }
  }),
);

app.get(
  "/api/hr/wfh/meet-setup",
  requireAuthentication,
  requireRole("hr"),
  requireLocalMeetSetup,
  asyncRoute(async (req, res) => {
    const setup = await readMeetSetup();
    res.json({
      meetingCode: setup?.meetingCode ?? parseMeetCode(process.env.DAYMARK_MEET_CODE),
      hasClient: Boolean(setup),
      connected: Boolean(meetAccessToken(req.session.key)) || hasSavedMeetAuthorization(setup),
      staysLinked: hasSavedMeetAuthorization(setup),
    });
  }),
);

app.put(
  "/api/hr/wfh/meet-setup",
  requireAuthentication,
  requireRole("hr"),
  requireCsrfToken,
  requireLocalMeetSetup,
  asyncRoute(async (req, res) => {
    if (!containsOnlyKeys(req.body, ["meeting", "clientId", "clientSecret"])) {
      return res.status(400).json({ error: "Enter the recurring Meet link and choose the Desktop client file." });
    }
    try {
      const setup = await saveMeetSetup(req.body);
      meetPreviews.delete(req.session.key);
      if (req.body.clientId !== undefined) closeMeetConnection(req.session.key);
      return res.json(setup);
    } catch (error) {
      if (error instanceof TypeError) return res.status(400).json({ error: error.message });
      throw error;
    }
  }),
);

app.post(
  "/api/hr/wfh/meet-connect",
  requireAuthentication,
  requireRole("hr"),
  requireCsrfToken,
  requireLocalMeetSetup,
  asyncRoute(async (req, res) => {
    if (!containsOnlyKeys(req.body, ["clientId", "clientSecret"])) {
      return res.status(400).json({ error: "Choose a Google Desktop client credentials file." });
    }
    const sessionKey = req.session.key;
    try {
      const explicitClient = Object.keys(req.body).length > 0;
      const setup = explicitClient ? req.body : await readMeetSetup();
      if (!setup) return res.status(409).json({ error: "Save the Google Meet setup first." });
      const authorizationUrl = await connectMeetDesktop({
        sessionKey,
        clientId: setup.clientId,
        clientSecret: setup.clientSecret,
        isSessionActive: () => sessions.get(sessionKey)?.expiresAt > Date.now(),
        saveAuthorization: explicitClient ? undefined : (token) => req.session.role === "owner"
          ? ownerApproval.stage(() => updateMeetAuthorization(setup, token))
          : updateMeetAuthorization(setup, token),
      });
      return res.json({ authorizationUrl });
    } catch (error) {
      if (error instanceof TypeError) return res.status(400).json({ error: error.message });
      return res.status(503).json({ error: "Daymark could not start the local Google sign-in listener." });
    }
  }),
);

const archiveDayMs = 86_400_000;
const meetArchiveStatus = { lastSavedAt: null, message: "Waiting for the automatic archive check." };
let archivingMeet = false;
let archivedMeeting = null;

async function archiveMeetAttendance() {
  if (archivingMeet) return;
  archivingMeet = true;
  try {
    const setup = await readMeetSetup();
    const meetingCode = parseMeetCode(setup?.meetingCode || process.env.DAYMARK_MEET_CODE);
    if (!meetingCode || !hasSavedMeetAuthorization(setup)) {
      meetArchiveStatus.message = "Connect the recurring meeting in Google Meet setup to enable automatic saving.";
      return;
    }
    const accessToken = await refreshSavedMeetAccess(setup,
      (expected, token) => ownerApproval.lock(() => updateMeetAuthorization(expected, token)));
    if (!accessToken) throw new Error("Reconnect Google Meet to resume automatic saving.");
    const [settings, mappings] = await Promise.all([readWfhSettings(), listEmployeeMappings()]);
    const formatDate = new Intl.DateTimeFormat("en-CA", {
      year: "numeric", month: "2-digit", day: "2-digit", timeZone: settings.timeZone,
    });
    const today = Date.parse(formatDate.format(new Date()) + "T00:00:00Z");
    const dateAt = (time) => new Date(time).toISOString().slice(0, 10);
    const lookback = archivedMeeting === meetingCode ? 1 : 29;
    let saved = 0;
    for (let start = today - lookback * archiveDayMs; start <= today; start += 7 * archiveDayMs) {
      const { rows } = await previewGoogleMeetAttendance({
        fromDate: dateAt(start), toDate: dateAt(Math.min(today, start + 6 * archiveDayMs)),
        timeZone: settings.timeZone, mappings, meetingCode, accessToken, includeUnmatched: true,
      });
      const completed = rows.filter((row) => row.checkOutAt && row.sessions.length <= 1000);
      const result = await ownerApproval.lock(() => saveApprovedMeetAttendance(completed, { mergeSessions: true }));
      saved += result.saved.length;
    }
    archivedMeeting = meetingCode;
    meetArchiveStatus.lastSavedAt = new Date().toISOString();
    meetArchiveStatus.message = saved ? "Saved " + saved + " attendance records." : "Archive is up to date.";
  } catch (error) {
    meetArchiveStatus.message = "Automatic archive paused. " + error.message;
  } finally {
    archivingMeet = false;
  }
}

app.get("/api/hr/wfh/meet-archive", requireAuthentication, requireRole("hr"), asyncRoute(async (req, res) => {
  const month = req.query.month;
  if (typeof month !== "string" || !/^\d{4}-(0[1-9]|1[0-2])$/.test(month)) {
    return res.status(400).json({ error: "Choose a valid archive month." });
  }
  const [attendance, mappings] = await Promise.all([listWfhAttendance(), listEmployeeMappings()]);
  const employees = new Map(mappings.map((mapping) => [mapping.personId, mapping.employeeName]));
  const rows = attendance.filter((record) => record.source === "GOOGLE_MEET" &&
    record.attendanceDate.startsWith(month + "-")).map((record) => ({
    personId: record.personId, employeeName: employees.get(record.personId) ?? record.meetParticipantName ?? "Employee",
    attendanceDate: record.attendanceDate,
    sessions: record.meetSessions?.length ? record.meetSessions :
      [{ checkInAt: record.checkInAt, checkOutAt: record.checkOutAt }],
  }));
  return res.json({ rows, ...meetArchiveStatus });
}));

app.post(
  "/api/hr/wfh/meet-preview",
  requireAuthentication,
  requireRole("hr"),
  requireCsrfToken,
  asyncRoute(async (req, res) => {
    const { date, month, fromDate, toDate } = req.body ?? {};
    const hasRange = fromDate !== undefined || toDate !== undefined;
    const datesValid = hasRange
      ? typeof fromDate === "string" && typeof toDate === "string" && date === undefined && month === undefined
      : (typeof date === "string" && month === undefined) || (typeof month === "string" && date === undefined);
    if (!containsOnlyKeys(req.body, ["date", "month", "fromDate", "toDate", "sample", "meeting"]) ||
        !datesValid ||
        typeof req.body?.sample !== "boolean" ||
        (req.body.meeting !== undefined && typeof req.body.meeting !== "string")) {
      return res.status(400).json({ error: "Choose an attendance date range and preview type." });
    }
    meetPreviews.delete(req.session.key);
    try {
      const [settings, mappings] = req.body.sample
        ? [{}, []]
        : await Promise.all([readWfhSettings(), hrEmployeeDirectory(req.session.username).then(enableWfhRoster)]);
      const savedSetup = req.body.sample ? null : await readMeetSetup();
      const accessToken = req.body.sample ? undefined : meetAccessToken(req.session.key)
        ?? await refreshSavedMeetAccess(savedSetup, updateMeetAuthorization);
      if (!req.body.sample && !accessToken) {
        return res.status(409).json({ error: "Connect Google Meet before running a live preview. Reconnect if your sign-in expired." });
      }
      const meetingCode = parseMeetCode(req.body.meeting || savedSetup?.meetingCode || process.env.DAYMARK_MEET_CODE);
      if (!req.body.sample && !meetingCode) {
        return res.status(400).json({ error: "Enter the recurring Google Meet link or meeting code." });
      }
      const preview = await previewGoogleMeetAttendance({
        date,
        month,
        fromDate,
        toDate,
        timeZone: settings.timeZone,
        mappings,
        meetingCode,
        accessToken,
        sample: req.body.sample,
        includeUnmatched: true,
        linkAccounts: !req.body.sample && meetingCode === savedSetup?.meetingCode ? linkMeetAccountsByName : undefined,
      });
      if (req.body.sample) return res.json(preview);
      const attendance = await listWfhAttendance();
      const existing = new Set(attendance.filter((record) =>
        record.source !== "MOCK_SIMULATED"
      ).map((record) => record.personId + ":" + record.attendanceDate));
      const emails = await readRegisteredMeetEmails();
      const legacyTotals = await cameraOffTotalsForMeetRows(preview.rows);
      const httpsPilot = Boolean(process.env.DAYMARK_PILOT_KEY);
      const [cameraTotals, enrollments] = await Promise.all([
        addPilotCameraTotals(legacyTotals).catch(() => null),
        (httpsPilot
          ? process.env.DAYMARK_PILOT_KEY_FILE ? addPilotCameraStatus([]) : Promise.resolve(null)
          : cameraTeamStatus()).catch(() => null),
      ]);
      const enrolledIds = cameraTotals && enrollments
        ? new Set(enrollments.filter((entry) => entry.enrolled).map((entry) => entry.personId))
        : null;
      const rows = (cameraTotals ?? legacyTotals).map((row, index) => ({
        cameraDataReason: missingCameraDataReason(row, mappings, enrolledIds),
        ...row,
        approvalId: index + 1,
        registeredEmail: emails.get(row.personId) ?? null,
        savePersonId: meetAttendancePersonId(row),
        blockedReason: existing.has(meetAttendancePersonId(row) + ":" + row.attendanceDate)
          ? "Attendance already exists" : !row.checkOutAt ? "A Meet session is still open"
          : row.sessions.length > 1000 ? "Too many sessions to save" : null,
      }));
      const previewId = randomBytes(24).toString("base64url");
      const sessionKey = req.session.key;
      meetPreviews.set(sessionKey, { previewId, date: req.body.date, rows });
      setTimeout(() => {
        if (meetPreviews.get(sessionKey)?.previewId === previewId) meetPreviews.delete(sessionKey);
      }, 10 * 60_000).unref();
      return res.json({ ...preview, rows, previewId });
    } catch (error) {
      const message = error.name === "TimeoutError" ? "The Meet preview timed out. Try again." : error.message;
      return res.status(error instanceof TypeError ? 400 : 502).json({ error: message });
    }
  }),
);

app.post(
  "/api/hr/wfh/meet-approve",
  requireAuthentication,
  requireRole("hr"),
  requireCsrfToken,
  asyncRoute(async (req, res) => {
    const { previewId, personIds, rowIds, allEligible } = req.body ?? {};
    const saveAll = allEligible === true;
    const legacy = !saveAll && rowIds === undefined;
    const ids = legacy ? personIds : rowIds;
    if (!containsOnlyKeys(req.body, ["previewId", "personIds", "rowIds", "allEligible"]) ||
        (allEligible !== undefined && (!saveAll || personIds !== undefined || rowIds !== undefined)) ||
        (personIds !== undefined && rowIds !== undefined) ||
        typeof previewId !== "string" || (!saveAll && (!Array.isArray(ids) ||
        !ids.length || ids.length > 1000 ||
        ids.some((id) => legacy ? typeof id !== "string" : !Number.isSafeInteger(id) || id < 1) ||
        new Set(ids).size !== ids.length))) {
      return res.status(400).json({ error: "Select up to 1,000 Meet attendance rows to approve." });
    }
    const preview = meetPreviews.get(req.session.key);
    if (!preview || preview.previewId !== previewId) {
      return res.status(409).json({ error: "Run a fresh Google Meet preview before saving attendance." });
    }
    if (legacy && !preview.date) {
      return res.status(400).json({ error: "Use the dated rows to approve a date range preview." });
    }
    const selected = new Set(ids);
    const approved = preview.rows.filter((row) => !row.blockedReason &&
      (saveAll || selected.has(legacy ? row.personId : row.approvalId)));
    if (!saveAll && approved.length !== selected.size) {
      return res.status(400).json({ error: "Only eligible rows from this Meet preview can be saved." });
    }
    const result = await saveApprovedMeetAttendance(approved);
    return res.json(legacy ? {
      saved: result.saved.map(({ personId }) => personId),
      skipped: result.skipped.map(({ personId, reason }) => ({ personId, reason })),
    } : result);
  }),
);

app.put(
  "/api/hr/wfh/settings",
  requireAuthentication,
  requireRole("hr"),
  requireCsrfToken,
  asyncRoute(async (req, res) => {
    const allowed = [
      "configuredAttendanceProvider",
      "dailyCameraOffAllowanceSeconds",
      "hrCameraOffThresholdNotificationsEnabled",
      "dataRetentionDays",
    ];
    if (Object.keys(req.body ?? {}).some((key) => !allowed.includes(key))) {
      return res.status(400).json({ error: "WFH settings contain unsupported fields." });
    }
    try {
      if (req.body?.configuredAttendanceProvider === "MOCK") {
        return res.status(400).json({ error: "Simulated attendance entry is unavailable." });
      }
      const current = await readWfhSettings();
      const settings = await writeWfhSettings({ ...current, ...req.body });
      return res.json(settings);
    } catch (error) {
      if (error instanceof TypeError) return res.status(400).json({ error: error.message });
      throw error;
    }
  }),
);

app.post(
  "/api/hr/wfh/sync-history",
  requireAuthentication,
  requireRole("hr"),
  requireCsrfToken,
  asyncRoute(async (req, res) => {
    if (!containsOnlyKeys(req.body, ["startedAt", "completedAt", "status", "recordsProcessed"])) {
      return res.status(400).json({ error: "The WFH sync history contains unsupported fields." });
    }
    try {
      const record = await appendWfhSyncHistory({
        startedAt: req.body?.startedAt,
        completedAt: req.body?.completedAt,
        status: req.body?.status,
        source: "DAYMARK_MANUAL",
        recordsProcessed: req.body?.recordsProcessed,
      });
      if (record.status === "COMPLETED") {
        const settings = await readWfhSettings();
        await writeWfhSettings({ ...settings, lastSuccessfulSynchronizationAt: record.completedAt });
      }
      return res.status(201).json(record);
    } catch (error) {
      if (error instanceof TypeError) return res.status(400).json({ error: error.message });
      throw error;
    }
  }),
);

app.post(
  "/api/workbooks",
  requireAuthentication,
  requireRole("hr"),
  requireCsrfToken,
  express.raw({ type: workbookMimeType, limit: "25mb" }),
  asyncRoute(async (req, res) => {
    if (!Buffer.isBuffer(req.body) || req.body.length === 0) {
      return res.status(400).json({ error: "The generated workbook is empty or has an invalid content type." });
    }

    const reportMonth = req.get("x-report-month") || "";
    const employeeCount = Number(req.get("x-employee-count"));
    if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(reportMonth)) {
      return res.status(400).json({ error: "The report month is invalid." });
    }
    if (!Number.isInteger(employeeCount) || employeeCount < 1 || employeeCount > 1000) {
      return res.status(400).json({ error: "The employee count is invalid." });
    }

    const record = await saveWorkbook(req.body, {
      kind: "detailed",
      reportMonth,
      employeeCount,
      createdBy: req.session.username,
    });
    try {
      const employees = await readWorkbookEmployees(req.body);
      if (employees.length) await enableWfhRoster(employees);
      return res.status(201).json(workbookResponse(record));
    } catch {
      return res.status(201).json({
        ...workbookResponse(record),
        rosterWarning: "The workbook was saved. Daymark will retry updating the employee roster on refresh.",
      });
    }
  }),
);

app.put(
  "/api/hr/workbooks/:id",
  requireAuthentication,
  requireRole("hr"),
  requireCsrfToken,
  express.raw({ type: workbookMimeType, limit: "25mb" }),
  asyncRoute(async (req, res) => {
    if (!workbookIdPattern.test(req.params.id)) {
      return res.status(404).json({ error: "Workbook not found." });
    }
    if (!Buffer.isBuffer(req.body) || req.body.length === 0) {
      return res.status(400).json({ error: "The edited workbook is empty or has an invalid content type." });
    }
    const editor = req.session.role === "owner" ? (await readWorkbook(req.params.id))?.record.createdBy : req.session.username;
    const record = await replaceDetailedWorkbook(req.params.id, editor, req.body);
    if (!record) return res.status(404).json({ error: "Detailed report not found." });
    return res.json(workbookResponse(record));
  }),
);

app.post(
  "/api/hr/workbooks/:id/employee-edits",
  requireAuthentication,
  requireRole("hr"),
  requireCsrfToken,
  asyncRoute(async (req, res) => {
    const { personId, updatedAt, changes } = req.body ?? {};
    if (!workbookIdPattern.test(req.params.id) || typeof personId !== "string" ||
        !(updatedAt === null || typeof updatedAt === "string") ||
        !Array.isArray(changes) || changes.length > 35 || changes.some((change) =>
          !containsOnlyKeys(change, ["row", "column", "text"]) ||
          !Number.isSafeInteger(change.row) || !Number.isSafeInteger(change.column) ||
          typeof change.text !== "string" || change.text.length > 160)) {
      return res.status(400).json({ error: "Invalid employee edits." });
    }
    const stored = await readWorkbook(req.params.id);
    if (!stored || !canSyncWfh(stored.record) || (!ownerConfigured && stored.record.createdBy !== req.session.username)) {
      return res.status(404).json({ error: "Detailed draft report not found." });
    }
    const changed = () => res.status(409).json({ error: "The workbook changed. Reopen it and try again." });
    if ((stored.record.updatedAt ?? null) !== updatedAt) return changed();
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(stored.buffer);
    const employees = extractDetailedReportEmployees(workbook).filter((employee) => employee.personId === personId);
    if (employees.length !== 1) return res.status(400).json({ error: "Select an employee with a unique Person ID." });
    const [employee] = employees;
    const { cellLocations } = employee;
    const key = (row, column) => row + ":" + column;
    const allowed = new Map(["name", "department", "position", "joiningDate"].map((field) => {
      const { row, column } = cellLocations[field];
      return [key(row, column), field];
    }));
    const dailyCells = new Map();
    cellLocations.daily.forEach(({ statusRow, column }, index) => {
      const address = key(statusRow, column);
      allowed.set(address, "status");
      dailyCells.set(address, employee.dailyAttendance[index]);
    });
    const attendanceEdits = new Map();
    const statusValues = new Set(["", "P", "A", "WO", "PL", "SL", "CL", "WFH", "DL", APPROVED_HALF_DAY]);
    const sheet = workbook.worksheets[0];
    for (const { row, column, text } of changes) {
      const field = allowed.get(key(row, column));
      if (!field) return res.status(403).json({ error: "This field cannot be edited by HR." });
      const value = text.trim();
      if (field === "status" && !statusValues.has(value)) return res.status(400).json({ error: "Choose a valid attendance status." });
      const cell = sheet.getCell(row, column);
      let edited = value || null;
      if (field === "joiningDate" && value && (cell.value instanceof Date || /^\d{4}-\d{2}-\d{2}$/.test(value))) {
        const date = new Date(value);
        if (!Number.isFinite(date.getTime())) return res.status(400).json({ error: "Enter a valid joining date." });
        edited = date;
      }
      if (field === "status") {
        const address = key(row, column);
        const day = dailyCells.get(address);
        attendanceEdits.set(address, { date: day.date, before: day.status, after: value });
      }
      cell.value = edited;
      if (field === "name" && cellLocations.name.mirrorRow && cellLocations.name.mirrorColumn) {
        sheet.getCell(cellLocations.name.mirrorRow, cellLocations.name.mirrorColumn).value = edited;
      }
    }
    if (!changes.length) return res.json(workbookResponse(stored.record));
    recalculateWorkingDayTotals(workbook);
    const [records, closingBalances, probationEnds] = await Promise.all([
      listWorkbooks(), readPaidLeaveClosingBalances(), readPaidLeaveProbation(),
    ]);
    try {
      await applyWorkbookPaidLeaveBalances(workbook, stored.record.reportMonth, {
        records: records.filter((item) => ownerConfigured || item.createdBy === req.session.username).map(workbookResponse),
        closingBalances, probationEnds, validate: true,
        async loadWorkbook(id) {
          const historical = await readWorkbook(id);
          const report = new ExcelJS.Workbook();
          await report.xlsx.load(historical.buffer);
          return report;
        },
      });
    } catch (error) {
      return res.status(409).json({ error: error.message });
    }
    const buffer = await workbook.xlsx.writeBuffer();
    const record = await replaceDetailedWorkbook(req.params.id, stored.record.createdBy, buffer, stored.buffer);
    if (!record) return changed();
    res.locals.hrAttendanceActivity = {
      employee: { personId: employee.personId, name: employee.name },
      changes: [...attendanceEdits.values()].filter(({ before, after }) => before !== after),
    };
    return res.json(workbookResponse(record));
  }),
);

app.post(
  "/api/hr/workbooks/:id/simplified",
  requireAuthentication,
  requireRole("hr"),
  requireCsrfToken,
  express.raw({ type: workbookMimeType, limit: "25mb" }),
  asyncRoute(async (req, res) => {
    if (!workbookIdPattern.test(req.params.id)) {
      return res.status(404).json({ error: "Detailed report not found." });
    }
    if (!Buffer.isBuffer(req.body) || req.body.length === 0) {
      return res.status(400).json({ error: "The simplified workbook is empty or has an invalid content type." });
    }
    const source = await readWorkbook(req.params.id);
    if (
      !source ||
      (!ownerConfigured && source.record.createdBy !== req.session.username) ||
      (source.record.kind !== undefined && source.record.kind !== "detailed")
    ) {
      return res.status(404).json({ error: "Detailed report not found." });
    }
    const employeeCount = Number(req.get("x-employee-count"));
    if (!Number.isInteger(employeeCount) || employeeCount < 1 || employeeCount > 1000) {
      return res.status(400).json({ error: "The employee count is invalid." });
    }
    const record = await saveWorkbook(req.body, {
      kind: "simplified",
      reportMonth: source.record.reportMonth,
      employeeCount,
      createdBy: req.session.username,
      sourceReportId: source.record.id,
    });
    return res.status(201).json(workbookResponse(record));
  }),
);

app.put("/api/hr/wfh/camera-receiver-login", requireAuthentication, requireRole("hr"), requireCsrfToken,
  asyncRoute(async (req, res) => {
    const { personId, email } = req.body ?? {};
    if (typeof personId !== "string" || typeof email !== "string") {
      return res.status(400).json({ error: "Select an employee and enter their Tailscale login." });
    }
    return res.json({ email: await saveCameraReceiverLogin(personId, email) });
  }),
);

app.put("/api/hr/wfh/registered-email", requireAuthentication, requireRole("hr"), requireCsrfToken,
  asyncRoute(async (req, res) => {
    const { personId, email } = req.body ?? {};
    if (typeof personId !== "string" || typeof email !== "string") {
      return res.status(400).json({ error: "Select a roster employee and enter an email address." });
    }
    await saveRegisteredMeetEmail(personId, email.trim());
    res.json({ email: email.trim() });
  }),
);

app.get("/api/hr/paid-leave-probation", requireAuthentication, requireRole("hr"),
  asyncRoute(async (_req, res) => res.json(await readPaidLeaveProbation())),
);

app.put("/api/hr/paid-leave-probation/:personId", requireAuthentication, requireRole("hr"), requireCsrfToken,
  asyncRoute(async (req, res) => {
    const joiningDate = req.body?.joiningDate;
    const endDate = joiningDate === null ? null : probationEndFromJoiningDate(joiningDate);
    await savePaidLeaveProbation(req.params.personId, endDate);
    res.json({ endDate });
  }),
);

app.get(
  "/api/hr/paid-leave-closing-balances",
  requireAuthentication,
  requireRole("hr"),
  asyncRoute(async (_req, res) => res.json(await readPaidLeaveClosingBalances())),
);

app.get(
  "/api/hr/workbooks",
  requireAuthentication,
  requireRole("hr"),
  asyncRoute(async (req, res) => {
    const records = await listWorkbooks();
    res.json(records.filter((record) => ownerConfigured || record.createdBy === req.session.username).map(workbookResponse));
  }),
);

app.get("/api/hr/workbooks/:id/month-end-review", requireAuthentication, requireRole("hr"),
  asyncRoute(async (req, res) => {
    if (!workbookIdPattern.test(req.params.id)) return res.status(404).json({ error: "Workbook not found." });
    const stored = await readWorkbook(req.params.id);
    if (stored?.record.kind !== "simplified" || (!ownerConfigured && stored.record.createdBy !== req.session.username)) {
      return res.status(404).json({ error: "Simplified report not found." });
    }
    const { reportMonth, sourceReportId } = stored.record;
    const [attendance, mappings, settings, setup, source] = await Promise.all([
      listWfhAttendance(), listEmployeeMappings(), readWfhSettings(), readMeetSetup(),
      sourceReportId ? readWorkbook(sourceReportId) : null,
    ]);
    const names = new Map(mappings.map((entry) => [entry.personId, entry.employeeName]));
    const unmatched = new Map();
    const openSessions = [];
    const skippedWfh = [];
    const warnings = [];
    const entry = (name, date, reason) => ({ name, date, reason });
    for (const record of attendance) {
      if (record.source !== "GOOGLE_MEET" || !record.meetParticipantName ||
          !record.attendanceDate.startsWith(reportMonth + "-")) continue;
      unmatched.set(record.personId + ":" + record.attendanceDate,
        entry(record.meetParticipantName, record.attendanceDate, "Saved Meet record without an employee match."));
    }
    try {
      const token = setup && await refreshSavedMeetAccess(setup, updateMeetAuthorization);
      if (!token || !setup.meetingCode) throw new Error("Google Meet is disconnected.");
      const preview = await previewGoogleMeetAttendance({
        month: reportMonth, timeZone: settings.timeZone, mappings, meetingCode: setup.meetingCode,
        accessToken: token, includeUnmatched: true,
      });
      for (const row of preview.rows) {
        const name = row.employeeName ?? row.meetDisplayName ?? "Name unavailable";
        if (!row.personId) unmatched.set(meetAttendancePersonId(row) + ":" + row.attendanceDate,
          entry(name, row.attendanceDate, "Meet account without an employee match."));
        else unmatched.delete(meetAttendancePersonId({ ...row, personId: null }) + ":" + row.attendanceDate);
        if (!row.checkOutAt) openSessions.push(entry(name, row.attendanceDate, "Google Meet has not reported a leave time."));
      }
    } catch {
      warnings.push("Google Meet could not be checked. Saved unmatched records are still shown.");
    }
    if (!source || source.record.kind === "simplified" ||
        (!ownerConfigured && source.record.createdBy !== req.session.username)) {
      warnings.push("The source detailed workbook is unavailable. Skipped WFH entries could not be checked.");
    } else {
      try {
        const workbook = new ExcelJS.Workbook();
        await workbook.xlsx.load(source.buffer);
        const proposals = previewWfhWorkbookSync(workbook, attendance, { reportMonth, timeZone: settings.timeZone });
        for (const proposal of proposals) {
          if (proposal.alreadySynced) continue;
          skippedWfh.push(entry(proposal.employee?.name ?? names.get(proposal.personId) ?? proposal.personId,
            proposal.attendanceDate, proposal.conflict ?? "Saved WFH entry has not been synced into this report."));
        }
      } catch {
        warnings.push("The source detailed workbook could not be checked for skipped WFH entries.");
      }
    }
    res.setHeader("Cache-Control", "private, no-store");
    return res.json({ reportMonth, unmatched: [...unmatched.values()], openSessions, skippedWfh, warnings });
  }),
);

app.post(
  "/api/hr/workbooks/:id/publish",
  requireAuthentication,
  requireRole("hr"),
  requireCsrfToken,
  asyncRoute(async (req, res) => {
    if (!workbookIdPattern.test(req.params.id)) {
      return res.status(404).json({ error: "Workbook not found." });
    }
    const workbook = await readWorkbook(req.params.id);
    if (!workbook || (!ownerConfigured && workbook.record.createdBy !== req.session.username)) {
      return res.status(404).json({ error: "Workbook not found." });
    }
    if (workbook.record.kind !== "simplified") {
      return res.status(409).json({ error: "Only simplified reports can be published to admin." });
    }
    if (workbook.record.stale === true) {
      return res.status(409).json({ error: "This simplified draft is stale. Regenerate it from the updated detailed report before publishing." });
    }
    const record = await publishWorkbook(req.params.id, workbook.record.createdBy);
    if (!record) return res.status(404).json({ error: "Workbook not found." });
    return res.json(workbookResponse(record));
  }),
);

app.get(
  "/api/workbooks",
  requireAuthentication,
  requireRole("admin"),
  asyncRoute(async (_req, res) => {
    const records = await listWorkbooks();
    res.json(records.filter(isPublishedSimplified).map(workbookResponse));
  }),
);

app.get(
  "/api/workbooks/:id/download",
  requireAuthentication,
  requireRole("admin"),
  asyncRoute(async (req, res) => {
    if (!workbookIdPattern.test(req.params.id)) {
      return res.status(404).json({ error: "Workbook not found." });
    }
    const storedWorkbook = await readWorkbook(req.params.id);
    if (!storedWorkbook || !isPublishedSimplified(storedWorkbook.record)) {
      return res.status(404).json({ error: "Workbook not found." });
    }

    res.setHeader("Content-Type", workbookMimeType);
    res.setHeader("Content-Disposition", `attachment; filename="${storedWorkbook.record.filename}"`);
    res.send(storedWorkbook.buffer);
  }),
);

app.get(
  "/api/hr/workbooks/:id/preview",
  requireAuthentication,
  requireRole("hr"),
  asyncRoute(async (req, res) => {
    if (!workbookIdPattern.test(req.params.id)) {
      return res.status(404).json({ error: "Workbook not found." });
    }
    const storedWorkbook = await readWorkbook(req.params.id);
    if (!storedWorkbook || (!ownerConfigured && storedWorkbook.record.createdBy !== req.session.username)) {
      return res.status(404).json({ error: "Workbook not found." });
    }

    res.setHeader("Content-Type", workbookMimeType);
    res.setHeader("Cache-Control", "private, no-store");
    return res.send(storedWorkbook.buffer);
  }),
);

app.post(
  "/api/hr/workbooks/:id/sync-wfh",
  requireAuthentication,
  requireRole("hr"),
  requireCsrfToken,
  asyncRoute(async (req, res) => {
    const { attendanceIds, updatedAt } = req.body ?? {};
    if ((attendanceIds !== undefined && (!Array.isArray(attendanceIds) || !attendanceIds.length || attendanceIds.length > 3000 ||
        attendanceIds.some((id) => typeof id !== "string" || !workbookIdPattern.test(id)))) ||
        !(updatedAt === null || typeof updatedAt === "string")) {
      return res.status(400).json({ error: "Invalid WFH sync request." });
    }
    const stored = await readWorkbook(req.params.id);
    const record = stored?.record;
    if (!record || !canSyncWfh(record) ||
        (!ownerConfigured && record.createdBy !== req.session.username)) {
      return res.status(404).json({ error: "Detailed draft report not found." });
    }
    const changed = () => res.status(409).json({ error: "The workbook changed. Refresh Saved reports and sync WFH again." });
    if ((record.updatedAt ?? null) !== updatedAt) return changed();

    const startedAt = new Date().toISOString();
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(stored.buffer);
    const [attendance, settings] = await Promise.all([listWfhAttendance(), readWfhSettings()]);
    const preview = previewWfhWorkbookSync(workbook, attendance, {
      reportMonth: record.reportMonth, timeZone: settings.timeZone,
    });
    const selected = attendanceIds === undefined ? null : new Set(attendanceIds);
    const approved = preview.filter(({ record: entry, conflict }) => !conflict && (!selected || selected.has(entry.id)));
    if (selected && approved.length !== selected.size) {
      return res.status(409).json({ error: "Some approved WFH records changed. Reopen the sync preview." });
    }
    const keys = new Set(approved.map(({ personId, attendanceDate }) => personId + String.fromCharCode(0) + attendanceDate));
    const { applied, formatted, alreadySynced, conflicts } = applyWfhWorkbookSync(workbook, preview, keys);
    if (applied || formatted) {
      const [records, closingBalances, probationEnds] = await Promise.all([
        listWorkbooks(), readPaidLeaveClosingBalances(), readPaidLeaveProbation(),
      ]);
      try {
        await applyWorkbookPaidLeaveBalances(workbook, record.reportMonth, {
          records: records.filter((item) => ownerConfigured || item.createdBy === req.session.username).map(workbookResponse),
          closingBalances, probationEnds, validate: true,
          async loadWorkbook(id) {
            const historical = await readWorkbook(id);
            const report = new ExcelJS.Workbook();
            await report.xlsx.load(historical.buffer);
            return report;
          },
        });
      } catch (error) {
        return res.status(409).json({ error: error.message });
      }
      const buffer = await workbook.xlsx.writeBuffer();
      if (!(await replaceDetailedWorkbook(record.id, record.createdBy, buffer, stored.buffer))) return changed();
    }
    const completedAt = new Date().toISOString();
    await appendWfhSyncHistory({ startedAt, completedAt, status: "COMPLETED", source: "DAYMARK_MANUAL", recordsProcessed: applied });
    await writeWfhSettings({ ...(await readWfhSettings()), lastSuccessfulSynchronizationAt: completedAt });
    return res.json({ applied, formatted, alreadySynced, conflictCount: conflicts.length, matchedCount: preview.length });
  }),
);

app.delete(
  "/api/hr/workbooks/:id",
  requireAuthentication,
  requireRole("hr"),
  requireCsrfToken,
  asyncRoute(async (req, res) => {
    if (!workbookIdPattern.test(req.params.id)) {
      return res.status(404).json({ error: "Workbook not found." });
    }
    const editor = ownerConfigured ? (await readWorkbook(req.params.id))?.record.createdBy : req.session.username;
    const deleted = await deleteWorkbook(req.params.id, editor);
    if (!deleted) return res.status(404).json({ error: "Workbook not found." });
    return res.json({ ok: true });
  }),
);

if (production) {
  const distributionDirectory = path.join(projectDirectory, "dist");
  app.use(express.static(distributionDirectory, { index: false }));
  app.get("/", asyncRoute(async (_req, res) => {
    await fs.access(path.join(distributionDirectory, "index.html"));
    res.sendFile(path.join(distributionDirectory, "index.html"));
  }));
}

app.use((_req, res) => res.status(404).json({ error: "Not found." }));
app.use((error, _req, res, next) => {
  if (res.headersSent) return next(error);
  if (error.type === "entity.too.large") {
    return res.status(413).json({ error: "The generated workbook is larger than the 25 MB limit." });
  }
  console.error("Request failed:", error.message);
  return res.status(500).json({
    error: production ? "The request could not be completed." : error.message,
  });
});

await ensureStorage();
ownerConfigured = (await readUsers()).some((user) => user.role === "owner");
const rememberedSessions = await readSessions();
const activeRememberedSessions = rememberedSessions.filter((session) => session.expiresAt > Date.now());
for (const session of activeRememberedSessions) {
  const { key, ...sessionData } = session;
  sessions.set(key, sessionData);
}
if (activeRememberedSessions.length !== rememberedSessions.length) {
  await writeSessions(activeRememberedSessions);
}
app.listen(port, host, () => {
  if (!viewerMode) {
    setTimeout(() => { void archiveMeetAttendance(); }, 15_000).unref();
    setInterval(() => { void archiveMeetAttendance(); }, 60_000).unref();
  }
  console.log(`Daymark server listening on http://localhost:${port}`);
  if (host === "0.0.0.0") {
    const addresses = Object.values(os.networkInterfaces())
      .flatMap((interfaces) => interfaces ?? [])
      .filter((network) => network.family === "IPv4" && !network.internal)
      .map((network) => network.address);
    for (const address of addresses) {
      console.log(`Other devices on the trusted network: http://${address}:${port}`);
    }
  }
  if (production && !process.env.DATA_DIR) {
    console.warn("Set DATA_DIR to a persistent volume before production deployment.");
  }
});
