import { randomBytes, randomUUID, timingSafeEqual } from "node:crypto";
import { calculateCameraOffByDay } from "../src/camera-off.js";

const TEST_SECONDS = 10;
const TEST_LIFETIME_MS = 20 * 60 * 1000;
const HEARTBEAT_TIMEOUT_SECONDS = 15;
const SOURCE = "GOOGLE_MEET_LOCAL_TEST";
let pilot;

export function isLocalCameraRequest(req) {
  return ["127.0.0.1", "::1", "::ffff:127.0.0.1"].includes(req.socket.remoteAddress)
    && /^(?:localhost|127\.0\.0\.1|\[::1\])(?::\d+)?$/i.test(req.headers.host ?? "");
}

export function startCameraPilot({ personId, employeeName, meetingCode }, now = Date.now()) {
  pilot = {
    personId, employeeName, meetingCode,
    token: randomBytes(32).toString("hex"),
    expiresAt: now + TEST_LIFETIME_MS,
    events: [],
    notification: null,
  };
  return { token: pilot.token, meetingCode, expiresAt: new Date(pilot.expiresAt).toISOString() };
}

export function acceptCameraHeartbeat(token, { meetingCode, sessionId, state } = {}, notificationsEnabled, now = Date.now()) {
  if (!pilot || now >= pilot.expiresAt || typeof token !== "string" || !/^[a-f0-9]{64}$/.test(token)
    || !timingSafeEqual(Buffer.from(token), Buffer.from(pilot.token))) return 401;
  if (meetingCode !== pilot.meetingCode || !/^[a-f0-9-]{36}$/.test(sessionId)
    || !["ON", "OFF", "UNKNOWN", "DISCONNECTED"].includes(state)) return 400;

  if (pilot.sessionId !== sessionId || now - pilot.lastSeen > HEARTBEAT_TIMEOUT_SECONDS * 1000) {
    if (pilot.sessionId && pilot.sessionId !== sessionId
      && now - pilot.lastSeen <= HEARTBEAT_TIMEOUT_SECONDS * 1000
      && pilot.events.at(-1)?.state !== "DISCONNECTED") return 409;
    pilot.sessionId = sessionId;
    pilot.intervalId = randomUUID();
    pilot.checkInAt = new Date(now).toISOString();
    pilot.events = [];
  }
  if (now - pilot.lastSeen < 1000 && pilot.events.at(-1)?.state === state) return 204;
  if (pilot.events.length >= 1500) return 429;
  pilot.lastSeen = now;
  pilot.events.push({ personId: pilot.personId, sessionId: pilot.intervalId, eventAt: new Date(now).toISOString(), state, source: SOURCE });
  if (notificationsEnabled && !pilot.notification) {
    const day = calculateCameraOffByDay(pilot.events, {
      now: new Date(now),
      allowanceSeconds: TEST_SECONDS,
      heartbeatTimeoutSeconds: HEARTBEAT_TIMEOUT_SECONDS,
      sessions: [{ personId: pilot.personId, sessionId: pilot.intervalId, source: SOURCE, checkInAt: pilot.checkInAt }],
    }).find((entry) => entry.exceeded);
    if (day) {
      pilot.notification = {
        id: randomUUID(), personId: pilot.personId, employeeName: pilot.employeeName,
        attendanceDate: day.attendanceDate, allowedDurationSeconds: TEST_SECONDS,
        actualDurationSeconds: day.actualDurationSeconds, excessDurationSeconds: day.excessDurationSeconds,
        thresholdCrossedAt: day.thresholdCrossedAt, isRead: false, test: true,
      };
    }
  }
  return 204;
}

export function cameraPilotSnapshot(now = Date.now()) {
  const active = Boolean(pilot && now < pilot.expiresAt);
  return {
    active,
    connected: active && now - pilot.lastSeen <= HEARTBEAT_TIMEOUT_SECONDS * 1000
      && pilot.events.at(-1)?.state !== "DISCONNECTED",
    notifications: pilot?.notification ? [pilot.notification] : [],
  };
}

export function readCameraPilotNotification(id) {
  if (!pilot?.notification || pilot.notification.id !== id) return null;
  pilot.notification.isRead = true;
  return { ...pilot.notification };
}

export function stopCameraPilot() {
  pilot = undefined;
}
