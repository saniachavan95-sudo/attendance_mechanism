import { createHash, randomBytes, randomUUID } from "node:crypto";
import { updateCameraTeam, readCameraTeam, upsertHrNotification, listHrNotifications } from "./storage.js";
const digest = (value) => createHash("sha256").update(value).digest("hex");
const secret = () => randomBytes(32).toString("hex");
const validSecret = (value) => typeof value === "string" && /^[a-f0-9]{64}$/.test(value);
const processMarker = randomUUID();
const offset = 19800000;
const dayMs = 86400000;
const dateOf = (time) => new Date(time + offset).toISOString().slice(0, 10);

export async function issueCameraCode(personId, meetingCode, now = Date.now()) {
  const code = secret();
  const expiresAt = now + 20 * 60000;
  await updateCameraTeam((records) => {
    const existing = records.find((record) => record.personId === personId);
    if (existing) existing.invite = { hash: digest(code), expiresAt };
    else records.push({ personId, invite: { hash: digest(code), expiresAt }, days: {} });
  });
  return { code, meetingCode, expiresAt: new Date(expiresAt).toISOString() };
}

export async function enrollCamera(code, now = Date.now()) {
  if (!validSecret(code)) return null;
  return updateCameraTeam((records) => {
    const hash = digest(code);
    const record = records.find((item) => item.invite?.hash === hash && item.invite.expiresAt > now);
    if (!record) return null;
    const token = secret();
    record.tokenHash = digest(token);
    delete record.invite;
    delete record.last;
    return { token };
  });
}

export async function revokeCamera(personId) {
  await updateCameraTeam((records) => {
    const record = records.find((item) => item.personId === personId);
    if (!record) return;
    delete record.invite;
    delete record.tokenHash;
    delete record.last;
  });
}

export async function cameraTeamStatus(now = Date.now()) {
  return (await readCameraTeam()).filter((record) => record.tokenHash || record.invite?.expiresAt > now)
    .map(({ personId, tokenHash, last }) => ({
      personId, enrolled: Boolean(tokenHash),
      lastUpdateAt: Number.isFinite(last?.at) ? new Date(last.at).toISOString() : null,
      connected: Boolean(tokenHash && last?.processMarker === processMarker && now - last.at <= 15000 && last.state !== "DISCONNECTED"),
    }));
}

export async function teamCameraHeartbeat(token, body, meetingCode, mappings, settings, now = Date.now()) {
  if (!validSecret(token)) return 401;
  if (!meetingCode || body?.meetingCode !== meetingCode || typeof body.sessionId !== "string"
    || !/^[a-f0-9-]{36}$/.test(body.sessionId)
    || !["ON", "OFF", "UNKNOWN", "DISCONNECTED"].includes(body.state)) return 400;
  return updateCameraTeam((records) => {
    const hash = digest(token);
    const record = records.find((item) => item.tokenHash === hash);
    const employee = mappings.find((item) => item.personId === record?.personId
      && item.mappingStatus === "ACTIVE" && item.wfhTrackingEnabled);
    if (!employee) return 401;
    const previous = record.last;
    const continuous = previous?.processMarker === processMarker && previous.meetingCode === meetingCode && now >= previous.at && now - previous.at <= 15000;
    if (continuous && previous.sessionId !== body.sessionId && previous.state !== "DISCONNECTED") return 409;
    const today = dateOf(now);
    const earliest = dateOf(now - (settings.dataRetentionDays ?? 365) * dayMs);
    for (const date of Object.keys(record.days)) {
      if (date < earliest) delete record.days[date];
    }
    if (continuous && previous.sessionId === body.sessionId && previous.state === "OFF" && ["ON", "OFF", "DISCONNECTED"].includes(body.state)) {
      for (let start = previous.at; start < now;) {
        const date = dateOf(start);
        const end = Math.min(now, (Math.floor((start + offset) / dayMs) + 1) * dayMs - offset);
        const day = record.days[date] ??= { durationMs: 0 };
        day.durationMs += end - start;
        const threshold = (settings.dailyCameraOffAllowanceSeconds + 1) * 1000;
        if (!day.crossedAt && day.durationMs >= threshold) {
          day.crossedAt = new Date(end - (day.durationMs - threshold)).toISOString();
        }
        start = end;
      }
    }
    if (body.state === "ON" || body.state === "OFF") record.days[today] ??= { durationMs: 0 };
    record.last = { processMarker, at: now, sessionId: body.sessionId, state: body.state, meetingCode };
    const alerts = [];
    if (settings.hrCameraOffThresholdNotificationsEnabled) {
      for (const attendanceDate of [dateOf(now - dayMs), today]) {
        const day = record.days[attendanceDate];
        if (!day) continue;
        const actualDurationSeconds = Math.floor(day.durationMs / 1000);
        const allowedDurationSeconds = settings.dailyCameraOffAllowanceSeconds;
        if (actualDurationSeconds <= allowedDurationSeconds) continue;
        if (actualDurationSeconds === day.savedSeconds && allowedDurationSeconds === day.savedAllowance) continue;
        alerts.push({
          personId: record.personId, employeeName: employee.employeeName, attendanceDate,
          notificationType: "LIVE_CAMERA_OFF_THRESHOLD_EXCEEDED",
          message: "Tracked camera-off time exceeded the daily allowance.",
          actualDurationSeconds, allowedDurationSeconds,
          excessDurationSeconds: actualDurationSeconds - allowedDurationSeconds,
          thresholdCrossedAt: day.crossedAt ?? new Date(now).toISOString(),
        });
      }
    }
    return { status: 204, alerts };
  }, async (result, records) => {
    for (const alert of result.alerts ?? []) {
      await upsertHrNotification(alert);
      const day = records.find((record) => record.personId === alert.personId).days[alert.attendanceDate];
      day.savedSeconds = alert.actualDurationSeconds;
      day.savedAllowance = alert.allowedDurationSeconds;
    }
  }).then((result) => result.status ?? result);
}

export async function cameraOffTotalsForMeetRows(rows) {
  const [records, alerts] = await Promise.all([readCameraTeam(), listHrNotifications()]);
  const byEmployee = new Map(records.map(({ personId, days }) => [personId, days]));
  const historicalTotals = new Map(alerts.filter((item) => item.notificationType === "LIVE_CAMERA_OFF_THRESHOLD_EXCEEDED")
    .map((item) => [JSON.stringify([item.personId, item.attendanceDate]), item.actualDurationSeconds]));
  return rows.map((row) => {
    const day = byEmployee.get(row.personId)?.[row.attendanceDate];
    const historical = historicalTotals.get(JSON.stringify([row.personId, row.attendanceDate]));
    const tracked = day ? Math.floor(day.durationMs / 1000) : undefined;
    return { ...row, cameraOffSeconds: tracked === undefined && historical === undefined
      ? null : Math.max(tracked ?? 0, historical ?? 0) };
  });
}
