const formatterCache = new Map();

function localDate(timestamp, timeZone) {
  let formatter = formatterCache.get(timeZone);
  if (!formatter) {
    formatter = new Intl.DateTimeFormat("en-CA", {
      timeZone,
      year: "numeric",
      month: "2-digit",
      day: "2-digit",
    });
    formatterCache.set(timeZone, formatter);
  }
  return formatter.format(new Date(timestamp));
}

function nextLocalMidnight(timestamp, date, timeZone) {
  let low = timestamp;
  let high = timestamp + 36 * 60 * 60 * 1000;
  if (localDate(high, timeZone) === date) return null;
  while (high - low > 1) {
    const middle = Math.floor((low + high) / 2);
    if (localDate(middle, timeZone) === date) low = middle;
    else high = middle;
  }
  return high;
}

function splitByAttendanceDate(interval, timeZone) {
  const segments = [];
  let cursor = Date.parse(interval.startAt);
  const end = interval.endAt === null ? Date.parse(interval.calculationEndAt) : Date.parse(interval.endAt);
  while (cursor < end) {
    const date = localDate(cursor, timeZone);
    const midnight = nextLocalMidnight(cursor, date, timeZone);
    const segmentEnd = midnight === null || midnight > end ? end : midnight;
    segments.push({
      personId: interval.personId,
      attendanceDate: date,
      startAt: new Date(cursor).toISOString(),
      endAt: interval.endAt === null && segmentEnd === end ? null : new Date(segmentEnd).toISOString(),
      calculationEndAt: new Date(segmentEnd).toISOString(),
      durationSeconds: Math.floor((segmentEnd - cursor) / 1000),
      source: interval.source,
      eventIds: interval.eventIds,
    });
    cursor = segmentEnd;
  }
  return segments;
}

function mergeDateIntervals(intervals) {
  const sorted = [...intervals].sort((a, b) => a.startAt.localeCompare(b.startAt));
  const merged = [];
  for (const interval of sorted) {
    const previous = merged.at(-1);
    const intervalEnd = interval.endAt ?? interval.calculationEndAt;
    const previousEnd = previous?.endAt ?? previous?.calculationEndAt;
    if (previous && Date.parse(interval.startAt) <= Date.parse(previousEnd)) {
      const end = Math.max(Date.parse(previousEnd), Date.parse(intervalEnd));
      previous.calculationEndAt = new Date(end).toISOString();
      previous.endAt = (previousEnd === previous.calculationEndAt && previous.endAt === null) ||
        (intervalEnd === previous.calculationEndAt && interval.endAt === null)
        ? null
        : new Date(end).toISOString();
      previous.durationSeconds = Math.floor((end - Date.parse(previous.startAt)) / 1000);
      previous.eventIds = [...new Set([...previous.eventIds, ...interval.eventIds])];
      if (previous.source !== interval.source) previous.source = "MULTIPLE";
    } else {
      merged.push({
        ...interval,
        calculationEndAt: interval.calculationEndAt ?? interval.endAt,
        eventIds: [...interval.eventIds],
      });
    }
  }
  return merged;
}

export function calculateCameraOffByDay(events, {
  now = new Date(),
  timeZone = "Asia/Kolkata",
  allowanceSeconds = 3600,
  sessions = [],
  heartbeatTimeoutSeconds = 60,
  simulation = false,
} = {}) {
  const nowMs = now instanceof Date ? now.getTime() : Date.parse(now);
  if (!Number.isFinite(nowMs) || !Number.isSafeInteger(allowanceSeconds) || allowanceSeconds < 0 ||
      !Number.isSafeInteger(heartbeatTimeoutSeconds) || heartbeatTimeoutSeconds <= 0) {
    throw new TypeError("The camera OFF calculation options are invalid.");
  }
  const keyFor = ({ personId, sessionId, source }) => JSON.stringify([personId, sessionId, source]);
  const bounds = new Map(sessions.map((session) => [keyFor(session), session]));
  const groups = new Map();
  for (const event of events) {
    if (!event || !["ON", "OFF", "UNKNOWN", "DISCONNECTED", "MONITORING_UNAVAILABLE"].includes(event.state)) {
      throw new TypeError("A camera event has an invalid state.");
    }
    const eventMs = Date.parse(event.eventAt);
    if (!Number.isFinite(eventMs) || eventMs > nowMs) continue;
    if ((event.source === "MOCK_SIMULATED") !== simulation) continue;
    const key = keyFor(event);
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(event);
  }

  const rawIntervals = [];
  for (const [key, sessionEvents] of groups) {
    const session = bounds.get(key);
    const sessionStart = simulation ? -Infinity : Date.parse(session?.checkInAt);
    const sessionEnd = session?.checkOutAt == null ? Infinity : Date.parse(session.checkOutAt);
    const cutoff = Math.min(nowMs, sessionEnd);
    if (!(sessionStart < cutoff)) continue;

    const sorted = [...sessionEvents].sort((a, b) => Date.parse(a.eventAt) - Date.parse(b.eventAt));
    let offEvents = [];
    let expiresAt = 0;
    const close = (end, open = false) => {
      if (!offEvents.length) return;
      const first = offEvents[0];
      if (end > Date.parse(first.eventAt)) {
        const endAt = new Date(end).toISOString();
        rawIntervals.push({
          personId: first.personId,
          startAt: new Date(first.eventAt).toISOString(),
          endAt: open ? null : endAt,
          calculationEndAt: endAt,
          source: first.source,
          eventIds: offEvents.map((event) => event.id).filter(Boolean),
        });
      }
      offEvents = [];
    };

    for (const event of sorted) {
      const eventMs = Date.parse(event.eventAt);
      if (eventMs < sessionStart || eventMs > cutoff) continue;
      if (offEvents.length && eventMs > expiresAt) close(expiresAt);
      if (event.state === "OFF") {
        offEvents.push(event);
        expiresAt = simulation ? Infinity : eventMs + heartbeatTimeoutSeconds * 1000;
      } else {
        if (offEvents.length) offEvents.push(event);
        close(eventMs);
      }
    }
    if (!simulation) {
      close(Math.min(cutoff, expiresAt), nowMs < sessionEnd && nowMs < expiresAt);
    }
  }

  const byPersonDate = new Map();
  for (const interval of rawIntervals) {
    for (const segment of splitByAttendanceDate(interval, timeZone)) {
      const key = `${segment.personId}\u0000${segment.attendanceDate}`;
      if (!byPersonDate.has(key)) byPersonDate.set(key, []);
      byPersonDate.get(key).push(segment);
    }
  }

  return [...byPersonDate.entries()].map(([key, intervals]) => {
    const [personId, attendanceDate] = key.split("\u0000");
    const mergedIntervals = mergeDateIntervals(intervals).map(({ calculationEndAt, ...interval }) => interval);
    const actualDurationSeconds = mergedIntervals.reduce((sum, interval) => sum + interval.durationSeconds, 0);
    let thresholdCrossedAt = null;
    if (actualDurationSeconds > allowanceSeconds) {
      let remaining = allowanceSeconds + 1;
      for (const interval of mergedIntervals) {
        if (remaining <= interval.durationSeconds) {
          thresholdCrossedAt = new Date(Date.parse(interval.startAt) + remaining * 1000).toISOString();
          break;
        }
        remaining -= interval.durationSeconds;
      }
    }
    return {
      personId,
      attendanceDate,
      intervals: mergedIntervals,
      actualDurationSeconds,
      allowedDurationSeconds: allowanceSeconds,
      excessDurationSeconds: Math.max(0, actualDurationSeconds - allowanceSeconds),
      exceeded: actualDurationSeconds > allowanceSeconds,
      thresholdCrossedAt,
    };
  }).sort((a, b) =>
    a.attendanceDate.localeCompare(b.attendanceDate) || a.personId.localeCompare(b.personId),
  );
}

export function summarizeCameraCoverage(events) {
  return events.reduce((summary, event) => {
    if (event.state === "ON") summary.cameraOn += 1;
    else if (event.state === "OFF") summary.cameraOff += 1;
    else if (event.state === "DISCONNECTED") summary.disconnected += 1;
    else if (event.state === "MONITORING_UNAVAILABLE") summary.monitoringUnavailable += 1;
    else summary.unknown += 1;
    return summary;
  }, { cameraOn: 0, cameraOff: 0, unknown: 0, disconnected: 0, monitoringUnavailable: 0 });
}
