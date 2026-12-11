function validTimestamp(value) {
  if (typeof value !== "string" || !/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d{1,3})?Z$/.test(value)) {
    return null;
  }
  const parsed = Date.parse(value);
  return Number.isFinite(parsed) ? new Date(parsed).toISOString() : null;
}

function localDate(value, timeZone) {
  return new Intl.DateTimeFormat("en-CA", {
    timeZone,
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
  }).format(new Date(value));
}

export function consolidateAttendanceSessions(sessions, timeZone = "Asia/Kolkata") {
  const grouped = new Map();
  for (const session of sessions) {
    if (
      !session ||
      typeof session !== "object" ||
      Array.isArray(session) ||
      Object.keys(session).some((key) => !["checkInAt", "checkOutAt"].includes(key))
    ) {
      throw new TypeError("An attendance session contains unsupported fields.");
    }
    const checkInAt = session.checkInAt == null ? null : validTimestamp(session.checkInAt);
    const checkOutAt = session.checkOutAt == null ? null : validTimestamp(session.checkOutAt);
    if ((!checkInAt && !checkOutAt) || (session.checkInAt && !checkInAt) || (session.checkOutAt && !checkOutAt)) {
      throw new TypeError("An attendance session contains an invalid timestamp.");
    }
    if (checkInAt && checkOutAt && Date.parse(checkOutAt) < Date.parse(checkInAt)) {
      throw new TypeError("An attendance session checkout cannot precede check-in.");
    }
    const attendanceDate = localDate(checkInAt ?? checkOutAt, timeZone);
    if (!grouped.has(attendanceDate)) grouped.set(attendanceDate, []);
    grouped.get(attendanceDate).push({ checkInAt, checkOutAt });
  }

  return [...grouped.entries()].map(([attendanceDate, dailySessions]) => {
    const checkIns = dailySessions.map((session) => session.checkInAt).filter(Boolean);
    const checkInAt = checkIns.length
      ? checkIns.sort((a, b) => Date.parse(a) - Date.parse(b))[0]
      : null;
    const checkOuts = dailySessions
      .map((session) => session.checkOutAt)
      .filter((timestamp) => timestamp && (!checkInAt || Date.parse(timestamp) >= Date.parse(checkInAt)));
    const checkOutAt = checkOuts.length
      ? checkOuts.sort((a, b) => Date.parse(b) - Date.parse(a))[0]
      : null;
    return {
      attendanceDate,
      checkInAt,
      checkOutAt,
      status: "WFH",
      sessionCount: dailySessions.length,
      hasPendingCheckout: checkInAt !== null && checkOutAt === null,
    };
  }).sort((a, b) => a.attendanceDate.localeCompare(b.attendanceDate));
}

export class DaymarkManualAttendanceProvider {
  name = "DAYMARK_MANUAL";
  enabled = true;

  normalizeSessions(sessions, timeZone) {
    return consolidateAttendanceSessions(sessions, timeZone);
  }
}

export class MockAttendanceProvider {
  name = "MOCK";
  enabled = true;

  constructor(sessions = []) {
    this.sessions = sessions.map((session) => ({ ...session }));
  }

  async getSessions({ personId, from, to }) {
    return this.sessions.filter((session) =>
      session.personId === personId &&
      session.checkInAt >= from &&
      session.checkInAt <= to,
    ).map((session) => ({ ...session }));
  }

  normalizeSessions(sessions, timeZone) {
    return consolidateAttendanceSessions(sessions, timeZone);
  }
}

export class GoogleMeetAttendanceProvider {
  name = "GOOGLE_MEET";
  enabled = false;

  async getSessions() {
    throw new Error("Google Meet attendance collection is disabled pending usage-permission review.");
  }
}

export function getAttendanceProvider(name) {
  if (name === "DAYMARK_MANUAL") return new DaymarkManualAttendanceProvider();
  if (name === "MOCK") return new MockAttendanceProvider();
  if (name === "GOOGLE_MEET") return new GoogleMeetAttendanceProvider();
  throw new TypeError("The configured attendance provider is unsupported.");
}
