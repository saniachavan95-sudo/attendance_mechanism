import { consolidateAttendanceSessions } from "./wfh-providers.js";

function timestamp(value) {
  if (typeof value !== "string" || !Number.isFinite(Date.parse(value))) {
    throw new Error("Google Meet returned an invalid session timestamp.");
  }
  return new Date(value).toISOString();
}

async function list(path, key, accessToken, signal, fetcher, filter) {
  const items = [];
  let pageToken;
  for (let page = 0; page < 10; page += 1) {
    const url = new URL("https://meet.googleapis.com/v2/" + path);
    if (filter) url.searchParams.set("filter", filter);
    if (pageToken) url.searchParams.set("pageToken", pageToken);
    const response = await fetcher(url, {
      headers: { Authorization: "Bearer " + accessToken },
      redirect: "error",
      signal,
    });
    if (response.status === 401) throw new Error("The Google access token is invalid or expired.");
    if (response.status === 429) throw new Error("Google Meet rate-limited this preview. Wait a minute and try again.");
    if (response.status === 403) throw new Error("The Google account could not read this meeting. Check its access and Meet permissions.");
    if (!response.ok) throw new Error("Google Meet could not return attendance. Try again.");
    const data = await response.json();
    items.push(...(data[key] ?? []));
    pageToken = data.nextPageToken;
    if (!pageToken) return items;
  }
  throw new Error("The test preview exceeded its page limit.");
}

const dayMs = 86_400_000;

function attendanceDateMs(date) {
  const time = Date.parse(date + "T00:00:00Z");
  if (typeof date !== "string" || !/^\d{4}-\d{2}-\d{2}$/.test(date)
    || !Number.isFinite(time) || new Date(time).toISOString().slice(0, 10) !== date) {
    throw new TypeError("Choose a valid attendance date.");
  }
  return time;
}

function previewPeriod(date, month, fromDate, toDate) {
  if (fromDate !== undefined || toDate !== undefined) {
    if (date !== undefined || month !== undefined) throw new TypeError("Choose one attendance period.");
    const start = attendanceDateMs(fromDate);
    const end = attendanceDateMs(toDate);
    if (start > end) throw new TypeError("From date must be on or before To date.");
    return { firstDate: fromDate, endDate: new Date(end + dayMs).toISOString().slice(0, 10) };
  }
  if (month !== undefined) {
    if (date !== undefined || !/^\d{4}-(0[1-9]|1[0-2])$/.test(month)) {
      throw new TypeError("Choose a valid attendance month.");
    }
    const firstDate = month + "-01";
    const next = new Date(firstDate + "T00:00:00Z");
    next.setUTCMonth(next.getUTCMonth() + 1);
    return { firstDate, endDate: next.toISOString().slice(0, 10) };
  }
  const start = attendanceDateMs(date);
  return { firstDate: date, endDate: new Date(start + dayMs).toISOString().slice(0, 10) };
}

export function normalizedMeetName(value) {
  return typeof value === "string" ? value.normalize("NFKC").trim().replace(/\s+/gu, " ").toLowerCase() : "";
}

export function missingCameraDataReason(row, mappings, enrolledIds) {
  if (row.cameraOffSeconds != null) return null;
  if (row.personId) {
    if (enrolledIds === null) return "Camera receiver unavailable";
    return enrolledIds.has(row.personId) ? "No usable camera updates for this date" : "Camera extension not paired";
  }
  if (!row.googleUser?.startsWith("users/")) return "Joined without a Google account";
  const active = mappings.filter((entry) => entry.mappingStatus === "ACTIVE");
  const identityMatch = active.find((entry) => entry.externalIdentityRef === row.googleUser);
  if (identityMatch) {
    return identityMatch.wfhTrackingEnabled ? "Meet display name doesn't match the roster" : "WFH tracking is disabled";
  }
  const names = new Set((row.meetDisplayName ?? "").split(" / ").map(normalizedMeetName).filter(Boolean));
  const nameMatches = active.filter((entry) => names.has(normalizedMeetName(entry.employeeName)) ||
    names.has(normalizedMeetName(entry.verifiedMeetDisplayName)));
  return nameMatches.length === 1 && nameMatches[0].externalIdentityRef
    ? "Google account doesn't match the roster link" : "Google account not linked to the roster";
}

function previewRows(sessions, period, timeZone, mappings, namedEmployeesOnly = false, includeUnmatched = false) {
  const dayFormat = new Intl.DateTimeFormat("en-CA", { timeZone, year: "numeric", month: "2-digit", day: "2-digit" });
  const byUser = Map.groupBy(sessions, (session) => session.user);
  const rows = [...byUser.entries()].flatMap(([user, entries]) => {
    const matches = mappings.filter((item) => item.externalIdentityRef === user &&
      item.mappingStatus === "ACTIVE" && item.wfhTrackingEnabled);
    const mapping = matches.length === 1 ? matches[0] : null;
    const employeeNames = new Set([mapping?.employeeName, mapping?.verifiedMeetDisplayName].map(normalizedMeetName).filter(Boolean));
    const matchedEntries = namedEmployeesOnly
      ? entries.filter((entry) => employeeNames.has(normalizedMeetName(entry.displayName)))
      : entries;
    const groups = [{ mapping, entries: matchedEntries }];
    if (namedEmployeesOnly && includeUnmatched) {
      const matched = new Set(matchedEntries);
      groups.push({ mapping: null, entries: entries.filter((entry) => !matched.has(entry)) });
    }
    return groups.flatMap(({ mapping, entries: visibleEntries }) => {
      const byDate = Map.groupBy(visibleEntries, ({ checkInAt }) => dayFormat.format(new Date(checkInAt)));
      return [...byDate.entries()].flatMap(([attendanceDate, dailyEntries]) => {
        if (attendanceDate < period.firstDate || attendanceDate >= period.endDate) return [];
        const times = dailyEntries.map(({ checkInAt, checkOutAt }) => ({ checkInAt, checkOutAt }))
          .sort((a, b) => a.checkInAt.localeCompare(b.checkInAt));
        const [day] = consolidateAttendanceSessions(times, timeZone);
        return [{
          googleUser: user,
          meetDisplayName: [...new Set(dailyEntries.map((entry) => entry.displayName).filter(Boolean))].join(" / ") || null,
          employeeName: mapping?.employeeName ?? null,
          personId: mapping?.personId ?? null,
          attendanceDate,
          checkInAt: day.checkInAt,
          checkOutAt: times.some((session) => session.checkOutAt === null) ? null : day.checkOutAt,
          sessionCount: day.sessionCount,
          sessions: times,
        }];
      });
    });
  });
  return rows.sort((a, b) => a.attendanceDate.localeCompare(b.attendanceDate));
}

async function collectInBatches(items, collect) {
  const results = [];
  for (let offset = 0; offset < items.length; offset += 6) {
    const batch = await Promise.all(items.slice(offset, offset + 6).map(collect));
    results.push(...batch.flat());
  }
  return results;
}

export async function previewGoogleMeetAttendance({
  date, month, fromDate, toDate, timeZone, mappings, meetingCode, accessToken, sample = false, fetcher = fetch, linkAccounts, includeUnmatched = false,
}) {
  const period = previewPeriod(date, month, fromDate, toDate);
  if (sample) {
    const exampleDate = month ? month + "-02" : period.firstDate;
    return {
      rows: previewRows([
        { user: "users/demo-1", displayName: "Sample Google account", checkInAt: period.firstDate + "T03:30:00Z", checkOutAt: period.firstDate + "T04:00:00Z" },
        { user: "users/demo-1", displayName: "Sample Google account", checkInAt: period.firstDate + "T04:05:00Z", checkOutAt: period.firstDate + "T05:00:00Z" },
        { user: "users/demo-2", displayName: "Unmapped Google account", checkInAt: exampleDate + "T03:45:00Z", checkOutAt: exampleDate + "T04:50:00Z" },
      ], period, "Asia/Kolkata", [
        { externalIdentityRef: "users/demo-1", employeeName: "Sample employee", personId: "DEMO-1",
          mappingStatus: "ACTIVE", wfhTrackingEnabled: true },
      ]),
      skippedParticipants: 0,
    };
  }

  if (!/^[a-z]{3}-[a-z]{4}-[a-z]{3}$/.test(meetingCode ?? "") || !accessToken) {
    throw new TypeError("Configure the WFH meeting code and a Google access token on the Daymark server before previewing live data.");
  }
  const signal = AbortSignal.timeout(date ? 20_000 : 60_000);
  const from = new Date(Date.parse(period.firstDate + "T00:00:00Z") - dayMs).toISOString();
  const until = new Date(Date.parse(period.endDate + "T00:00:00Z") + dayMs).toISOString();
  // Check overlapping conferences, including a recurring call that started the day before.
  const filter = 'space.meeting_code = "' + meetingCode + '" AND start_time < "' + until + '"';
  const [ended, active] = await Promise.all([
    list("conferenceRecords", "conferenceRecords", accessToken, signal, fetcher,
      filter + ' AND end_time > "' + from + '"'),
    list("conferenceRecords", "conferenceRecords", accessToken, signal, fetcher,
      filter + " AND end_time IS NULL"),
  ]);
  const conferences = [...new Map([...ended, ...active].map((item) => [item.name, item])).values()];
  let skippedParticipants = 0;
  const participants = await collectInBatches(conferences, async (conference) => {
    if (!/^conferenceRecords\/[\w-]+$/.test(conference.name)) {
      throw new Error("Google Meet returned an invalid conference reference.");
    }
    const records = await list(conference.name + "/participants", "participants", accessToken, signal, fetcher);
    return records.filter((participant) => {
      const valid = Boolean((participant.signedinUser?.user || includeUnmatched) &&
        participant.name?.startsWith(conference.name + "/participants/") &&
        /^conferenceRecords\/[\w-]+\/participants\/[\w-]+$/.test(participant.name));
      if (!valid) skippedParticipants += 1;
      return valid;
    });
  });
  const sessions = await collectInBatches(participants, async (participant) => {
    const entries = await list(participant.name + "/participantSessions", "participantSessions",
      accessToken, signal, fetcher, 'start_time >= "' + from + '" AND start_time < "' + until + '"');
    const { user, displayName } = participant.signedinUser ?? participant.anonymousUser ?? participant.phoneUser ?? {};
    return entries.map((session) => ({
      user: user ?? participant.name,
      displayName: typeof displayName === "string" ? displayName.trim() : null,
      checkInAt: timestamp(session.startTime),
      checkOutAt: session.endTime ? timestamp(session.endTime) : null,
    }));
  });
  if (linkAccounts) {
    const localDate = new Intl.DateTimeFormat("en-CA", { timeZone, year: "numeric", month: "2-digit", day: "2-digit" });
    const observations = sessions.filter(({ user, checkInAt }) => {
      const day = localDate.format(new Date(checkInAt));
      return user.startsWith("users/") && day >= period.firstDate && day < period.endDate;
    }).map(({ user, displayName, checkInAt }) => ({ user, displayName, checkInAt }));
    const linked = await linkAccounts(observations);
    return {
      rows: previewRows(sessions, period, timeZone, linked.mappings, true, includeUnmatched),
      skippedParticipants,
      autoLinkedEmployees: linked.linkedCount,
    };
  }
  return { rows: previewRows(sessions, period, timeZone, mappings, true, includeUnmatched), skippedParticipants };
}
