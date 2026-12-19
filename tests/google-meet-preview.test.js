import { missingCameraDataReason } from "../server/google-meet-preview.js";
import assert from "node:assert/strict";
import { test } from "node:test";
import { previewGoogleMeetAttendance } from "../server/google-meet-preview.js";

const date = "2026-12-10";
const args = { date, timeZone: "Asia/Kolkata", mappings: [] };

test("sample preview never contacts Google or uses employee mappings", async () => {
  const result = await previewGoogleMeetAttendance({
    ...args, sample: true, fetcher: () => assert.fail("Sample issued a network request"),
  });
  assert.deepEqual(result.rows.map(({ personId, sessionCount }) => [personId, sessionCount]), [
    ["DEMO-1", 2],
    [null, 1],
  ]);
  assert.equal(result.rows[1].meetDisplayName, "Unmapped Google account");
  await assert.rejects(previewGoogleMeetAttendance({ ...args, date: "2026-02-30", sample: true }), /valid attendance date/);
  await assert.rejects(previewGoogleMeetAttendance(args), /Configure/);
});

test("Meet preview reads one recurring code, groups reconnects, and skips anonymous users", async () => {
  const requests = [];
  const result = await previewGoogleMeetAttendance({
    ...args,
    meetingCode: "abc-defg-hij",
    accessToken: "test-token",
    mappings: [{ externalIdentityRef: "users/123", employeeName: "Test employee",
      personId: "P-1", mappingStatus: "ACTIVE", wfhTrackingEnabled: true }],
    fetcher: async (url, options) => {
      assert.equal(url.origin, "https://meet.googleapis.com");
      assert.equal(options.headers.Authorization, "Bearer test-token");
      assert.equal(options.method, undefined);
      requests.push(url);
      if (url.pathname === "/v2/conferenceRecords") {
        const filter = url.searchParams.get("filter");
        assert.match(filter, /space.meeting_code = "abc-defg-hij"/);
        return Response.json({ conferenceRecords: filter.includes("IS NULL") ? [] : [
          { name: "conferenceRecords/rec-1" },
        ] });
      }
      if (url.pathname.endsWith("/participants")) {
        return Response.json({ participants: [
          { name: "conferenceRecords/rec-1/participants/p-1", signedinUser: { user: "users/123", displayName: "TEST  employee" } },
          { name: "conferenceRecords/rec-1/participants/p-2", anonymousUser: {} },
        ] });
      }
      assert.ok(url.pathname.endsWith("/p-1/participantSessions"));
      return url.searchParams.has("pageToken") ? Response.json({ participantSessions: [
        { startTime: date + "T05:00:00Z" },
      ] }) : Response.json({
        nextPageToken: "next",
        participantSessions: [{ startTime: date + "T04:00:00.123456789Z", endTime: date + "T04:45:00Z" }],
      });
    },
  });
  assert.equal(requests.length, 5);
  assert.equal(result.skippedParticipants, 1);
  assert.deepEqual(result.rows, [{
    googleUser: "users/123", meetDisplayName: "TEST  employee", employeeName: "Test employee", personId: "P-1", attendanceDate: date,
    checkInAt: date + "T04:00:00.123Z", checkOutAt: null, sessionCount: 2,
    sessions: [
      { checkInAt: date + "T04:00:00.123Z", checkOutAt: date + "T04:45:00.000Z" },
      { checkInAt: date + "T05:00:00.000Z", checkOutAt: null },
    ],
  }]);
});

test("monthly preview spans multiple dates and validates the selected month", async () => {
  const result = await previewGoogleMeetAttendance({
    month: "2026-02", sample: true, fetcher: () => assert.fail("sample contacted Google"),
  });
  assert.deepEqual(result.rows.map(({ attendanceDate }) => attendanceDate), ["2026-02-01", "2026-02-02"]);
  await assert.rejects(previewGoogleMeetAttendance({ month: "2026-13", sample: true }), /valid attendance month/);
  await assert.rejects(previewGoogleMeetAttendance({ date, month: "2026-12", sample: true }), /valid attendance month/);
});

test("date range supports a single included day and rejects invalid, reversed, or mixed dates", async () => {
  const range = { fromDate: "2026-02-28", toDate: "2026-02-28", sample: true };
  const result = await previewGoogleMeetAttendance(range);
  assert.equal(result.rows.length, 2);
  assert.ok(result.rows.every((row) => row.attendanceDate === range.toDate));
  await assert.rejects(previewGoogleMeetAttendance({ ...range, toDate: "2026-02-27" }), /on or before/);
  await assert.rejects(previewGoogleMeetAttendance({ ...range, toDate: "2026-02-30" }), /valid attendance date/);
  await assert.rejects(previewGoogleMeetAttendance({ ...range, date: range.fromDate }), /one attendance period/);
});

test("live preview hides a mapped account when its Meet display name is different", async () => {
  const mappings = [{ externalIdentityRef: "users/123", employeeName: "Shruti Waghmare",
    personId: "P-1", mappingStatus: "ACTIVE", wfhTrackingEnabled: true }];
  const result = await previewGoogleMeetAttendance({
    ...args, meetingCode: "abc-defg-hij", accessToken: "fixture-token", mappings,
    fetcher: async (url) => {
      if (url.pathname.endsWith("/conferenceRecords")) return Response.json({ conferenceRecords: [{ name: "conferenceRecords/rec" }] });
      if (url.pathname.endsWith("/participants")) return Response.json({ participants: [
        { name: "conferenceRecords/rec/participants/shared", signedinUser: { user: "users/123", displayName: "RupeeBiz Support" } },
      ] });
      return Response.json({ participantSessions: [
        { startTime: date + "T04:00:00Z", endTime: date + "T05:00:00Z" },
      ] });
    },
  });
  assert.deepEqual(result.rows, []);
});

test("explains missing camera data using the Meet link and camera enrollment", () => {
  const mappings = [{
    personId: "15", employeeName: "Sample Person", externalIdentityRef: "users/123",
    mappingStatus: "ACTIVE", wfhTrackingEnabled: true,
  }];
  const linked = { personId: "15", googleUser: "users/123", meetDisplayName: "Sample Person" };
  assert.equal(missingCameraDataReason({ ...linked, cameraOffSeconds: 0 }, mappings, new Set()), null);
  assert.equal(missingCameraDataReason(linked, mappings, new Set()), "Camera extension not paired");
  assert.equal(missingCameraDataReason(linked, mappings, new Set(["15"])), "No usable camera updates for this date");
  assert.equal(missingCameraDataReason(linked, mappings, null), "Camera receiver unavailable");
  assert.equal(
    missingCameraDataReason({ ...linked, personId: null, googleUser: "users/456" }, mappings, new Set()),
    "Google account doesn't match the roster link",
  );
});