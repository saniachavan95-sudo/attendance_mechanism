import assert from "node:assert/strict";
import { test } from "node:test";
import { calculateCameraOffByDay, summarizeCameraCoverage } from "../src/camera-off.js";
import {
  consolidateAttendanceSessions,
  getAttendanceProvider,
} from "../server/wfh-providers.js";

const cameraEvent = (sessionId, eventAt, state, source = "MOCK_SIMULATED") => ({
  personId: "P-TEST",
  sessionId,
  eventAt,
  state,
  source,
});

test("camera OFF calculations enforce a strict threshold and ignore open simulations", () => {
  const exactlyAllowed = calculateCameraOffByDay([
    cameraEvent("S1", "2026-12-09T03:30:00.000Z", "OFF"),
    cameraEvent("S1", "2026-12-09T04:30:00.000Z", "ON"),
  ], { simulation: true, now: new Date("2026-12-09T05:00:00.000Z") })[0];
  assert.equal(exactlyAllowed.actualDurationSeconds, 3600);
  assert.equal(exactlyAllowed.exceeded, false);
  assert.equal(exactlyAllowed.thresholdCrossedAt, null);

  const exceeded = calculateCameraOffByDay([
    cameraEvent("S1", "2026-12-09T03:30:00.000Z", "OFF"),
    cameraEvent("S1", "2026-12-09T04:30:02.000Z", "ON"),
  ], { simulation: true, now: new Date("2026-12-09T05:00:00.000Z") })[0];
  assert.equal(exceeded.actualDurationSeconds, 3602);
  assert.equal(exceeded.excessDurationSeconds, 2);
  assert.equal(exceeded.exceeded, true);
  assert.equal(exceeded.thresholdCrossedAt, "2026-12-09T04:30:01.000Z");

  const ongoing = calculateCameraOffByDay([
    cameraEvent("S2", "2026-12-09T03:30:00.000Z", "OFF"),
  ], { simulation: true, now: new Date("2026-12-09T03:40:00.000Z") });
  assert.deepEqual(ongoing, []);
});

test("camera OFF intervals merge overlap, split on IST boundaries, and stop at unknown coverage", () => {
  const overlapping = calculateCameraOffByDay([
    cameraEvent("S1", "2026-12-09T03:30:00.000Z", "OFF"),
    cameraEvent("S1", "2026-12-09T04:10:00.000Z", "ON"),
    cameraEvent("S2", "2026-12-09T03:50:00.000Z", "OFF"),
    cameraEvent("S2", "2026-12-09T04:30:00.000Z", "ON"),
  ], { simulation: true, now: new Date("2026-12-09T05:00:00.000Z") })[0];
  assert.equal(overlapping.actualDurationSeconds, 3600);
  assert.equal(overlapping.intervals.length, 1);

  const unknown = calculateCameraOffByDay([
    cameraEvent("S3", "2026-12-09T03:30:00.000Z", "OFF"),
    cameraEvent("S3", "2026-12-09T03:45:00.000Z", "UNKNOWN"),
    cameraEvent("S3", "2026-12-09T04:00:00.000Z", "DISCONNECTED"),
  ], { simulation: true, now: new Date("2026-12-09T05:00:00.000Z") })[0];
  assert.equal(unknown.actualDurationSeconds, 900);
  assert.deepEqual(summarizeCameraCoverage([
    cameraEvent("S3", "2026-12-09T03:45:00.000Z", "UNKNOWN"),
    cameraEvent("S3", "2026-12-09T04:00:00.000Z", "DISCONNECTED"),
    cameraEvent("S3", "2026-12-09T04:01:00.000Z", "MONITORING_UNAVAILABLE"),
  ]), {
    cameraOn: 0,
    cameraOff: 0,
    unknown: 1,
    disconnected: 1,
    monitoringUnavailable: 1,
  });

  const boundary = calculateCameraOffByDay([
    cameraEvent("S4", "2026-12-08T18:29:00.000Z", "OFF"),
    cameraEvent("S4", "2026-12-08T18:31:00.000Z", "ON"),
  ], { simulation: true, now: new Date("2026-12-08T18:45:00.000Z") });
  assert.deepEqual(boundary.map((day) => [day.attendanceDate, day.actualDurationSeconds]), [
    ["2026-12-08", 60],
    ["2026-12-09", 60],
  ]);
});

test("attendance providers consolidate duplicate sessions and preserve pending overnight checkout", async () => {
  const sessions = [
    { checkInAt: "2026-12-08T19:30:00.000Z", checkOutAt: "2026-12-09T04:30:00.000Z" },
    { checkInAt: "2026-12-08T20:00:00.000Z", checkOutAt: null },
    { checkInAt: "2026-12-09T20:00:00.000Z", checkOutAt: null },
  ];
  assert.deepEqual(consolidateAttendanceSessions(sessions), [
    {
      attendanceDate: "2026-12-09",
      checkInAt: "2026-12-08T19:30:00.000Z",
      checkOutAt: "2026-12-09T04:30:00.000Z",
      status: "WFH",
      sessionCount: 2,
      hasPendingCheckout: false,
    },
    {
      attendanceDate: "2026-12-10",
      checkInAt: "2026-12-09T20:00:00.000Z",
      checkOutAt: null,
      status: "WFH",
      sessionCount: 1,
      hasPendingCheckout: true,
    },
  ]);
  assert.equal(getAttendanceProvider("MOCK").name, "MOCK");
  assert.equal(getAttendanceProvider("GOOGLE_MEET").enabled, false);
  await assert.rejects(getAttendanceProvider("GOOGLE_MEET").getSessions(), /disabled/);
});

test("live OFF time requires matching session bounds and expires during heartbeat gaps", () => {
  const at = (time) => "2026-12-09T" + time + "Z";
  const events = ["03:29:30", "03:30:20", "03:30:50", "03:40:00"].map((time) =>
    cameraEvent("S1", at(time), "OFF", "LIVE_TEST")
  );
  events.push(cameraEvent("S1", at("03:42:00"), "ON", "LIVE_TEST"));
  events.push(cameraEvent("S1", at("03:30:00"), "OFF"));
  const now = at("10:00:00");
  assert.deepEqual(calculateCameraOffByDay(events, { now }), []);
  const session = {
    personId: "P-TEST", sessionId: "S1", source: "LIVE_TEST",
    checkInAt: at("03:30:00"), checkOutAt: at("03:40:20"),
  };
  const [day] = calculateCameraOffByDay(events, { now, sessions: [session] });
  assert.deepEqual(day.intervals.map((interval) => interval.durationSeconds), [90, 20]);
  const [ongoing] = calculateCameraOffByDay(events, {
    now: at("03:31:00"),
    sessions: [{ ...session, checkOutAt: null }],
  });
  assert.equal(ongoing.actualDurationSeconds, 40);
  assert.equal(ongoing.intervals[0].endAt, null);
});
