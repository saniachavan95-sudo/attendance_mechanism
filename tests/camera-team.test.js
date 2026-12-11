import test from "node:test";
import assert from "node:assert/strict";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { spawnSync } from "node:child_process";
import { cameraOffTotalsForMeetRows, issueCameraCode, enrollCamera, revokeCamera, teamCameraHeartbeat } from "../server/camera-team.js";
import { listHrNotifications, updateHrNotification } from "../server/storage.js";

test("30 camera enrollments work concurrently, preserve daily alerts and can be revoked", async () => {
  const oldData = process.env.DATA_DIR;
  const directory = await mkdtemp(path.join(tmpdir(), "daymark-camera-team-"));
  process.env.DATA_DIR = directory;
  try {
    const time = Date.parse("2026-12-11T08:00:00Z");
    const meeting = "abc-defg-hij";
    const mappings = Array.from({ length: 30 }, (_, index) => ({
      personId: String(index + 1), employeeName: "Test employee " + (index + 1),
      mappingStatus: "ACTIVE", wfhTrackingEnabled: true,
    }));
    const settings = { dailyCameraOffAllowanceSeconds: 10, hrCameraOffThresholdNotificationsEnabled: true };
    const codes = await Promise.all(mappings.map(({ personId }) => issueCameraCode(personId, meeting, time)));
    const clients = await Promise.all(codes.map(({ code }) => enrollCamera(code, time)));
    assert.equal(new Set(clients.map(({ token }) => token)).size, 30);
    assert.equal(await enrollCamera(codes[0].code, time), null);
    const event = { meetingCode: meeting, sessionId: "01234567-89ab-4def-8012-3456789abcde", state: "OFF" };
    const tick = (client, delta, changes = {}) => teamCameraHeartbeat(
      client.token, { ...event, ...changes }, meeting, mappings, settings, time + delta,
    );
    assert.equal(await tick(clients[0], 0, { meetingCode: "xyz-abcd-efg" }), 400);
    for (const delta of [0, 5000, 10000]) {
      await Promise.all(clients.map((client) => tick(client, delta)));
    }
    assert.equal((await listHrNotifications()).length, 0);
    await Promise.all(clients.slice(0, 29).map((client) => tick(client, 15000)));
    await tick(clients[29], 30000);
    const alerts = await listHrNotifications();
    assert.equal(alerts.length, 29);
    assert.equal(new Set(alerts.map(({ personId }) => personId)).size, 29);
    assert.ok(alerts.every((alert) => alert.actualDurationSeconds === 15 && !alert.isRead));
    await updateHrNotification(alerts[0].id, { isRead: true });
    await tick(clients[0], 20000, { state: "ON" });
    assert.equal((await listHrNotifications()).find((item) => item.id === alerts[0].id).isRead, true);
    await revokeCamera(mappings[0].personId);
    assert.equal(await tick(clients[0], 25000), 401);
    const rows = await cameraOffTotalsForMeetRows([
      { personId: mappings[0].personId, attendanceDate: "2026-12-11" },
      { personId: mappings[29].personId, attendanceDate: "2026-12-11" },
      { personId: null, attendanceDate: "2026-12-11" },
    ]);
    assert.deepEqual(rows.map((row) => row.cameraOffSeconds), [20, 10, null]);
    const child = spawnSync(process.execPath, ["--input-type=module", "-e", `
      import assert from "node:assert/strict";
      import { listHrNotifications } from "./server/storage.js";
      import { cameraTeamStatus } from "./server/camera-team.js";
      const alerts = await listHrNotifications();
      assert.equal(alerts.length, 29);
      assert.ok(alerts.some((item) => item.isRead));
      assert.equal((await cameraTeamStatus()).filter((item) => item.enrolled).length, 29);
    `], { encoding: "utf8" });
    assert.equal(child.status, 0, child.stderr);
  } finally {
    if (oldData === undefined) delete process.env.DATA_DIR;
    else process.env.DATA_DIR = oldData;
    await rm(directory, { force: true, recursive: true });
  }
});

