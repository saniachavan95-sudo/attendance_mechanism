import test from "node:test";
import assert from "node:assert/strict";
import { mkdtemp, rm } from "node:fs/promises";
import path from "node:path";
import { tmpdir } from "node:os";
import { createEmployeeMapping, linkMeetAccountsByName, listEmployeeMappings, resetMeetRosterLinks } from "../server/storage.js";

test("Meet auto-link saves only unique full-name matches without replacing existing links", async () => {
  const previous = process.env.DATA_DIR;
  const data = await mkdtemp(path.join(tmpdir(), "daymark-meet-auto-link-"));
  process.env.DATA_DIR = data;
  try {
    const employees = [
      ["01", "New Employee", null],
      ["02", "Already Linked", "users/20"],
      ["03", "Duplicate Name", null],
      ["04", "Duplicate Name", null],
      ["05", "Shared Account Name", null],
      ["06", "Competing Account Name", null],
      ["07", "Account Already Used", null],
    ];
    for (const [personId, employeeName, externalIdentityRef] of employees) {
      await createEmployeeMapping({ personId, employeeName, externalIdentityRef, wfhTrackingEnabled: true });
    }
    const observations = [
      ["users/10", "NEW  Employee"], ["users/10", "New Employee"],
      ["users/21", "Already Linked"], ["users/30", "Duplicate Name"],
      ["users/50", "Shared Account Name"], ["users/50", "RupeeBiz Support"],
      ["users/60", "Competing Account Name"], ["users/61", "Competing Account Name"],
      ["users/20", "Account Already Used"], ["users/70", "RupeeBiz Support"],
    ].map(([user, displayName]) => ({ user, displayName }));
    const parallel = await Promise.all([linkMeetAccountsByName(observations), linkMeetAccountsByName(observations)]);
    assert.deepEqual(parallel.map((item) => item.linkedCount), [1, 0]);
    const saved = await listEmployeeMappings();
    assert.deepEqual(saved.map(({ externalIdentityRef }) => externalIdentityRef),
      ["users/10", "users/20", null, null, null, null, null]);
    const reset = await resetMeetRosterLinks();
    assert.equal(reset.cleared, 2);
    assert.ok((await listEmployeeMappings()).every((row) => row.externalIdentityRef === null && row.wfhTrackingEnabled));
    const earlier = { user: "users/10", displayName: "New Employee", checkInAt: new Date(Date.parse(reset.resetAt) - 1000).toISOString() };
    assert.equal((await linkMeetAccountsByName([earlier])).linkedCount, 0);
    assert.equal((await linkMeetAccountsByName([{ ...earlier, checkInAt: reset.resetAt }])).linkedCount, 1);
  } finally {
    if (previous === undefined) delete process.env.DATA_DIR;
    else process.env.DATA_DIR = previous;
    await rm(data, { recursive: true, force: true });
  }
});

