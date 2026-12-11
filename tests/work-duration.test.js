import assert from "node:assert/strict";
import { test } from "node:test";
import { hasMinimumWorkDuration } from "../src/work-duration.js";

test("requires at least nine hours between login and logout", () => {
  assert.equal(hasMinimumWorkDuration("08:00:00", "17:00:00"), true);
  assert.equal(hasMinimumWorkDuration("08:01:00", "17:00:00"), false);
  assert.equal(hasMinimumWorkDuration("08:00:00", "16:59:59"), false);
  assert.equal(hasMinimumWorkDuration(null, "17:00:00"), false);
});

test("supports Excel time values, full timestamps, and overnight shifts", () => {
  assert.equal(hasMinimumWorkDuration(8 / 24, 17 / 24), true);
  assert.equal(
    hasMinimumWorkDuration("2026-11-01T08:00:00", "2026-11-01T17:00:00"),
    true,
  );
  assert.equal(hasMinimumWorkDuration("10:00 PM", "7:00 AM"), true);
});
