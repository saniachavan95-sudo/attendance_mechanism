import assert from "node:assert/strict";
import { test } from "node:test";
import {
  APPROVED_HALF_DAY,
  approvedHalfDayBalanceUpdates,
  findAnnualPaidLeaveViolations,
  getFinancialYearStartYear,
} from "../src/paid-leaves.js";

function employee(personId, name, statuses) {
  return {
    personId,
    name,
    dailyAttendance: statuses.map((status) => ({ status })),
  };
}

test("assigns April through March reports to a financial year", () => {
  assert.equal(getFinancialYearStartYear("2026-03"), 2025);
  assert.equal(getFinancialYearStartYear("2026-04"), 2026);
  assert.throws(() => getFinancialYearStartYear("2026-13"), /report month is invalid/);
});

test("combines paid leave codes across reports and enforces each annual allowance", () => {
  const violations = findAnnualPaidLeaveViolations(
    [
      employee("E-1", "Asha", ["sl", "SL", "PL", "CL", "DL"]),
      employee("E-2", "Ben", ["SL", "SL", "SL", "SL"]),
    ],
    [
      employee("E-1", "Asha", ["SL", "SL", "SL", "PL", "PL", "PL", "PL", "PL", "PL", "PL", "CL", "CL", "CL", "CL", "CL", "CL", "CL", "DH", "DH", "DH", "DH", "DH", "DH", "DH"]),
      employee("E-2", "Ben", []),
    ],
  );

  assert.deepEqual(violations, [
    { employeeName: "Asha", code: "SL", category: "Sick Leave", used: 5, limit: 4 },
  ]);
});

test("allows the exact annual quotas for all paid leave categories", () => {
  const violations = findAnnualPaidLeaveViolations(
    [employee("E-1", "Asha", ["SL", "SL", "SL", "SL", "PL", "PL", "PL", "PL", "PL", "PL", "PL", "PL", "CL", "CL", "CL", "CL", "CL", "CL", "CL", "CL", "DL", "DL", "DL", "DL", "DH", "DH", "DH", "DH"])],
    [],
  );

  assert.deepEqual(violations, []);
});

test("combines legacy DH and DL entries under the same eight-day allowance", () => {
  const allowed = findAnnualPaidLeaveViolations(
    [employee("E-1", "Asha", ["DL", "DL", "DL", "DL"])],
    [employee("E-1", "Asha", ["DH", "DH", "DH", "DH"])],
  );
  assert.deepEqual(allowed, []);

  const exceeded = findAnnualPaidLeaveViolations(
    [employee("E-1", "Asha", ["DL", "DL", "DL", "DL", "DL"])],
    [employee("E-1", "Asha", ["DH", "DH", "DH", "DH"])],
  );
  assert.deepEqual(exceeded, [
    { employeeName: "Asha", code: "DL", category: "Declared Holiday", used: 9, limit: 8 },
  ]);
});

test("approved half days reduce the overall balance once and leave category quotas separate", () => {
  const old = { ...employee("E-1", "Asha", ["P"]), leaveBalance: 20 };
  const next = { ...employee("E-1", "Asha", [APPROVED_HALF_DAY]), leaveBalance: 20 };
  assert.deepEqual(approvedHalfDayBalanceUpdates([old], [next], []), [{ employee: next, remaining: 19.5 }]);
  const saved = { ...next, leaveBalance: 19.5 };
  assert.deepEqual(approvedHalfDayBalanceUpdates([saved], [saved], []), []);
  assert.deepEqual(approvedHalfDayBalanceUpdates([saved], [{ ...old, leaveBalance: 19.5 }], [])
    .map(({ remaining }) => remaining), [20]);

  const earlier = [employee("E-1", "Asha", Array(8).fill("PL"))];
  assert.equal(approvedHalfDayBalanceUpdates([old], [{ ...next, leaveBalance: null }], earlier)[0].remaining, 19.5);
  assert.deepEqual(findAnnualPaidLeaveViolations([next], earlier), []);
  const fullAllowance = [employee("E-1", "Asha", [
    ...Array(4).fill("SL"), ...Array(8).fill("PL"), ...Array(8).fill("CL"), ...Array(8).fill("DL"),
  ])];
  assert.deepEqual(findAnnualPaidLeaveViolations([next], fullAllowance), [
    { employeeName: "Asha", code: "TOTAL", category: "Total paid leave", used: 28.5, limit: 28 },
  ]);
});
