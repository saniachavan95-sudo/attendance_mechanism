import assert from "node:assert/strict";
import ExcelJS from "exceljs";
import { getWorkbookCellText } from "../src/workbook-preview.js";
import { hasMinimumWorkDuration } from "../src/work-duration.js";
import { test } from "node:test";
import {
  applyWfhWorkbookSync,
  meetRangeForWfhWorkbook,
  previewWfhWorkbookSync,
} from "../src/wfh-sync.js";

function makeDetailedWorkbook() {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Detailed");
  sheet.getCell("A4").value = "From: 2026-04-01 To: 2026-04-30";
  sheet.getCell(5, 1).value = "Person ID";
  sheet.getCell(5, 2).value = "P-100";
  sheet.getCell(5, 9).value = "Synthetic Employee";
  sheet.getCell(6, 1).value = "Date";
  sheet.getCell(8, 1).value = "Check-in1";
  sheet.getCell(9, 1).value = "Check-out1";
  sheet.getCell(10, 1).value = "Status";
  for (let day = 1; day <= 30; day += 1) {
    sheet.getCell(7, day + 1).value = day;
  }
  sheet.getCell(10, 33).value = 30;
  sheet.getCell(10, 36).value = 0;
  sheet.getCell(10, 39).value = "Synthetic Employee";
  sheet.getCell(8, 3).value = "10:00";
  sheet.getCell(10, 3).value = "P";
  sheet.getCell(10, 4).value = "PL";
  sheet.getCell(10, 5).value = "WO";
  return workbook;
}

const wfhRecord = (id, attendanceDate, checkInAt = "2026-04-01T03:30:00.000Z", checkOutAt = null) => ({
  id,
  personId: "P-100",
  attendanceDate,
  checkInAt,
  checkOutAt,
  status: "WFH",
  source: "DAYMARK_MANUAL",
  cameraOffDurationSeconds: 30,
  cameraOffIntervalRefs: ["cam-event-1"],
  monitoringCoverageStatus: "PARTIAL",
});

test("previews and applies WFH data by Person ID/date while preserving conflicts", () => {
  const workbook = makeDetailedWorkbook();
  const records = [
    wfhRecord("wfh-1", "2026-04-01"),
    wfhRecord("wfh-2", "2026-04-02", "2026-04-02T03:30:00.000Z"),
    wfhRecord("wfh-3", "2026-04-03", "2026-04-03T03:30:00.000Z"),
    wfhRecord("wfh-4", "2026-04-04", "2026-04-04T03:30:00.000Z"),
  ];
  const preview = previewWfhWorkbookSync(workbook, records, {
    reportMonth: "2026-04",
    selectedPersonIds: new Set(["P-100"]),
    cameraOffByDay: [{
      personId: "P-100",
      attendanceDate: "2026-04-01",
      actualDurationSeconds: 3601,
      allowedDurationSeconds: 3600,
      exceeded: true,
      excessDurationSeconds: 1,
      intervals: [{ startAt: "2026-04-01T03:30:00.000Z", endAt: null, durationSeconds: 3601 }],
    }],
  });
  assert.equal(preview.length, 4);
  assert.equal(preview[0].conflict, null);
  assert.match(preview[1].conflict, /biometric attendance/);
  assert.equal(preview[1].officeAttendance, true);
  assert.match(preview[2].conflict, /Paid-leave/);
  assert.match(preview[3].conflict, /Weekly-off/);

  const summary = applyWfhWorkbookSync(
    workbook,
    preview,
    new Set(["P-100\u00002026-04-01"]),
  );
  assert.equal(summary.applied, 1);
  const sheet = workbook.worksheets[0];
  assert.equal(sheet.getCell(8, 2).value, 9 / 24);
  assert.equal(sheet.getCell(9, 2).value, null);
  assert.equal(sheet.getCell(10, 2).value, "WFH");
  assert.match(sheet.getCell(10, 2).note, /3601 seconds/);
  assert.equal(sheet.getCell(10, 34).value, 4);

  const repeatedPreview = previewWfhWorkbookSync(workbook, [records[0]], {
    reportMonth: "2026-04",
    selectedPersonIds: new Set(["P-100"]),
  });
  assert.equal(repeatedPreview[0].alreadySynced, true);
  const repeated = applyWfhWorkbookSync(
    workbook,
    repeatedPreview,
    new Set(["P-100\u00002026-04-01"]),
  );
  assert.equal(repeated.applied, 0);
  assert.equal(repeated.alreadySynced, 1);
  assert.equal(sheet.getCell(10, 34).value, 4);
});

test("synchronization refuses to overwrite an HR correction after a prior sync", () => {
  const workbook = makeDetailedWorkbook();
  const record = wfhRecord("wfh-1", "2026-04-01");
  const initialPreview = previewWfhWorkbookSync(workbook, [record], { reportMonth: "2026-04" });
  applyWfhWorkbookSync(workbook, initialPreview, new Set(["P-100\u00002026-04-01"]));
  workbook.worksheets[0].getCell(8, 2).value = "10:00";
  const correctedPreview = previewWfhWorkbookSync(workbook, [record], { reportMonth: "2026-04" });
  assert.match(correctedPreview[0].conflict, /Existing biometric attendance or HR-entered values/);
});

test("synchronization filters report month and selected employees and rejects missing check-in", () => {
  const workbook = makeDetailedWorkbook();
  const preview = previewWfhWorkbookSync(workbook, [
    wfhRecord("wfh-1", "2026-03-31"),
    wfhRecord("wfh-2", "2026-04-01", null),
  ], {
    reportMonth: "2026-04",
    selectedPersonIds: new Set(["P-OTHER"]),
  });
  assert.deepEqual(preview, []);

  const noCheckIn = previewWfhWorkbookSync(workbook, [
    { ...wfhRecord("wfh-3", "2026-04-01"), checkInAt: null },
  ], { reportMonth: "2026-04" });
  assert.match(noCheckIn[0].conflict, /no check-in/);
});

test("formats new and previously synced Excel times without changing their values", async () => {
  const workbook = makeDetailedWorkbook();
  const record = wfhRecord("wfh-night", "2026-04-01", "2026-04-01T16:30:00.000Z", "2026-04-02T02:00:00.000Z");
  const options = { reportMonth: "2026-04" };
  const approved = new Set(["P-100\u00002026-04-01"]);
  const sheet = workbook.worksheets[0];
  const sync = () => applyWfhWorkbookSync(workbook, previewWfhWorkbookSync(workbook, [record], options), approved);
  assert.equal(sync().applied, 1);
  const cells = [sheet.getCell("B8"), sheet.getCell("B9")];
  assert.deepEqual(cells.map((cell) => getWorkbookCellText(cell)), ["10:00 PM", "07:30 AM"]);
  const values = cells.map((cell) => cell.value);
  const total = sheet.getCell("AH10").value;
  cells.forEach((cell) => { cell.numFmt = "General"; });
  assert.equal(previewWfhWorkbookSync(workbook, [record], options)[0].needsTimeFormat, true);
  assert.equal(sync().formatted, 1);
  assert.deepEqual(cells.map((cell) => cell.value), values);
  assert.equal(sheet.getCell("AH10").value, total);
  assert.equal(sync().formatted, 0);

  const reopened = new ExcelJS.Workbook();
  await reopened.xlsx.load(await workbook.xlsx.writeBuffer());
  const reopenedSheet = reopened.worksheets[0];
  const checkIn = reopenedSheet.getCell("B8");
  const checkOut = reopenedSheet.getCell("B9");
  assert.deepEqual([getWorkbookCellText(checkIn), getWorkbookCellText(checkOut)], ["10:00 PM", "07:30 AM"]);
  assert.ok(hasMinimumWorkDuration(checkIn.value, checkOut.value));
  assert.equal(previewWfhWorkbookSync(reopened, [record], options)[0].alreadySynced, true);
});

test("Meet sync uses the workbook dates and keys records by employee and date", () => {
  const range = meetRangeForWfhWorkbook([
    { personId: "008", dailyAttendance: [{ date: "2026-11-05" }, { date: "2026-11-07" }, { date: "2026-12-01" }] },
    { personId: "100", dailyAttendance: [
      { date: "2026-11-06" },
      { date: "2026-11-07", status: "P", checkOut: "06:00 PM" },
    ] },
  ], "2026-11");
  assert.equal(range.fromDate, "2026-11-05");
  assert.equal(range.toDate, "2026-11-07");
  assert.ok(range.employeeDays.has(JSON.stringify(["008", "2026-11-07"])));
  assert.ok(!range.employeeDays.has(JSON.stringify(["100", "2026-11-07"])));
  assert.ok(!range.employeeDays.has(JSON.stringify(["008", "2026-12-01"])));
});
