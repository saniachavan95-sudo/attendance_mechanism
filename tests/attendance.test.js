import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { test } from "node:test";
import ExcelJS from "exceljs";
import {
  extractAttendanceData,
  fillAttendanceTemplate,
  recalculateWorkingDayTotals,
} from "../src/attendance.js";
import { calculateAfterLateWorkingDays, countScheduleLateMarks } from "../src/late-marks.js";
import { expectedCheckOutTime } from "../src/work-schedule.js";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");

function makeRawWorkbook(employeeCount = 1, dateCount = 30) {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Raw attendance");
  sheet.getCell("A4").value = "From: 2026-11-01 To: 2026-11-30";
  for (let employeeIndex = 0; employeeIndex < employeeCount; employeeIndex += 1) {
    const start = 6 + employeeIndex * 8;
    sheet.getCell(start, 1).value = "Person ID";
    sheet.getCell(start, 2).value = `ID-${employeeIndex + 1}`;
    sheet.getCell(start, 9).value = `Employee ${employeeIndex + 1}`;
    sheet.getCell(start, 16).value = "Operations";
    sheet.getCell(start, 23).value = new Date(Date.UTC(2020, 0, 1));
    sheet.getCell(start, 30).value = "Associate";
    const labels = ["Date", "Check-in1", "Check-out1", "Late", "Status", "Summary"];
    labels.forEach((label, index) => {
      sheet.getCell(start + index + 1, 1).value = label;
    });
    for (let day = 1; day <= dateCount; day += 1) {
      sheet.getCell(start + 1, day + 1).value = day;
      sheet.getCell(start + 2, day + 1).value = "08:00";
      sheet.getCell(start + 3, day + 1).value = "17:00";
      sheet.getCell(start + 4, day + 1).value = day <= 4 ? 1 : 0;
      sheet.getCell(start + 5, day + 1).value = "P";
    }
    sheet.getCell(start + 6, 2).value = "Weekend: 5; Leave: 2; Late: 4";
  }
  return workbook;
}

test("counts paired attendance days, including short shifts, as working days", () => {
  const data = extractAttendanceData(makeRawWorkbook(2));
  assert.equal(data.employees.length, 2);
  assert.equal(data.period.fileMonth, "2026-11");
  assert.equal(data.employees[0].workingDays, 30);
  assert.equal(data.employees[0].leaves, 2);
  assert.equal(data.employees[0].lateMarks, 4);
  assert.equal(data.employees[0].lateMarkHalfDays, 1);
});

test("subtracts late-mark half days from working days", () => {
  assert.equal(calculateAfterLateWorkingDays(21, 6), 20);
  assert.equal(calculateAfterLateWorkingDays(29, 6), 28);
});

test("uses a 10-minute check-in buffer and a 10:30 half-day threshold", () => {
  assert.equal(countScheduleLateMarks(["10:00"], ["19:00"], "10:00"), 0);
  assert.equal(countScheduleLateMarks(["10:10"], ["19:10"], "10:00"), 0);
  assert.equal(countScheduleLateMarks(["10:11"], ["19:11"], "10:00"), 1);
  assert.equal(countScheduleLateMarks(["10:30"], ["19:30"], "10:00"), 1);
  assert.equal(countScheduleLateMarks(["10:31"], ["19:31"], "10:00"), 3);
  assert.equal(expectedCheckOutTime("10:00"), "19:00");
});

test("late marks do not inflate working days beyond the days in the month", () => {
  const workbook = makeRawWorkbook();
  const sheet = workbook.worksheets[0];
  sheet.getCell(12, 2).value = "Weekend: 5; Leave: 2; Late: 0";
  for (let day = 1; day <= 30; day += 1) {
    sheet.getCell(8, day + 1).value = "13:00";
    sheet.getCell(9, day + 1).value = "22:00";
  }

  const employee = extractAttendanceData(workbook).employees[0];
  assert.equal(employee.lateMarks, 90);
  assert.equal(employee.lateMarkHalfDays, 30);
  assert.equal(employee.workingDays, 30);
  assert.equal(employee.afterLateWorkingDays, 15);
});

test("applies late-mark deduction after WFH is included in working days", () => {
  const workbook = makeRawWorkbook();
  const sheet = workbook.worksheets[0];
  sheet.getCell(12, 2).value = "Weekend: 5; Leave: 2; Late: 6";
  sheet.getCell(11, 2).value = "WFH";
  sheet.getCell(8, 2).value = null;
  sheet.getCell(9, 2).value = null;

  const employee = extractAttendanceData(workbook).employees[0];
  assert.equal(employee.workingDays, 30);
  assert.equal(employee.lateMarks, 6);
  assert.equal(employee.afterLateWorkingDays, 29);
});

test("counts each check-in day once, independent of shift length", () => {
  const workbook = makeRawWorkbook();
  const sheet = workbook.worksheets[0];
  sheet.getCell(9, 3).value = null;
  sheet.getCell(8, 4).value = null;
  sheet.getCell(8, 5).value = null;
  sheet.getCell(9, 5).value = null;
  sheet.getCell(8, 6).value = "08:01";

  const employee = extractAttendanceData(workbook).employees[0];
  assert.equal(employee.workingDays, 28);
  assert.equal(employee.lateMarks, 5);
});

test("counts WFH status as a working day even without timestamps", () => {
  const workbook = makeRawWorkbook();
  const sheet = workbook.worksheets[0];
  sheet.getCell(12, 2).value = "Weekend: 5; Leave: 2; Late: 0";
  sheet.getCell(11, 2).value = "WFH";
  sheet.getCell(8, 2).value = null;
  sheet.getCell(9, 2).value = null;

  const employee = extractAttendanceData(workbook).employees[0];
  assert.equal(employee.workingDays, 30);
});

test("does not double count WFH when valid timestamps are present", () => {
  const workbook = makeRawWorkbook();
  const sheet = workbook.worksheets[0];
  sheet.getCell(12, 2).value = "Weekend: 5; Leave: 2; Late: 0";
  sheet.getCell(11, 2).value = "WFH";

  const employee = extractAttendanceData(workbook).employees[0];
  assert.equal(employee.workingDays, 30);
});

test("tracks late marks separately from working days", async () => {
  const rawWorkbook = makeRawWorkbook();
  const rawSheet = rawWorkbook.worksheets[0];
  rawSheet.getCell(12, 2).value = "Weekend: 5; Leave: 2; Late: 8";
  for (let day = 4; day <= 30; day += 1) {
    rawSheet.getCell(8, day + 1).value = null;
    rawSheet.getCell(9, day + 1).value = null;
  }

  const attendanceData = extractAttendanceData(rawWorkbook);
  assert.equal(attendanceData.employees[0].workingDays, 3);
  assert.equal(attendanceData.employees[0].lateMarks, 8);

  const template = new ExcelJS.Workbook();
  await template.xlsx.load(await readFile(path.join(root, "public", "attendance-template.xlsx")));
  const report = fillAttendanceTemplate(template, attendanceData);
  const sheet = report.worksheets[0];
  assert.equal(sheet.getCell(10, 34).value, 3);
  assert.equal(sheet.getCell(10, 36).value, 8);
  recalculateWorkingDayTotals(report);
  assert.equal(sheet.getCell(10, 34).value, 3);
  assert.equal(sheet.getCell(10, 36).value, 8);
});

test("adds weekly offs and paid leave days to working days", async () => {
  const rawWorkbook = makeRawWorkbook();
  const rawSheet = rawWorkbook.worksheets[0];
  rawSheet.getCell(12, 2).value = "Weekend: 5; Leave: 2; Late: 8";
  for (let day = 4; day <= 30; day += 1) {
    rawSheet.getCell(8, day + 1).value = null;
    rawSheet.getCell(9, day + 1).value = null;
  }
  ["WO", "SL", "PL", "CL", "DH"].forEach((status, index) => {
    rawSheet.getCell(11, index + 5).value = status;
  });

  const attendanceData = extractAttendanceData(rawWorkbook);
  assert.equal(attendanceData.employees[0].workingDays, 8);
  assert.equal(attendanceData.employees[0].lateMarks, 8);

  const template = new ExcelJS.Workbook();
  await template.xlsx.load(await readFile(path.join(root, "public", "attendance-template.xlsx")));
  const report = fillAttendanceTemplate(template, attendanceData);
  const sheet = report.worksheets[0];
  assert.equal(sheet.getCell(10, 34).value, 8);
  assert.equal(sheet.getCell(10, 36).value, 8);
  recalculateWorkingDayTotals(report);
  assert.equal(sheet.getCell(10, 34).value, 8);
  assert.equal(sheet.getCell(10, 36).value, 8);
});

test("recalculates working-day totals after login and logout cells are edited", async () => {
  const rawWorkbook = makeRawWorkbook();
  rawWorkbook.worksheets[0].getCell(8, 7).value = null;
  rawWorkbook.worksheets[0].getCell(9, 7).value = null;
  const template = new ExcelJS.Workbook();
  await template.xlsx.load(await readFile(path.join(root, "public", "attendance-template.xlsx")));
  const report = fillAttendanceTemplate(template, extractAttendanceData(rawWorkbook));
  const sheet = report.worksheets[0];
  assert.equal(sheet.getCell(10, 34).value, 29);

  sheet.getCell(8, 32).value = "08:00";
  sheet.getCell(9, 32).value = "17:00";
  recalculateWorkingDayTotals(report);
  assert.equal(sheet.getCell(10, 34).value, 29);

  sheet.getCell(8, 7).value = "08:00";
  sheet.getCell(9, 7).value = "17:00";
  sheet.getCell(10, 2).value = "WFH";
  sheet.getCell(10, 3).value = "WO";
  recalculateWorkingDayTotals(report);

  assert.equal(sheet.getCell(10, 34).value, 30);
  assert.equal(sheet.getCell(10, 34).fill.fgColor.argb, "FFFFF0D1");
  assert.equal(sheet.getCell(10, 2).fill.fgColor.argb, "FFE2F0D9");
  assert.equal(sheet.getCell(10, 3).fill.fgColor.argb, "FFDDEBF7");
  assert.equal(sheet.getCell(10, 36).fill.fgColor.argb, "FFF4CCCC");
});

test("clears legacy bright-red fills when recalculating saved attendance", async () => {
  const rawWorkbook = makeRawWorkbook();
  const template = new ExcelJS.Workbook();
  await template.xlsx.load(await readFile(path.join(root, "public", "attendance-template.xlsx")));
  const report = fillAttendanceTemplate(template, extractAttendanceData(rawWorkbook));
  const sheet = report.worksheets[0];
  const checkInCell = sheet.getCell(8, 2);
  const checkOutCell = sheet.getCell(9, 2);
  checkInCell.value = null;
  checkOutCell.value = null;
  checkInCell.fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FFF14C4C" },
  };
  recalculateWorkingDayTotals(report);

  assert.equal(checkInCell.fill?.fgColor?.argb, undefined);
});

test("adds short shifts to late marks and recalculates half days after edits", async () => {
  const rawWorkbook = makeRawWorkbook();
  const rawSheet = rawWorkbook.worksheets[0];
  rawSheet.getCell(12, 2).value = "Weekend: 5; Leave: 2; Late: 2";
  rawSheet.getCell(8, 2).value = "08:01";
  rawSheet.getCell(8, 3).value = "08:01";

  const attendanceData = extractAttendanceData(rawWorkbook);
  assert.equal(attendanceData.employees[0].lateMarks, 4);
  assert.equal(attendanceData.employees[0].lateMarkHalfDays, 1);
  assert.equal(attendanceData.employees[0].workingDays, 30);

  const template = new ExcelJS.Workbook();
  await template.xlsx.load(await readFile(path.join(root, "public", "attendance-template.xlsx")));
  const report = fillAttendanceTemplate(template, attendanceData);
  const sheet = report.worksheets[0];
  assert.equal(sheet.getCell(10, 34).value, 30);
  assert.equal(report.worksheets[1].state, "veryHidden");
  assert.equal(sheet.getCell(10, 36).value, 4);
  assert.equal(sheet.getCell(10, 37).value, 1);

  recalculateWorkingDayTotals(report);
  assert.equal(sheet.getCell(10, 36).value, 4);
  assert.equal(sheet.getCell(10, 37).value, 1);

  const savedWorkbook = new ExcelJS.Workbook();
  await savedWorkbook.xlsx.load(await report.xlsx.writeBuffer());
  const savedSheet = savedWorkbook.worksheets[0];
  assert.equal(savedWorkbook.worksheets[1].state, "veryHidden");
  savedSheet.getCell(8, 3).value = "08:00";
  recalculateWorkingDayTotals(savedWorkbook);
  assert.equal(savedSheet.getCell(10, 36).value, 3);
  assert.equal(savedSheet.getCell(10, 37).value, 1);

  savedSheet.getCell(8, 2).value = "08:00";
  recalculateWorkingDayTotals(savedWorkbook);
  assert.equal(savedSheet.getCell(10, 36).value, 2);
  assert.equal(savedSheet.getCell(10, 37).value, 0);
});

test("colors headers, qualifying shifts, short shifts, and working-day totals", async () => {
  const rawWorkbook = makeRawWorkbook();
  const rawSheet = rawWorkbook.worksheets[0];
  rawSheet.getCell(8, 3).value = "08:01";
  rawSheet.getCell(8, 7).value = null;
  rawSheet.getCell(9, 7).value = null;
  rawSheet.getCell(11, 2).value = "W";
  rawSheet.getCell(11, 3).value = "W-#";
  rawSheet.getCell(11, 4).value = "A-#";
  rawSheet.getCell(11, 5).value = "WO";
  rawSheet.getCell(11, 7).value = "WFH";
  rawSheet.getCell(11, 8).value = "SL";
  rawSheet.getCell(11, 9).value = "PL";
  rawSheet.getCell(11, 10).value = "CL";
  rawSheet.getCell(11, 11).value = "DL";
  rawSheet.getCell(11, 12).value = "A";
  const template = new ExcelJS.Workbook();
  await template.xlsx.load(await readFile(path.join(root, "public", "attendance-template.xlsx")));
  const attendanceData = extractAttendanceData(rawWorkbook);
  assert.equal(attendanceData.employees[0].workingDays, 30);
  const sheet = fillAttendanceTemplate(template, attendanceData).worksheets[0];

  assert.equal(sheet.getCell(6, 2).fill.type, "pattern");
  assert.equal(sheet.getCell(8, 3).value, (8 * 60 + 1) / 1440);
  assert.equal(sheet.getCell(8, 3).numFmt, "hh:mm AM/PM");
  assert.equal(sheet.getCell(8, 2).fill.fgColor.argb, "FFFFF0D1");
  assert.equal(sheet.getCell(8, 3).fill.fgColor.argb, "FFF4CCCC");
  assert.equal(sheet.getCell(9, 2).fill.fgColor.argb, "FFFFF0D1");
  assert.equal(sheet.getCell(9, 3).fill.fgColor.argb, "FFF4CCCC");
  assert.equal(sheet.getCell(8, 7).fill.fgColor.argb, "FFE2F0D9");
  assert.equal(sheet.getCell(9, 7).fill.fgColor.argb, "FFE2F0D9");
  assert.equal(sheet.getCell(10, 34).fill.fgColor.argb, "FFFFF0D1");
  assert.equal(sheet.getCell(10, 2).fill.fgColor.argb, "FFFFF0D1");
  assert.equal(sheet.getCell(10, 3).fill.fgColor.argb, "FFFFF0D1");
  assert.equal(sheet.getCell(10, 7).fill.fgColor.argb, "FFE2F0D9");
  assert.equal(sheet.getCell(10, 4).fill?.fgColor?.argb, undefined);
  assert.equal(sheet.getCell(10, 5).fill.fgColor.argb, "FFDDEBF7");
  assert.equal(sheet.getCell(8, 4).fill?.fgColor?.argb, undefined);
  assert.equal(sheet.getCell(9, 4).fill?.fgColor?.argb, undefined);
  assert.equal(sheet.getCell(8, 5).fill.fgColor.argb, "FFDDEBF7");
  assert.equal(sheet.getCell(9, 5).fill.fgColor.argb, "FFDDEBF7");
  assert.equal(sheet.getCell(10, 8).fill.fgColor.argb, "FFFFF0D1");
  assert.equal(sheet.getCell(10, 9).fill.fgColor.argb, "FFFFF0D1");
  assert.equal(sheet.getCell(10, 10).fill.fgColor.argb, "FFFFF0D1");
  assert.equal(sheet.getCell(10, 11).fill.fgColor.argb, "FFFFF0D1");
  assert.equal(sheet.getCell(10, 12).fill.fgColor.argb, "FFF4CCCC");
  for (const column of [8, 9, 10, 11]) {
    assert.equal(sheet.getCell(8, column).fill.fgColor.argb, "FFFFF0D1");
    assert.equal(sheet.getCell(9, column).fill.fgColor.argb, "FFFFF0D1");
  }
  for (let column = 1; column <= 40; column += 1) {
    const cell = sheet.getCell(5, column);
    const fillCell = cell.isMerged ? cell.master : cell;
    assert.equal(fillCell.fill.fgColor.argb, "FFFFFF00");
  }
  assert.equal(sheet.getCell(10, 36).fill.fgColor.argb, "FFF4CCCC");
  assert.equal(sheet.getCell(10, 40).fill.fgColor.argb, "FFFFC000");
});

test("generates only the selected subset of employees", async () => {
  const sourceData = extractAttendanceData(makeRawWorkbook(3));
  const selectedEmployees = [sourceData.employees[0], sourceData.employees[2]];
  const selectedData = { ...sourceData, employees: selectedEmployees };
  const template = new ExcelJS.Workbook();
  await template.xlsx.load(await readFile(path.join(root, "public", "attendance-template.xlsx")));
  const output = fillAttendanceTemplate(template, selectedData);
  const sheet = output.worksheets[0];

  const generatedPersonIds = [];
  for (let row = 1; row <= sheet.rowCount; row += 1) {
    const value = sheet.getCell(row, 2).value;
    if (typeof value === "string" && /^ID-\d+$/.test(value)) generatedPersonIds.push(value);
  }
  assert.deepEqual(generatedPersonIds, ["ID-1", "ID-3"]);
  assert.equal(sheet.rowCount, 14);
});

test("expands the output template and calculates after-late days", async () => {
  const sourceData = extractAttendanceData(makeRawWorkbook());
  const employees = Array.from({ length: 24 }, (_, index) => ({
    ...sourceData.employees[0],
    personId: `ID-${index + 1}`,
    metadata: { ...sourceData.employees[0].metadata, personId: `ID-${index + 1}` },
  }));
  const data = { ...sourceData, employees };
  const template = new ExcelJS.Workbook();
  await template.xlsx.load(await readFile(path.join(root, "public", "attendance-template.xlsx")));
  const output = fillAttendanceTemplate(template, data);
  const sheet = output.worksheets[0];
  assert.equal(sheet.getCell(5, 2).value, "ID-1");
  assert.equal(sheet.getCell(99, 2).value, "ID-24");
  assert.equal(sheet.views[0].state, "frozen");
  assert.equal(sheet.views[0].ySplit, 7);
  assert.equal(sheet.views[0].topLeftCell, "A8");
  assert.equal(sheet.getCell(10, 38).value, 30 - (1 / 2));
  assert.equal(sheet.getCell(6, 40).value, "Paid Leaves Remaining");
  assert.equal(sheet.getCell(10, 40).value, null);
});

test("rejects gaps in an employee date row", () => {
  const workbook = makeRawWorkbook();
  workbook.worksheets[0].getCell(6 + 1, 3).value = 3;
  assert.throws(() => extractAttendanceData(workbook), /consecutive days/);
});
