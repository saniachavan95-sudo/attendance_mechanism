import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { test } from "node:test";
import ExcelJS from "exceljs";
import {
  extractDetailedReportEmployees,
  fillSimplifiedReportTemplate,
} from "../src/reports.js";
import {
  getWorkbookPreviewFillTone,
  getWorkbookCellText,
  getWorkbookCellStyle,
  getWorkbookPreviewFillColor,
  getWorkbookPreviewDimensions,
} from "../src/workbook-preview.js";

const projectRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");

function makeDetailedWorkbook() {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Detailed report");
  const employees = [
    { start: 5, name: "Alice Example", checkInDays: [1, 2, 3, 4, 5], checkOutDays: [1, 2, 3, 4, 6], lateMarks: 4, leaveBalance: "15" },
    { start: 11, name: "Bob Example", checkInDays: [1, 2], checkOutDays: [1], lateMarks: 2, leaveBalance: 4 },
  ];
  for (const employee of employees) {
    const checkInRow = employee.start === 5 ? employee.start + 3 : employee.start + 1;
    const checkOutRow = employee.start === 5 ? employee.start + 4 : employee.start + 2;
    const statusRow = employee.start === 5 ? employee.start + 5 : employee.start + 3;
    sheet.getCell(employee.start, 1).value = "Person ID";
    sheet.getCell(employee.start, 9).value = employee.name;
    sheet.getCell(employee.start + 1, 1).value = employee.start === 5 ? "Days" : "Check-in1";
    if (employee.start === 5) sheet.getCell(employee.start + 3, 1).value = "Check-in1";
    sheet.getCell(checkOutRow, 1).value = "Check-out1";
    sheet.getCell(statusRow, 1).value = "Status";
    for (const day of employee.checkInDays) sheet.getCell(checkInRow, day + 1).value = "08:00";
    for (const day of employee.checkOutDays) sheet.getCell(checkOutRow, day + 1).value = "17:00";
    sheet.getCell(statusRow, 33).value = 30;
    sheet.getCell(statusRow, 36).value = employee.lateMarks;
    sheet.getCell(statusRow, 39).value = employee.name;
    sheet.getCell(statusRow, 40).value = employee.leaveBalance;
  }
  return workbook;
}

function makeSimplifiedTemplate() {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Sheet1");
  sheet.addRow([
    "Name",
    "Total  Days",
    "Total Working Days",
    "Late Mark",
    "After late mark",
    "Total Paid Leaves",
    "Total Paid leaves Remaining (Apr 25 - March 26)",
  ]);
  sheet.addRow([null, "Total Days", "Total Working Days", null, "working days", "Total Paid Leaves", "Total Paid leaves Remaining (Apr 25 - March 26)"]);
  sheet.addRow(["Example", 30, 30, "-", 30, "-", 15]);
  return workbook;
}

test("counts paired login/logout timestamps and calculates after-late working days", () => {
  const employees = extractDetailedReportEmployees(makeDetailedWorkbook());
  assert.deepEqual(employees.map((employee) => ({
    name: employee.name,
    totalDays: employee.totalDays,
    totalWorkingDays: employee.totalWorkingDays,
    lateMarks: employee.lateMarks,
    afterLateMark: employee.afterLateMark,
    leaveBalance: employee.leaveBalance,
  })), [
    { name: "Alice Example", totalDays: 30, totalWorkingDays: 5, lateMarks: 4, afterLateMark: 4.5, leaveBalance: 15 },
    { name: "Bob Example", totalDays: 30, totalWorkingDays: 2, lateMarks: 2, afterLateMark: 2, leaveBalance: 4 },
  ]);
});

test("extracts employee profile and all daily attendance fields for individual previews", () => {
  const workbook = makeDetailedWorkbook();
  const sheet = workbook.worksheets[0];
  sheet.getCell("A4").value = "From: 2026-04-01 To: 2026-04-30";
  sheet.getCell(5, 2).value = "ID-1";
  sheet.getCell(5, 16).value = "Operations";
  sheet.getCell(5, 23).value = "2020-01-15";
  sheet.getCell(5, 30).value = "Associate";
  sheet.getCell(6, 2).value = "Wednesday";
  sheet.getCell(7, 2).value = 1;
  sheet.getCell(10, 2).value = "P";

  const [employee] = extractDetailedReportEmployees(workbook);
  assert.deepEqual(
    {
      personId: employee.personId,
      department: employee.department,
      joiningDate: employee.joiningDate,
      position: employee.position,
      dailyAttendance: employee.dailyAttendance[0],
      cellLocations: {
        name: employee.cellLocations.name,
        leaveBalance: employee.cellLocations.leaveBalance,
        firstDay: employee.cellLocations.daily[0],
      },
    },
    {
      personId: "ID-1",
      department: "Operations",
      joiningDate: "2020-01-15",
      position: "Associate",
      dailyAttendance: {
        date: "2026-04-01",
        weekday: "Wednesday",
        checkIn: "08:00 AM",
        checkOut: "05:00 PM",
        status: "P",
      },
      cellLocations: {
        name: { row: 5, column: 9, mirrorRow: 10, mirrorColumn: 39 },
        leaveBalance: { row: 10, column: 40 },
        firstDay: { column: 2, checkInRow: 8, checkOutRow: 9, statusRow: 10 },
      },
    },
  );
});

test("adds short shifts to late marks used by simplified reports", () => {
  const workbook = makeDetailedWorkbook();
  const sheet = workbook.worksheets[0];
  sheet.getCell(10, 36).value = 1;
  sheet.getCell(8, 2).value = "08:01";
  sheet.getCell(8, 3).value = "08:01";

  const [employee] = extractDetailedReportEmployees(workbook);
  assert.equal(employee.lateMarks, 3);
  assert.equal(employee.totalWorkingDays, 5);
  assert.equal(employee.afterLateMark, 4.5);
});

test("adds weekly off, WFH, and paid leave status days to simplified report working days", () => {
  const workbook = makeDetailedWorkbook();
  const sheet = workbook.worksheets[0];
  ["WO", "SL", "PL", "CL", "DL", "WFH"].forEach((status, index) => {
    sheet.getCell(10, index + 6).value = status;
  });

  const [employee] = extractDetailedReportEmployees(workbook);
  assert.equal(employee.totalWorkingDays, 10);
  assert.equal(employee.lateMarks, 4);
});

test("fills simplified report balances from the editable detailed workbook", () => {
  const output = fillSimplifiedReportTemplate(
    makeSimplifiedTemplate(),
    extractDetailedReportEmployees(makeDetailedWorkbook()),
  ).worksheets[0];

  assert.equal(output.getCell("E1").value, "After late mark working days");
  assert.deepEqual(output.getRow(2).values.slice(1, 8), ["Alice Example", 30, 5, 4, 4.5, 28, 15]);
  assert.deepEqual(output.getRow(3).values.slice(1, 8), ["Bob Example", 30, 2, 2, 2, 28, 4]);
  assert.equal(output.getCell(1, 1).fill.fgColor.argb, "FF263B4A");
  assert.equal(output.getCell(1, 1).font.color.argb, "FFFFFFFF");
  for (const row of [2, 3]) {
    for (let column = 1; column <= 7; column += 1) {
      const cell = output.getCell(row, column);
      assert.equal(cell.fill.fgColor.argb, row === 2 ? "FFFFFFFF" : "FFF2F4F5");
      assert.equal(cell.font.bold, false);
      assert.equal(cell.border.bottom.color.argb, "FFD9E7E6");
    }
  }
  assert.equal(output.views[0].state, "frozen");
  assert.equal(output.views[0].ySplit, 1);
});

test("requires every employee's balance before creating the simplified report", () => {
  const employees = extractDetailedReportEmployees(makeDetailedWorkbook());
  employees[1].leaveBalance = null;
  assert.throws(
    () => fillSimplifiedReportTemplate(makeSimplifiedTemplate(), employees),
    /Enter Paid Leaves Remaining in the detailed report.*Bob Example/,
  );
});

test("the packaged simplified template keeps its layout without employee data", async () => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(await readFile(path.join(projectRoot, "public", "simplified-report-template.xlsx")));
  const sheet = workbook.worksheets[0];
  assert.equal(sheet.getCell(1, 1).value, "Name");
  assert.equal(sheet.getCell(1, 7).value, "Total Paid leaves Remaining (Apr 25 - March 26)");
  for (let row = 3; row <= sheet.rowCount; row += 1) {
    for (let column = 1; column <= sheet.columnCount; column += 1) {
      assert.equal(sheet.getCell(row, column).value, null, `Expected ${sheet.getCell(row, column).address} to be blank`);
    }
  }
});

test("preview renders empty and merged cells without reading null text values", () => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Merged cells");
  sheet.mergeCells("A1:B1");
  sheet.getCell("A1").value = null;
  sheet.getCell("A1").fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FFFFFF00" },
  };
  sheet.getCell("C1").value = "Visible";

  assert.equal(getWorkbookCellText(sheet.getCell("A1")), "");
  assert.equal(getWorkbookCellText(sheet.getCell("B1")), "");
  assert.equal(getWorkbookCellStyle(sheet.getCell("B1")).fill.fgColor.argb, "FFFFFF00");
  assert.equal(getWorkbookPreviewFillColor(sheet.getCell("A1"), true), "FFFFFF00");
  assert.equal(getWorkbookCellText(sheet.getCell("C1")), "Visible");
});

test("preview renders saved week-off statuses with the current pale-blue fill", () => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Saved report");
  sheet.getCell("A1").value = "Status";
  sheet.getCell("B1").value = "WO";
  sheet.getCell("B1").fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FF40A0BC" },
  };

  assert.equal(getWorkbookPreviewFillColor(sheet.getCell("B1"), true), "FFDDEBF7");
  assert.equal(getWorkbookPreviewFillColor(sheet.getCell("B1"), false), "FF40A0BC");
});

test("preview lightens legacy red attendance fills", () => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Saved report");
  sheet.getCell("A1").value = "10:18:56";
  sheet.getCell("A1").fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FFF14C4C" },
  };

  assert.equal(getWorkbookPreviewFillColor(sheet.getCell("A1")), "FFF4CCCC");
});

test("preview matches A status fills to the light-red attendance shade", () => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Saved report");
  sheet.getCell("A1").value = "Status";
  sheet.getCell("B1").value = "A";
  sheet.getCell("B1").fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FFFCE5E2" },
  };

  assert.equal(getWorkbookPreviewFillColor(sheet.getCell("B1"), true), "FFF4CCCC");
});

test("preview leaves A-# attendance cells unfilled", () => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Saved report");
  sheet.getCell("A1").value = "Status";
  sheet.getCell("B1").value = "A-#";
  sheet.getCell("B1").fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FFDDEBF7" },
  };

  assert.equal(getWorkbookPreviewFillColor(sheet.getCell("B1"), true), "FFDDEBF7");
  assert.equal(getWorkbookPreviewFillColor(sheet.getCell("B1"), true, true), undefined);
});

test("preview uses the last worksheet row index, including rows after gaps", () => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Rows with gaps");
  sheet.getCell("A1").value = "First row";
  sheet.getCell("A3").value = "Last row";

  assert.equal(sheet.actualRowCount, 2);
  assert.deepEqual(getWorkbookPreviewDimensions(sheet), { rowCount: 3, columnCount: 1 });
});

test("dark-mode preview chooses contrasting text for workbook fill colors", () => {
  assert.equal(getWorkbookPreviewFillTone("FFFFFFFF"), "light");
  assert.equal(getWorkbookPreviewFillTone("FFFFC000"), "light");
  assert.equal(getWorkbookPreviewFillTone("FF7030A0"), "dark");
  assert.equal(getWorkbookPreviewFillTone("00000000"), "theme");
});
