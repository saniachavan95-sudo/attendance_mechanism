import { getWorkbookCellText } from "./workbook-preview.js";
import { TOTAL_PAID_LEAVE_ALLOWANCE } from "./paid-leaves.js";
import { applyCellFill } from "./workbook-styles.js";
import {
  countScheduleLateMarks,
  calculateAfterLateWorkingDays,
  getLateMarkBaseline,
  readDailyLateMarkOverrides,
  getEmployeeWorkSchedule,
  halfDaysFromLateMarks,
} from "./late-marks.js";
import { countWorkingDays } from "./working-days.js";

const FIRST_DAY_COLUMN = 2;
const LAST_DAY_COLUMN = 32;
const SUMMARY_COLUMNS = {
  totalDays: 33,
  lateMarks: 36,
  name: 39,
  leaveBalance: 40,
};
const NAME_COLUMN = 9;

function cellText(value) {
  if (value == null) return "";
  if (typeof value === "object") {
    if (value instanceof Date) return value.toISOString();
    if (Array.isArray(value.richText)) return value.richText.map((item) => item.text ?? "").join("");
    if (typeof value.text === "string") return value.text;
    if (value.result !== undefined) return cellText(value.result);
  }
  return String(value).trim();
}

function rowLabel(sheet, row) {
  return cellText(sheet.getCell(row, 1).value).toLowerCase();
}

function findLabelRow(sheet, start, end, label) {
  for (let row = start; row <= end; row += 1) {
    if (rowLabel(sheet, row) === label) return row;
  }
  return null;
}

function nonNegativeNumber(value, label, allowBlank = false) {
  if (allowBlank && (value == null || cellText(value) === "" || cellText(value) === "-")) return 0;
  const parsed = typeof value === "number" ? value : Number(cellText(value));
  if (!Number.isFinite(parsed) || parsed < 0) {
    throw new Error(`${label} must be a non-negative number.`);
  }
  return parsed;
}

function formattedCellText(sheet, row, column) {
  const cell = sheet.getCell(row, column);
  return cell.text?.trim() || cellText(cell.value);
}

export function reportDayNumber(value) {
  if (value instanceof Date) {
    const timestamp = value.getTime();
    const serial = (timestamp - Date.UTC(1899, 11, 30)) / 86_400_000;
    const day = serial >= 1 && serial <= 31 ? serial : value.getUTCDate();
    return Number.isInteger(day) ? day : null;
  }
  const text = cellText(value);
  const day = Number(text);
  return /^\d{1,2}$/.test(text) && day >= 1 && day <= 31 ? day : null;
}

function reportDate(year, month, day) {
  if (!year || !month || !day) return String(day ?? "");
  return `${year}-${String(month).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
}

export function extractDetailedReportEmployees(workbook) {
  const sheet = workbook.worksheets[0];
  if (!sheet) throw new Error("The detailed report does not contain a worksheet.");
  const periodMatch = cellText(sheet.getCell("A4").value).match(/\b(\d{4})-(\d{1,2})-(\d{1,2})\b/);
  const period = periodMatch
    ? { year: Number(periodMatch[1]), month: Number(periodMatch[2]) }
    : null;

  const startRows = [];
  for (let row = 1; row <= sheet.rowCount; row += 1) {
    if (rowLabel(sheet, row) === "person id") startRows.push(row);
  }
  if (startRows.length === 0) throw new Error("No employee rows were found in the detailed report.");

  return startRows.map((startRow, index) => {
    const endRow = startRows[index + 1] ? startRows[index + 1] - 1 : sheet.rowCount;
    const checkInRow = findLabelRow(sheet, startRow + 1, endRow, "check-in1");
    const checkOutRow = findLabelRow(sheet, startRow + 1, endRow, "check-out1");
    const statusRow = findLabelRow(sheet, startRow + 1, endRow, "status");
    if (!checkInRow || !checkOutRow || !statusRow) {
      throw new Error(`The employee block at row ${startRow} is missing check-in, check-out, or status data.`);
    }

    const name =
      cellText(sheet.getCell(statusRow, SUMMARY_COLUMNS.name).value) ||
      cellText(sheet.getCell(startRow, NAME_COLUMN).value);
    if (!name) throw new Error(`The employee block at row ${startRow} has no name.`);

    const totalDays = nonNegativeNumber(
      sheet.getCell(statusRow, SUMMARY_COLUMNS.totalDays).value,
      `${name}'s Total Days`,
    );
    if (!Number.isInteger(totalDays)) {
      throw new Error(`${name}'s Total Days must be a whole number.`);
    }
    const displayedLateMarks = nonNegativeNumber(
      sheet.getCell(statusRow, SUMMARY_COLUMNS.lateMarks).value,
      `${name}'s Late Mark`,
      true,
    );
    const personId = cellText(sheet.getCell(startRow, 2).value);
    const lateMarkBaseline = getLateMarkBaseline(workbook, personId, displayedLateMarks);
    const rawLeaveBalance = sheet.getCell(statusRow, SUMMARY_COLUMNS.leaveBalance).value;
    const leaveBalance = rawLeaveBalance == null || cellText(rawLeaveBalance) === ""
      ? null
      : nonNegativeNumber(rawLeaveBalance, `${name}'s Paid Leaves Remaining`);
    const dailyAttendance = Array.from({ length: totalDays }, (_, index) => {
      const column = FIRST_DAY_COLUMN + index;
      const dayNumber = reportDayNumber(sheet.getCell(7, column).value) ?? (index + 1);
      return {
        date: reportDate(period?.year, period?.month, dayNumber),
        weekday: formattedCellText(sheet, 6, column),
        checkIn: getWorkbookCellText(sheet.getCell(checkInRow, column)),
        checkOut: getWorkbookCellText(sheet.getCell(checkOutRow, column)),
        status: formattedCellText(sheet, statusRow, column),
      };
    });
    const checkIns = [];
    const checkOuts = [];
    for (let column = FIRST_DAY_COLUMN; column <= LAST_DAY_COLUMN; column += 1) {
      const checkIn = sheet.getCell(checkInRow, column).value;
      const checkOut = sheet.getCell(checkOutRow, column).value;
      checkIns.push(checkIn);
      checkOuts.push(checkOut);
    }
    const schedule = getEmployeeWorkSchedule(workbook, personId);
    const lateMarks = lateMarkBaseline + countScheduleLateMarks(
      checkIns, checkOuts, schedule.fixedCheckIn, readDailyLateMarkOverrides(workbook, personId),
    );
    const statusValues = Array.from({ length: totalDays }, (_, index) =>
      cellText(sheet.getCell(statusRow, FIRST_DAY_COLUMN + index).value),
    );
    const totalWorkingDays = countWorkingDays(checkIns, statusValues, totalDays);
    const lateMarkHalfDays = halfDaysFromLateMarks(lateMarks);
    const afterLateMark = calculateAfterLateWorkingDays(totalWorkingDays, lateMarks);

    return {
      name,
      personId: formattedCellText(sheet, startRow, 2),
      department: formattedCellText(sheet, startRow, 16),
      joiningDate: formattedCellText(sheet, startRow, 23),
      position: formattedCellText(sheet, startRow, 30),
      totalDays,
      totalWorkingDays,
      leaves: formattedCellText(sheet, statusRow, 35),
      lateMarks,
      lateMarkHalfDays,
      afterLateWorkingDays: afterLateMark,
      afterLateMark,
      leaveBalance,
      dailyAttendance,
      cellLocations: {
        name: { row: startRow, column: NAME_COLUMN, mirrorRow: statusRow, mirrorColumn: SUMMARY_COLUMNS.name },
        department: { row: startRow, column: 16 },
        joiningDate: { row: startRow, column: 23 },
        position: { row: startRow, column: 30 },
        leaveBalance: { row: statusRow, column: SUMMARY_COLUMNS.leaveBalance },
        daily: Array.from({ length: totalDays }, (_, index) => ({
          column: FIRST_DAY_COLUMN + index,
          checkInRow,
          checkOutRow,
          statusRow,
        })),
      },
    };
  });
}

function copyRowFormatting(sheet, sourceNumber, targetNumber) {
  const source = sheet.getRow(sourceNumber);
  const target = sheet.getRow(targetNumber);
  target.height = source.height;
  for (let column = 1; column <= sheet.columnCount; column += 1) {
    const sourceCell = source.getCell(column);
    const targetCell = target.getCell(column);
    targetCell.style = structuredClone(sourceCell.style);
    targetCell.numFmt = sourceCell.numFmt;
    targetCell.value = null;
  }
}

function simplifiedColumns(sheet) {
  const columns = {};
  for (let column = 1; column <= sheet.getRow(1).cellCount; column += 1) {
    const label = cellText(sheet.getCell(1, column).value).toLowerCase().replace(/\s+/g, " ").trim();
    if (label === "name") columns.name = column;
    else if (label === "total days") columns.totalDays = column;
    else if (label === "total working days") columns.totalWorkingDays = column;
    else if (label === "late mark") columns.lateMarks = column;
    else if (["after late mark", "after late mark working days"].includes(label)) columns.afterLateMark = column;
    else if (label === "total paid leaves") columns.paidLeaves = column;
    else if (label.includes("remaining")) columns.leaveBalance = column;
  }
  if (Object.values(columns).length !== 7) {
    throw new Error("The simplified-report template is missing one or more required columns.");
  }
  return columns;
}

export function extractSimplifiedReportEmployees(workbook) {
  const sheet = workbook.worksheets[0];
  if (!sheet) throw new Error("The simplified report does not contain a worksheet.");
  const columns = simplifiedColumns(sheet);
  const employees = [];
  for (let row = 2; row <= sheet.rowCount; row += 1) {
    const nameCell = sheet.getCell(row, columns.name);
    if (nameCell.isMerged && nameCell.master.row !== row) continue;
    const name = cellText(nameCell.value).trim();
    if (!name) continue;
    const readNumber = (key) => {
      const text = formattedCellText(sheet, row, columns[key]).trim();
      if (key === "lateMarks" && text === "-") return 0;
      if (!text) return null;
      const value = Number(text.replaceAll(",", ""));
      return Number.isFinite(value) && value >= 0 ? value : null;
    };
    employees.push({
      name,
      late: readNumber("lateMarks"),
      working: readNumber("totalWorkingDays"),
      afterLate: readNumber("afterLateMark"),
      paidLeaves: readNumber("paidLeaves"),
      leave: readNumber("leaveBalance"),
    });
  }
  if (!employees.length) throw new Error("No employees were found in the simplified report.");
  return employees;
}

export function consolidateSimplifiedReportHeader(sheet) {
  const header = sheet.getRow(1);
  for (let column = 1; column <= header.cellCount; column += 1) {
    const title = header.getCell(column);
    const continuation = sheet.getCell(2, column);
    if (cellText(title.value).trim().toLowerCase() !== "after late mark" ||
        cellText(continuation.value).trim().toLowerCase() !== "working days") continue;

    title.value = "After late mark working days";
    for (let index = 1; index <= header.cellCount; index += 1) {
      const cell = sheet.getCell(2, index);
      if (cell.isMerged && cell.master.row === 1) sheet.unMergeCells(cell.address);
    }
    sheet.spliceRows(2, 1);
    return;
  }
}

export function fillSimplifiedReportTemplate(workbook, employees) {
  const sheet = workbook.worksheets[0];
  if (!sheet) throw new Error("The simplified-report template does not contain a worksheet.");
  if (!Array.isArray(employees) || employees.length === 0) {
    throw new Error("No employees were found in the detailed report.");
  }
  const columns = simplifiedColumns(sheet);
  const missingNames = employees
    .filter((employee) => employee.leaveBalance === null || employee.leaveBalance === undefined)
    .map((employee) => employee.name);
  if (missingNames.length > 0) {
    throw new Error(`Enter Paid Leaves Remaining in the detailed report for these employees before creating the simplified report: ${missingNames.join(", ")}.`);
  }

  consolidateSimplifiedReportHeader(sheet);
  sheet.views = [{ state: "frozen", ySplit: 1, topLeftCell: "A2" }];
  const firstDataRow = 2;
  const templateRowCount = Math.max(sheet.rowCount, firstDataRow + employees.length - 1);
  for (let rowNumber = 1; rowNumber <= templateRowCount; rowNumber += 1) {
    if (rowNumber > sheet.rowCount) copyRowFormatting(sheet, firstDataRow, rowNumber);
    const row = sheet.getRow(rowNumber);
    const isHeader = rowNumber < firstDataRow;
    const rowFill = (rowNumber - firstDataRow) % 2 === 0 ? "FFFFFF" : "F2F4F5";
    for (let column = 1; column <= sheet.columnCount; column += 1) {
      const cell = row.getCell(column);
      if (cell.isMerged && cell.master.address !== cell.address) continue;
      if (!isHeader) cell.value = null;
      applyCellFill(cell, isHeader ? "263B4A" : rowFill, {
        bold: isHeader,
        fontColor: isHeader ? "FFFFFF" : "213644",
      });
      cell.border = { bottom: { style: "thin", color: { argb: "FFD9E7E6" } } };
    }
  }

  employees.forEach((employee, index) => {
    const row = sheet.getRow(firstDataRow + index);
    row.getCell(columns.name).value = employee.name;
    row.getCell(columns.totalDays).value = employee.totalDays;
    row.getCell(columns.totalWorkingDays).value = employee.totalWorkingDays;
    row.getCell(columns.lateMarks).value = employee.lateMarks === 0 ? "-" : employee.lateMarks;
    row.getCell(columns.afterLateMark).value = employee.afterLateMark;
    row.getCell(columns.paidLeaves).value = TOTAL_PAID_LEAVE_ALLOWANCE;
    row.getCell(columns.leaveBalance).value = employee.leaveBalance;
  });
  return workbook;
}
