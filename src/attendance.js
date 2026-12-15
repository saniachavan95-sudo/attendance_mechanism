import { APPROVED_HALF_DAY } from "./paid-leaves.js";
import { attendanceClockSeconds, hasMinimumWorkDuration } from "./work-duration.js";
import {
  calculateAfterLateWorkingDays,
  countScheduleLateMarks,
  getLateMarkBaseline,
  readDailyLateMarkOverrides,
  getEmployeeWorkSchedule,
  halfDaysFromLateMarks,
  normalizeLateMarkCount,
  setLateMarkBaseline,
  setEmployeeWorkSchedule,
} from "./late-marks.js";
import { countWorkingDays } from "./working-days.js";
import { expectedCheckOutTime, isWeekOffDay, normalizeCheckInTime, normalizeWeekOffDays } from "./work-schedule.js";
import { applyCellFill, applyRowFill, clearCellFill, EXCEL_CLOCK_FORMAT, REPORT_COLORS } from "./workbook-styles.js";

const FIRST_DAY_COLUMN = 2;
const LAST_DAY_COLUMN = 32;
const SUMMARY_COLUMNS = {
  totalDays: 33,
  workingDays: 34,
  leaves: 35,
  lateMarks: 36,
  halfDays: 37,
  afterLateWorkingDays: 38,
  name: 39,
  paidLeaveBalance: 40,
};
const METADATA_COLUMNS = {
  personId: 2,
  name: 9,
  department: 16,
  joiningDate: 23,
  position: 30,
};
const TEMPLATE_RETAINED_COLUMNS = [1, 6, 13, 20, 27];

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

function firstColumnText(sheet, row) {
  return cellText(sheet.getCell(row, 1).value).toLowerCase();
}

function findSourceSheet(workbook) {
  const matches = workbook.worksheets.filter((sheet) => {
    for (let row = 1; row <= sheet.rowCount; row += 1) {
      if (firstColumnText(sheet, row) === "person id") return true;
    }
    return false;
  });
  if (matches.length === 0) {
    throw new Error("No attendance table was found. Check that the first column contains employee blocks starting with “Person ID”.");
  }
  if (matches.length > 1) {
    throw new Error("More than one worksheet contains attendance records. Please keep the records on a single worksheet and try again.");
  }
  return matches[0];
}

function findRow(sheet, start, end, label) {
  const normalized = label.toLowerCase();
  for (let row = start; row <= end; row += 1) {
    if (firstColumnText(sheet, row) === normalized) return row;
  }
  return null;
}

function parsePeriod(value) {
  const matches = [...cellText(value).matchAll(/\b(\d{4})-(\d{1,2})-(\d{1,2})\b/g)];
  if (matches.length === 0) {
    throw new Error("Could not read the reporting month from cell A4 of the raw workbook. Include a start date in YYYY-MM-DD format.");
  }

  const [, yearText, monthText, dayText] = matches[0];
  const start = { year: Number(yearText), month: Number(monthText), day: Number(dayText) };
  if (start.day !== 1 || start.month < 1 || start.month > 12) {
    throw new Error("The reporting month in cell A4 must start on day 1.");
  }
  const monthDays = new Date(Date.UTC(start.year, start.month, 0)).getUTCDate();
  if (matches.length > 1) {
    const [, endYear, endMonth, endDay] = matches[1];
    if (Number(endYear) !== start.year || Number(endMonth) !== start.month || Number(endDay) !== monthDays) {
      throw new Error("The raw workbook date range must cover the full reporting month.");
    }
  }

  const month = String(start.month).padStart(2, "0");
  const endDate = `${start.year}-${month}-${String(monthDays).padStart(2, "0")}`;
  return {
    display: `From: ${start.year}-${month}-01 00:00:00 To: ${endDate} 23:59:59`,
    start,
    monthDays,
    fileMonth: `${start.year}-${month}`,
  };
}

function parseDay(value) {
  if (value instanceof Date) return value.getUTCDate();
  const text = cellText(value);
  if (!text) return null;
  const number = Number(text);
  if (Number.isInteger(number) && number >= 1 && number <= 31) return number;
  const match = text.match(/\b\d{4}-\d{1,2}-(\d{1,2})\b/);
  return match ? Number(match[1]) : null;
}

function readDays(sheet, row) {
  const days = [];
  let blankSeen = false;
  for (let column = FIRST_DAY_COLUMN; column <= LAST_DAY_COLUMN; column += 1) {
    const value = sheet.getCell(row, column).value;
    const day = parseDay(value);
    if (day === null) {
      if (cellText(value) && cellText(value) !== "-") {
        throw new Error(`The date row at row ${row} contains an unreadable day value.`);
      }
      blankSeen = true;
      continue;
    }
    if (blankSeen) throw new Error(`The date row at row ${row} has a day value after a blank column.`);
    days.push(day);
  }
  if (days.length === 0 || days.some((day, index) => day !== index + 1)) {
    throw new Error(`The date row at row ${row} must list consecutive days starting at 1.`);
  }
  return days;
}

function parseSummary(value) {
  const summary = new Map();
  for (const part of cellText(value).split(";")) {
    const colon = part.indexOf(":");
    if (colon < 0) continue;
    const key = part.slice(0, colon).trim().toLowerCase();
    const rawValue = part.slice(colon + 1).trim();
    const number = Number(rawValue);
    if (key && rawValue && Number.isFinite(number)) summary.set(key, number);
  }
  return summary;
}

function countMarks(sheet, row, dayCount) {
  let total = 0;
  for (let offset = 0; offset < dayCount; offset += 1) {
    const value = sheet.getCell(row, FIRST_DAY_COLUMN + offset).value;
    if (typeof value === "number") {
      if (value > 0) total += 1;
      continue;
    }
    const text = cellText(value).toLowerCase();
    if (text && !["-", "0", "0.0", "00:00", "00:00:00", "false", "no"].includes(text)) total += 1;
  }
  return total;
}

function employeeStartRows(sheet) {
  const rows = [];
  for (let row = 1; row <= sheet.rowCount; row += 1) {
    if (firstColumnText(sheet, row) === "person id") rows.push(row);
  }
  return rows;
}

export function recalculateWorkingDayTotals(workbook) {
  const sheet = workbook.worksheets[0];
  if (!sheet) throw new Error("The attendance report does not contain a worksheet.");
  const startRows = employeeStartRows(sheet);
  if (startRows.length === 0) throw new Error("No employee rows were found in the attendance report.");

  const employeesForFormatting = [];
  startRows.forEach((startRow, index) => {
    const endRow = startRows[index + 1] ? startRows[index + 1] - 1 : sheet.rowCount;
    const checkInRow = findRow(sheet, startRow + 1, endRow, "Check-in1");
    const checkOutRow = findRow(sheet, startRow + 1, endRow, "Check-out1");
    const statusRow = findRow(sheet, startRow + 1, endRow, "Status");
    if (!checkInRow || !checkOutRow || !statusRow) {
      throw new Error(`The employee block at row ${startRow} is missing check-in, check-out, or status data.`);
    }

    const checkIns = [];
    const checkOuts = [];
    for (let column = FIRST_DAY_COLUMN; column <= LAST_DAY_COLUMN; column += 1) {
      checkIns.push(sheet.getCell(checkInRow, column).value);
      checkOuts.push(sheet.getCell(checkOutRow, column).value);
    }
    const statuses = Array.from({ length: LAST_DAY_COLUMN - FIRST_DAY_COLUMN + 1 }, (_, dayIndex) =>
      cellText(sheet.getCell(statusRow, FIRST_DAY_COLUMN + dayIndex).value),
    );
    const personId = cellText(sheet.getCell(startRow, METADATA_COLUMNS.personId).value);
    const lateMarksCell = sheet.getCell(statusRow, SUMMARY_COLUMNS.lateMarks);
    const lateMarkBaseline = getLateMarkBaseline(
      workbook,
      personId,
      normalizeLateMarkCount(lateMarksCell.value, `${personId || "Employee"}'s late marks`),
    );
    setLateMarkBaseline(workbook, personId, lateMarkBaseline);
    const schedule = getEmployeeWorkSchedule(workbook, personId);
    const lateMarks = lateMarkBaseline + countScheduleLateMarks(
      checkIns, checkOuts, schedule.fixedCheckIn, readDailyLateMarkOverrides(workbook, personId),
    );
    lateMarksCell.value = lateMarks;
    const lateMarkHalfDays = halfDaysFromLateMarks(lateMarks);
    sheet.getCell(statusRow, SUMMARY_COLUMNS.halfDays).value = lateMarkHalfDays;
    const totalDays = normalizeLateMarkCount(
      sheet.getCell(statusRow, SUMMARY_COLUMNS.totalDays).value,
      `${personId || "Employee"}'s total days`,
    );
    const totalWorkingDays = countWorkingDays(checkIns, statuses, totalDays);
    sheet.getCell(statusRow, SUMMARY_COLUMNS.workingDays).value = totalWorkingDays;
    sheet.getCell(statusRow, SUMMARY_COLUMNS.afterLateWorkingDays).value =
      calculateAfterLateWorkingDays(totalWorkingDays, lateMarks);
    employeesForFormatting.push({
      checkIn: checkIns,
      checkOut: checkOuts,
      status: Array.from({ length: LAST_DAY_COLUMN - FIRST_DAY_COLUMN + 1 }, (_, dayIndex) =>
        sheet.getCell(statusRow, FIRST_DAY_COLUMN + dayIndex).value ?? null,
      ),
    });
  });
  colorAttendanceReport(sheet, startRows, employeesForFormatting);
  return workbook;
}

export function extractAttendanceData(workbook) {
  const sheet = findSourceSheet(workbook);
  const startRows = employeeStartRows(sheet);
  const period = parsePeriod(sheet.getCell("A4").value);
  const employees = [];
  let sharedDays = null;

  startRows.forEach((startRow, index) => {
    const endRow = startRows[index + 1] ? startRows[index + 1] - 1 : sheet.rowCount;
    const rows = {
      date: findRow(sheet, startRow + 1, endRow, "Date"),
      checkIn: findRow(sheet, startRow + 1, endRow, "Check-in1"),
      checkOut: findRow(sheet, startRow + 1, endRow, "Check-out1"),
      late: findRow(sheet, startRow + 1, endRow, "Late"),
      status: findRow(sheet, startRow + 1, endRow, "Status"),
      summary: findRow(sheet, startRow + 1, endRow, "Summary"),
    };
    for (const [name, row] of Object.entries(rows)) {
      if (!row) throw new Error(`The employee block starting at row ${startRow} is missing its ${name} row.`);
    }

    const days = readDays(sheet, rows.date);
    if (days.length !== period.monthDays) {
      throw new Error(`The date row at row ${rows.date} has ${days.length} days, but the month date range has ${period.monthDays}.`);
    }
    if (sharedDays && days.some((day, dayIndex) => day !== sharedDays[dayIndex])) {
      throw new Error("Employees in the raw workbook have different date rows. Use one matching month and date range for all employees.");
    }
    sharedDays = days;

    const summary = parseSummary(sheet.getCell(rows.summary, 2).value);
    const statuses = Array.from({ length: days.length }, (_, dayIndex) =>
      cellText(sheet.getCell(rows.status, FIRST_DAY_COLUMN + dayIndex).value).toUpperCase(),
    );
    const metadata = Object.fromEntries(
      Object.entries(METADATA_COLUMNS).map(([key, column]) => [key, sheet.getCell(startRow, column).value ?? null]),
    );
    const personId = cellText(metadata.personId);
    if (!personId) throw new Error(`The employee block starting at row ${startRow} has no Person ID.`);

    const checkIn = Array.from({ length: days.length }, (_, dayIndex) =>
      sheet.getCell(rows.checkIn, FIRST_DAY_COLUMN + dayIndex).value ?? null,
    );
    const checkOut = Array.from({ length: days.length }, (_, dayIndex) =>
      sheet.getCell(rows.checkOut, FIRST_DAY_COLUMN + dayIndex).value ?? null,
    );
    const baseLateMarks = summary.get("late") ?? countMarks(sheet, rows.late, days.length);
    const lateMarks = baseLateMarks + countScheduleLateMarks(checkIn, checkOut);
    const workingDays = countWorkingDays(checkIn, statuses);
    const lateMarkHalfDays = halfDaysFromLateMarks(lateMarks);

    employees.push({
      personId,
      metadata,
      checkIn,
      checkOut,
      status: Array.from({ length: days.length }, (_, dayIndex) =>
        sheet.getCell(rows.status, FIRST_DAY_COLUMN + dayIndex).value ?? null,
      ),
      totalDays: days.length,
      workingDays,
      leaves: summary.get("leave") ?? null,
      baseLateMarks,
      lateMarks,
      lateMarkHalfDays,
      afterLateWorkingDays: calculateAfterLateWorkingDays(workingDays, lateMarks),
    });
  });

  if (employees.length === 0) throw new Error("No employee attendance records were found in the raw workbook.");
  const ids = new Set();
  for (const employee of employees) {
    if (ids.has(employee.personId)) {
      throw new Error(`The raw workbook contains a duplicate Person ID: ${employee.personId}.`);
    }
    ids.add(employee.personId);
  }
  return { employees, days: sharedDays, period, sourceSheetName: sheet.name };
}

function clearExceptColumns(sheet, rowNumber, retainedColumns) {
  const row = sheet.getRow(rowNumber);
  for (let column = 1; column <= sheet.columnCount; column += 1) {
    if (!retainedColumns.has(column)) row.getCell(column).value = null;
  }
}

function copyRowFormatting(sheet, sourceNumber, targetNumber) {
  const source = sheet.getRow(sourceNumber);
  const target = sheet.getRow(targetNumber);
  target.height = source.height;
  target.hidden = source.hidden;
  target.outlineLevel = source.outlineLevel;
  for (let column = 1; column <= sheet.columnCount; column += 1) {
    const sourceCell = source.getCell(column);
    const targetCell = target.getCell(column);
    targetCell.style = structuredClone(sourceCell.style);
    targetCell.numFmt = sourceCell.numFmt;
    targetCell.alignment = structuredClone(sourceCell.alignment);
    targetCell.border = structuredClone(sourceCell.border);
    targetCell.fill = structuredClone(sourceCell.fill);
    targetCell.font = structuredClone(sourceCell.font);
    targetCell.protection = structuredClone(sourceCell.protection);
    targetCell.value = null;
  }
}

function sameRowMerges(sheet, rowNumber) {
  return (sheet.model.merges ?? []).filter((merge) => {
    const [start, end] = merge.split(":");
    const first = start.match(/^([A-Z]+)(\d+)$/);
    const last = end.match(/^([A-Z]+)(\d+)$/);
    return first && last && Number(first[2]) === rowNumber && Number(last[2]) === rowNumber;
  });
}

function copyEmployeeBlock(sheet, sourceStart, targetStart) {
  const merges = sameRowMerges(sheet, sourceStart);
  for (let offset = 0; offset < 4; offset += 1) {
    copyRowFormatting(sheet, sourceStart + offset, targetStart + offset);
    const source = sheet.getRow(sourceStart + offset);
    const target = sheet.getRow(targetStart + offset);
    if (target.getCell(1).value === null) target.getCell(1).value = source.getCell(1).value;
    if (offset === 0) {
      for (const column of TEMPLATE_RETAINED_COLUMNS.slice(1)) {
        target.getCell(column).value = source.getCell(column).value;
      }
    }
  }
  for (const merge of merges) {
    const [, startColumn, endColumn] = merge.match(/^([A-Z]+)\d+:([A-Z]+)\d+$/);
    sheet.mergeCells(`${startColumn}${targetStart}:${endColumn}${targetStart}`);
  }
}

function findTemplateEmployeeRows(sheet) {
  return employeeStartRows(sheet);
}

function addPaidLeaveBalanceColumn(sheet) {
  const sourceColumn = SUMMARY_COLUMNS.name;
  const targetColumn = SUMMARY_COLUMNS.paidLeaveBalance;
  const sourceWidth = sheet.getColumn(sourceColumn).width;
  for (let rowNumber = 1; rowNumber <= sheet.rowCount; rowNumber += 1) {
    const source = sheet.getCell(rowNumber, sourceColumn);
    const target = sheet.getCell(rowNumber, targetColumn);
    target.style = structuredClone(source.style);
    target.numFmt = source.numFmt;
    target.value = null;
  }
  sheet.getColumn(targetColumn).width = sourceWidth;
  sheet.getCell(6, targetColumn).value = "Paid Leaves Remaining";
  sheet.getCell(7, targetColumn).value = "Paid Leaves Remaining";
}

function weekdayName(year, month, day) {
  return new Date(Date.UTC(year, month - 1, day)).toLocaleDateString("en", {
    weekday: "long",
    timeZone: "UTC",
  });
}

function timestampIsPresent(value) {
  if (value == null || typeof value === "boolean") return false;
  const text = cellText(value).toLowerCase();
  return text !== "" && text !== "-" && text !== "false" && text !== "no";
}

function colorAttendanceReport(sheet, employeeRows, employees) {
  applyRowFill(sheet, 6, 1, SUMMARY_COLUMNS.paidLeaveBalance, REPORT_COLORS.header, {
    bold: true,
    fontColor: REPORT_COLORS.headerText,
  });
  applyRowFill(sheet, 7, 1, SUMMARY_COLUMNS.paidLeaveBalance, REPORT_COLORS.subheader, { bold: true });

  const summaryColors = [
    REPORT_COLORS.total,
    REPORT_COLORS.working,
    REPORT_COLORS.leaves,
    REPORT_COLORS.late,
    REPORT_COLORS.halfDay,
    REPORT_COLORS.afterLate,
    REPORT_COLORS.employeeName,
    REPORT_COLORS.balance,
  ];

  employees.forEach((employee, index) => {
    const row = employeeRows[index];
    const firstEmployee = index === 0;
    const checkInRow = row + (firstEmployee ? 3 : 1);
    const checkOutRow = row + (firstEmployee ? 4 : 2);
    const statusRow = row + (firstEmployee ? 5 : 3);

    applyRowFill(sheet, row, 1, SUMMARY_COLUMNS.paidLeaveBalance, REPORT_COLORS.metadata);
    applyCellFill(sheet.getCell(row, METADATA_COLUMNS.name), REPORT_COLORS.metadata, { bold: true });

    for (let dayIndex = 0; dayIndex < employee.checkIn.length; dayIndex += 1) {
      const column = FIRST_DAY_COLUMN + dayIndex;
      const status = cellText(employee.status[dayIndex]).trim().toUpperCase();
      const normalizedStatus = status.replace(/[\s_-]+/g, "");
      const isUnclassifiedStatus = status === "A-#";
      const isWeeklyOff = ["WO", "WEEKLY OFF", "WEEK OFF"].includes(status);
      const isPaidLeave = ["SL", "PL", "CL", "DL", "DH", "L", "LEAVE", APPROVED_HALF_DAY].includes(status);
      const isWorkFromHome = ["WFH"].includes(status) ||
        ["WORKFROMHOME", "REMOTE"].includes(normalizedStatus);
      const statusFill = isWeeklyOff
        ? REPORT_COLORS.weeklyOff
        : isWorkFromHome
          ? REPORT_COLORS.workFromHome
          : isPaidLeave
            ? REPORT_COLORS.leave
            : ["W", "W-#", "P", "PRESENT", "WORKED"].includes(status)
              ? REPORT_COLORS.present
              : ["A", "ABSENT"].includes(status)
                ? REPORT_COLORS.absent
                : null;
      const uniformStatusFill = isWeeklyOff || isWorkFromHome || isPaidLeave ? statusFill : null;
      const hasCheckIn = timestampIsPresent(employee.checkIn[dayIndex]);
      const hasCheckOut = timestampIsPresent(employee.checkOut[dayIndex]);
      const fill = isUnclassifiedStatus
        ? null
        : uniformStatusFill
          ? uniformStatusFill
          : hasMinimumWorkDuration(employee.checkIn[dayIndex], employee.checkOut[dayIndex])
            ? REPORT_COLORS.workedTime
            : hasCheckIn && hasCheckOut
              ? REPORT_COLORS.shortTime
              : hasCheckIn || hasCheckOut
                ? REPORT_COLORS.incompleteTime
                : null;
      const checkInCell = sheet.getCell(checkInRow, column);
      const checkOutCell = sheet.getCell(checkOutRow, column);
      clearPreviousAttendanceFill(checkInCell);
      clearPreviousAttendanceFill(checkOutCell);
      if (fill) {
        applyCellFill(checkInCell, fill);
        applyCellFill(checkOutCell, fill);
      }

      const statusCell = sheet.getCell(statusRow, column);
      clearPreviousAttendanceFill(statusCell);
      if (statusFill) {
        applyCellFill(statusCell, statusFill);
      }
    }

    summaryColors.forEach((color, index) => {
      applyCellFill(sheet.getCell(statusRow, SUMMARY_COLUMNS.totalDays + index), color);
    });
  });
}

function clearPreviousAttendanceFill(cell) {
  const fill = cell.fill?.fgColor?.argb;
  const attendanceFills = [
    REPORT_COLORS.workedTime,
    REPORT_COLORS.shortTime,
    REPORT_COLORS.incompleteTime,
    REPORT_COLORS.present,
    REPORT_COLORS.absent,
    REPORT_COLORS.leave,
    REPORT_COLORS.weeklyOff,
    REPORT_COLORS.workFromHome,
    "F14C4C",
  ];
  if (attendanceFills.some((color) => fill === `FF${color}`)) clearCellFill(cell);
}

export function fillAttendanceTemplate(workbook, attendanceData) {
  const sheet = workbook.worksheets[0];
  if (!sheet) throw new Error("The attendance template does not contain a worksheet.");
  const employeeRows = findTemplateEmployeeRows(sheet);
  if (employeeRows.length === 0 || employeeRows[0] !== 5) {
    throw new Error("The attendance template does not have the expected employee table starting at row 5.");
  }

  addPaidLeaveBalanceColumn(sheet);
  while (employeeRows.length < attendanceData.employees.length) {
    const sourceStart = employeeRows[employeeRows.length - 1];
    const targetStart = sourceStart + 4;
    copyEmployeeBlock(sheet, sourceStart, targetStart);
    employeeRows.push(targetStart);
  }

  sheet.getCell("A4").value = attendanceData.period.display;
  for (let dayIndex = 0; dayIndex < 31; dayIndex += 1) {
    const column = FIRST_DAY_COLUMN + dayIndex;
    const day = attendanceData.days[dayIndex] ?? null;
    sheet.getCell(6, column).value = day ? weekdayName(attendanceData.period.start.year, attendanceData.period.start.month, day) : null;
    const dayCell = sheet.getCell(7, column);
    dayCell.value = day;
    dayCell.numFmt = "0";
  }
  sheet.views = [{ state: "frozen", ySplit: 7, topLeftCell: "A8" }];

  for (let index = 0; index < employeeRows.length; index += 1) {
    const row = employeeRows[index];
    clearExceptColumns(sheet, row, new Set(TEMPLATE_RETAINED_COLUMNS));
    const rowsToClear = index === 0 ? [row + 3, row + 4, row + 5] : [row + 1, row + 2, row + 3];
    for (const rowNumber of rowsToClear) clearExceptColumns(sheet, rowNumber, new Set([1]));
  }

  attendanceData.employees.forEach((employee, index) => {
    const row = employeeRows[index];
    const firstEmployee = index === 0;
    const checkInRow = row + (firstEmployee ? 3 : 1);
    const checkOutRow = row + (firstEmployee ? 4 : 2);
    const statusRow = row + (firstEmployee ? 5 : 3);
    const fixedCheckIn = normalizeCheckInTime(employee.fixedCheckIn);
    const weekOffDays = normalizeWeekOffDays(employee.weekOffDays);

    for (const [key, column] of Object.entries(METADATA_COLUMNS)) {
      sheet.getCell(row, column).value = employee.metadata[key];
    }
    function setClock(rowNumber, dayIndex, value) {
      const cell = sheet.getCell(rowNumber, FIRST_DAY_COLUMN + dayIndex);
      const seconds = attendanceClockSeconds(value);
      cell.value = seconds === null ? value : seconds / 86_400;
      if (seconds !== null) cell.numFmt = EXCEL_CLOCK_FORMAT;
    }

    employee.checkIn.forEach((value, dayIndex) => {
      setClock(checkInRow, dayIndex, value);
    });
    employee.checkOut.forEach((value, dayIndex) => {
      const dayNumber = attendanceData.days[dayIndex];
      const weekOff = isWeekOffDay(
        attendanceData.period.start.year,
        attendanceData.period.start.month,
        dayNumber,
        weekOffDays,
      );
      const checkInValue = employee.checkIn[dayIndex];
      const checkOutValue = value == null && checkInValue != null
        ? expectedCheckOutTime(fixedCheckIn)
        : value;
      setClock(checkOutRow, dayIndex, weekOff ? null : checkOutValue);
    });
    employee.status.forEach((value, dayIndex) => {
      const dayNumber = attendanceData.days[dayIndex];
      const weekOff = isWeekOffDay(
        attendanceData.period.start.year,
        attendanceData.period.start.month,
        dayNumber,
        weekOffDays,
      );
      if (weekOff) {
        sheet.getCell(statusRow, FIRST_DAY_COLUMN + dayIndex).value = "WO";
        sheet.getCell(checkInRow, FIRST_DAY_COLUMN + dayIndex).value = null;
        sheet.getCell(checkOutRow, FIRST_DAY_COLUMN + dayIndex).value = null;
      } else {
        sheet.getCell(statusRow, FIRST_DAY_COLUMN + dayIndex).value = value;
      }
    });

    const scheduledCheckIn = employee.checkIn.map((value, dayIndex) =>
      weekOffDays.some((day) => isWeekOffDay(
        attendanceData.period.start.year,
        attendanceData.period.start.month,
        attendanceData.days[dayIndex],
        weekOffDays,
      )) ? null : value,
    );
    const scheduledCheckOut = employee.checkOut.map((value, dayIndex) => {
      const weekOff = isWeekOffDay(
        attendanceData.period.start.year,
        attendanceData.period.start.month,
        attendanceData.days[dayIndex],
        weekOffDays,
      );
      if (weekOff) return null;
      return value == null && scheduledCheckIn[dayIndex] != null
        ? expectedCheckOutTime(fixedCheckIn)
        : value;
    });
    const scheduledStatuses = employee.status.map((value, dayIndex) => {
      const weekOff = isWeekOffDay(
        attendanceData.period.start.year,
        attendanceData.period.start.month,
        attendanceData.days[dayIndex],
        weekOffDays,
      );
      return weekOff ? "WO" : value;
    });
    const lateMarks = (employee.baseLateMarks ?? 0)
      + countScheduleLateMarks(scheduledCheckIn, scheduledCheckOut, fixedCheckIn);
    const lateMarkHalfDays = halfDaysFromLateMarks(lateMarks);
    const workingDays = countWorkingDays(scheduledCheckIn, scheduledStatuses);
    const afterLateWorkingDays = calculateAfterLateWorkingDays(workingDays, lateMarks);

    sheet.getCell(statusRow, SUMMARY_COLUMNS.totalDays).value = employee.totalDays;
    sheet.getCell(statusRow, SUMMARY_COLUMNS.workingDays).value = workingDays;
    sheet.getCell(statusRow, SUMMARY_COLUMNS.leaves).value = employee.leaves;
    sheet.getCell(statusRow, SUMMARY_COLUMNS.lateMarks).value = lateMarks;
    sheet.getCell(statusRow, SUMMARY_COLUMNS.halfDays).value = lateMarkHalfDays;
    sheet.getCell(statusRow, SUMMARY_COLUMNS.afterLateWorkingDays).value = afterLateWorkingDays;
    sheet.getCell(statusRow, SUMMARY_COLUMNS.name).value = employee.metadata.name;
    sheet.getCell(statusRow, SUMMARY_COLUMNS.paidLeaveBalance).value = null;
    setLateMarkBaseline(workbook, employee.personId, employee.baseLateMarks);
    setEmployeeWorkSchedule(workbook, employee.personId, fixedCheckIn, weekOffDays);
  });

  const activeEmployeeRows = employeeRows.slice(0, attendanceData.employees.length);
  colorAttendanceReport(sheet, activeEmployeeRows, attendanceData.employees);

  const lastEmployeeIndex = attendanceData.employees.length - 1;
  const lastEmployeeRow = activeEmployeeRows[lastEmployeeIndex];
  const lastStatusRow = lastEmployeeIndex === 0
    ? lastEmployeeRow + 5
    : lastEmployeeRow + 3;
  if (lastStatusRow < sheet.rowCount) {
    for (const [key, merge] of Object.entries(sheet._merges ?? {})) {
      if ((merge.model?.top ?? 0) > lastStatusRow || (merge.model?.bottom ?? 0) > lastStatusRow) {
        delete sheet._merges[key];
      }
    }
    if (Array.isArray(sheet.model.merges)) {
      sheet.model.merges = sheet.model.merges.filter((merge) => {
        const rows = Array.from(String(merge).matchAll(/\d+/g), (match) => Number(match[0]));
        return rows.every((row) => row <= lastStatusRow);
      });
    }
    sheet._rows.length = lastStatusRow;
    sheet.model.rows = sheet.model.rows.slice(0, lastStatusRow);
  }
  return workbook;
}

