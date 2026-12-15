import { hasShortWorkDuration, parseWorkTimestampSeconds } from "./work-duration.js";
import { normalizeCheckInTime, normalizeWeekOffDays, checkInTimeSeconds } from "./work-schedule.js";

const METADATA_SHEET_NAME = "_DaymarkData";
const HALF_DAY_MARKS = 3;

export function countShortWorkDays(checkIns, checkOuts) {
  return checkIns.reduce(
    (count, checkIn, index) => count + Number(hasShortWorkDuration(checkIn, checkOuts[index])),
    0,
  );
}

export function countLateMarkAttendance(checkIns, fixedCheckIns) {
  return checkIns.reduce((count, checkIn, index) => {
    const arrivalSeconds = parseWorkTimestampSeconds(checkIn);
    if (arrivalSeconds === null) return count;
    const fixedSeconds = checkInTimeSeconds(fixedCheckIns?.[index] ?? "10:00");
    const bufferEnd = fixedSeconds + 10 * 60;
    const halfDayThreshold = fixedSeconds + 30 * 60;
    if (arrivalSeconds <= bufferEnd) return count;
    if (arrivalSeconds <= halfDayThreshold) return count + 1;
    return count + 3;
  }, 0);
}

export function countScheduleLateMarks(checkIns, checkOuts, fixedCheckIn = "10:00", overrides = new Map()) {
  return checkIns.reduce((count, checkIn, index) => {
    if (overrides.has(index)) return count + overrides.get(index);
    const arrivalSeconds = parseWorkTimestampSeconds(checkIn);
    if (arrivalSeconds === null) return count;

    const fixedSeconds = checkInTimeSeconds(fixedCheckIn);
    const bufferEnd = fixedSeconds + 10 * 60;
    const halfDayThreshold = fixedSeconds + 30 * 60;
    if (arrivalSeconds > halfDayThreshold) return count + 3;
    if (arrivalSeconds > bufferEnd) return count + 1;
    if (hasShortWorkDuration(checkIn, checkOuts[index])) return count + 1;
    return count;
  }, 0);
}

export function normalizeLateMarkCount(value, label = "Late marks") {
  if (value == null || String(value).trim() === "" || String(value).trim() === "-") return 0;
  const count = typeof value === "number" ? value : Number(String(value).trim());
  if (!Number.isFinite(count) || count < 0) {
    throw new Error(`${label} must be a non-negative number.`);
  }
  return count;
}

export function getLateMarkBaseline(workbook, personId, fallback) {
  if (!personId) return fallback;
  const sheet = workbook.getWorksheet(METADATA_SHEET_NAME);
  if (!sheet) return fallback;

  for (let row = 2; row <= sheet.rowCount; row += 1) {
    if (String(sheet.getCell(row, 1).value ?? "").trim() === personId) {
      return normalizeLateMarkCount(sheet.getCell(row, 2).value, `${personId}'s original late marks`);
    }
  }
  return fallback;
}

export function setLateMarkBaseline(workbook, personId, count) {
  if (!personId) return;
  let sheet = workbook.getWorksheet(METADATA_SHEET_NAME);
  if (!sheet) {
    sheet = workbook.addWorksheet(METADATA_SHEET_NAME);
    sheet.state = "veryHidden";
    sheet.addRow(["Person ID", "Original Late Marks"]);
  }

  sheet.state = "veryHidden";
  for (let row = 2; row <= sheet.rowCount; row += 1) {
    if (String(sheet.getCell(row, 1).value ?? "").trim() === personId) {
      sheet.getCell(row, 2).value = count;
      return;
    }
  }
  sheet.addRow([personId, count]);
}

export function setEmployeeWorkSchedule(workbook, personId, fixedCheckIn, weekOffDays) {
  if (!personId) return;
  let sheet = workbook.getWorksheet(METADATA_SHEET_NAME);
  if (!sheet) {
    sheet = workbook.addWorksheet(METADATA_SHEET_NAME);
    sheet.state = "veryHidden";
  }
  sheet.state = "veryHidden";
  let header = sheet.getRow(1);
  if (!header.getCell(3).value) header.getCell(3).value = "Fixed Check-in";
  if (!header.getCell(4).value) header.getCell(4).value = "Week Off Days";

  for (let row = 2; row <= sheet.rowCount; row += 1) {
    if (String(sheet.getCell(row, 1).value ?? "").trim() === personId) {
      sheet.getCell(row, 3).value = normalizeCheckInTime(fixedCheckIn);
      sheet.getCell(row, 4).value = normalizeWeekOffDays(weekOffDays).join(",");
      return;
    }
  }
  sheet.addRow([personId, 0, normalizeCheckInTime(fixedCheckIn), normalizeWeekOffDays(weekOffDays).join(",")]);
}

export function getEmployeeWorkSchedule(workbook, personId, fallbackCheckIn = "10:00") {
  const sheet = workbook.getWorksheet(METADATA_SHEET_NAME);
  if (!sheet || !personId) return { fixedCheckIn: normalizeCheckInTime(fallbackCheckIn), weekOffDays: [] };
  for (let row = 2; row <= sheet.rowCount; row += 1) {
    if (String(sheet.getCell(row, 1).value ?? "").trim() === personId) {
      const fixedCheckIn = normalizeCheckInTime(sheet.getCell(row, 3).value, fallbackCheckIn);
      const weekOffDays = normalizeWeekOffDays(
        String(sheet.getCell(row, 4).value ?? "")
          .split(",")
          .map((day) => day.trim())
          .filter(Boolean),
      );
      return { fixedCheckIn, weekOffDays };
    }
  }
  return { fixedCheckIn: normalizeCheckInTime(fallbackCheckIn), weekOffDays: [] };
}

export function readDailyLateMarkOverrides(workbook, personId) {
  const sheet = workbook.getWorksheet("_DaymarkLateMarkOverrides");
  const overrides = new Map();
  if (!sheet) return overrides;
  for (let row = 2; row <= sheet.rowCount; row += 1) {
    if (String(sheet.getCell(row, 1).value ?? "").trim() !== personId) continue;
    const index = sheet.getCell(row, 2).value;
    const marks = sheet.getCell(row, 3).value;
    if (Number.isInteger(index) && index >= 0 && index < 31 && Number.isInteger(marks) && marks >= 0) {
      overrides.set(index, marks);
    }
  }
  return overrides;
}

export function setDailyLateMarkOverride(workbook, personId, index, marks) {
  let sheet = workbook.getWorksheet("_DaymarkLateMarkOverrides");
  if (!sheet) {
    sheet = workbook.addWorksheet("_DaymarkLateMarkOverrides", { state: "veryHidden" });
    sheet.addRow(["Person ID", "Attendance column index", "Late marks"]);
  }
  for (let row = 2; row <= sheet.rowCount; row += 1) {
    if (String(sheet.getCell(row, 1).value ?? "").trim() === personId && sheet.getCell(row, 2).value === index) {
      sheet.getCell(row, 3).value = marks;
      return;
    }
  }
  sheet.addRow([personId, index, marks]);
}

export function halfDaysFromLateMarks(count) {
  return Math.floor(count / HALF_DAY_MARKS);
}

export function calculateAfterLateWorkingDays(workingDays, lateMarkCount) {
  const lateMarkHalfDays = halfDaysFromLateMarks(lateMarkCount);
  return Math.max(0, workingDays - (lateMarkHalfDays / 2));
}
