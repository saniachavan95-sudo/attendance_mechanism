import { APPROVED_HALF_DAY } from "./paid-leaves.js";
import { extractDetailedReportEmployees } from "./reports.js";
import { excelClockDateSeconds, parseWorkTimestampSeconds } from "./work-duration.js";
import { EXCEL_CLOCK_FORMAT } from "./workbook-styles.js";
import { recalculateWorkingDayTotals } from "./attendance.js";

const SYNC_SHEET_NAME = "_DaymarkWFHSync";
const PAID_LEAVE_STATUSES = new Set(["SL", "PL", "CL", "DL", "DH", "L", "LEAVE", APPROVED_HALF_DAY]);
const WEEK_OFF_STATUSES = new Set(["WO", "WEEKLY OFF", "WEEK OFF"]);
const ABSENT_STATUSES = new Set(["", "A", "A-#", "ABSENT"]);

function timeParts(timestamp, timeZone) {
  const parts = new Intl.DateTimeFormat("en-GB", {
    timeZone,
    hour: "2-digit",
    minute: "2-digit",
    second: "2-digit",
    hourCycle: "h23",
  }).formatToParts(new Date(timestamp));
  const values = Object.fromEntries(parts.map((part) => [part.type, part.value]));
  return Number(values.hour) * 3600 + Number(values.minute) * 60 + Number(values.second);
}

function excelTime(timestamp, timeZone) {
  return timeParts(timestamp, timeZone) / 86400;
}

function cellValueIsPresent(value) {
  return parseWorkTimestampSeconds(value) !== null;
}

function hasOfficePunch(status, checkIn, checkOut) {
  return status?.trim().toUpperCase() !== "WFH" &&
    (cellValueIsPresent(checkIn) || cellValueIsPresent(checkOut));
}

function markerMap(workbook) {
  const sheet = workbook.getWorksheet(SYNC_SHEET_NAME);
  const markers = new Map();
  if (!sheet) return markers;
  for (let row = 2; row <= sheet.rowCount; row += 1) {
    const personId = String(sheet.getCell(row, 1).value ?? "").trim();
    const date = String(sheet.getCell(row, 2).value ?? "").trim();
    if (personId && date) markers.set(`${personId}\u0000${date}`, {
      row,
      recordId: sheet.getCell(row, 3).value,
      checkInSeconds: sheet.getCell(row, 4).value,
      checkOutSeconds: sheet.getCell(row, 5).value,
    });
  }
  return markers;
}

function hasExpectedSyncValues(sheet, locations, marker) {
  const checkIn = parseWorkTimestampSeconds(sheet.getCell(locations.checkInRow, locations.column).value);
  const checkOut = parseWorkTimestampSeconds(sheet.getCell(locations.checkOutRow, locations.column).value);
  return (
    String(sheet.getCell(locations.statusRow, locations.column).value ?? "").trim().toUpperCase() === "WFH" &&
    checkIn !== null &&
    Math.round(checkIn) === marker.checkInSeconds &&
    (marker.checkOutSeconds === null
      ? checkOut === null
      : checkOut !== null && Math.round(checkOut) === marker.checkOutSeconds)
  );
}

function needsClockFormat(cell) {
  if (cell.numFmt?.toLowerCase() === EXCEL_CLOCK_FORMAT.toLowerCase()) return false;
  return typeof cell.value === "number" && cell.value >= 0 && cell.value < 1
    || cell.value instanceof Date && excelClockDateSeconds(cell.value) !== null;
}

function cameraRemark(cameraDay) {
  if (!cameraDay) return "Camera OFF duration: 0 seconds. No camera monitoring data available.";
  const intervals = cameraDay.intervals.map((interval) =>
    `${interval.startAt} – ${interval.endAt ?? "ongoing"} (${interval.durationSeconds}s)`,
  );
  const coverage = cameraDay.coverageStatus ?? "not monitored";
  const allowedMinutes = Math.floor(cameraDay.allowedDurationSeconds / 60);
  const exceeded = cameraDay.exceeded
    ? `Exceeded ${allowedMinutes}-minute allowance by ${cameraDay.excessDurationSeconds} seconds.`
    : `${allowedMinutes}-minute allowance not exceeded.`;
  return [
    `Total confirmed camera OFF: ${cameraDay.actualDurationSeconds} seconds.`,
    `Intervals: ${intervals.length ? intervals.join("; ") : "none"}.`,
    exceeded,
    `Monitoring coverage: ${coverage}.`,
  ].join(" ");
}

export function meetRangeForWfhWorkbook(employees, reportMonth) {
  const dates = new Set();
  const employeeDays = new Set();
  for (const employee of employees) {
    for (const { date, status, checkIn, checkOut } of employee.dailyAttendance) {
      if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || !date.startsWith(reportMonth + "-")) continue;
      if (hasOfficePunch(status, checkIn, checkOut)) continue;
      dates.add(date);
      employeeDays.add(JSON.stringify([employee.personId, date]));
    }
  }
  const ordered = [...dates].sort();
  return ordered.length ? {
    fromDate: ordered[0],
    toDate: ordered.at(-1),
    employeeDays,
  } : null;
}

export function previewWfhWorkbookSync(workbook, records, {
  reportMonth,
  selectedPersonIds = null,
  timeZone = "Asia/Kolkata",
  cameraOffByDay = [],
  mappings = [],
} = {}) {
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(reportMonth)) {
    throw new TypeError("The report month is invalid.");
  }
  const sheet = workbook.worksheets[0];
  if (!sheet) throw new Error("The detailed report does not contain a worksheet.");
  const employees = extractDetailedReportEmployees(workbook);
  const employeeMap = new Map(employees.map((employee) => [employee.personId, employee]));
  const markers = markerMap(workbook);
  const recordsForMonth = records.filter((record) =>
    record.status === "WFH" &&
    record.source !== "MOCK_SIMULATED" &&
    record.meetParticipantName === undefined &&
    record.attendanceDate.startsWith(reportMonth) &&
    (!selectedPersonIds || selectedPersonIds.has(record.personId)),
  );
  const duplicates = new Set();
  return recordsForMonth.map((record) => {
    const dayKey = `${record.personId}\u0000${record.attendanceDate}`;
    const employee = employeeMap.get(record.personId);
    const personDay = `${record.personId}\u0000${record.attendanceDate}`;
    if (duplicates.has(personDay)) {
      return { record, personId: record.personId, attendanceDate: record.attendanceDate, conflict: "Duplicate WFH records exist for this employee and date." };
    }
    duplicates.add(personDay);
    if (!employee) {
      return { record, personId: record.personId, attendanceDate: record.attendanceDate, conflict: "Person ID is not included in this report." };
    }
    const dayIndex = Number(record.attendanceDate.slice(-2)) - 1;
    const locations = employee.cellLocations.daily[dayIndex];
    if (!locations || employee.dailyAttendance[dayIndex]?.date !== record.attendanceDate) {
      return { record, employee, personId: record.personId, attendanceDate: record.attendanceDate, conflict: "Attendance date is outside this report's calendar days." };
    }
    const current = employee.dailyAttendance[dayIndex];
    const normalizedStatus = current.status.trim().toUpperCase();
    if (hasOfficePunch(normalizedStatus,
      sheet.getCell(locations.checkInRow, locations.column).value,
      sheet.getCell(locations.checkOutRow, locations.column).value,
    )) {
      return {
        record, employee, personId: record.personId, attendanceDate: record.attendanceDate,
        officeAttendance: true,
        conflict: "Existing biometric attendance takes priority. WFH was skipped for this day.",
      };
    }
    const marker = markers.get(dayKey);
    const alreadySynced = marker && hasExpectedSyncValues(sheet, locations, marker);
    const cameraDay = cameraOffByDay.find((item) =>
      item.personId === record.personId && item.attendanceDate === record.attendanceDate,
    );
    if (cameraDay) cameraDay.coverageStatus = record.monitoringCoverageStatus;

    if (!record.checkInAt) {
      return { record, employee, personId: record.personId, attendanceDate: record.attendanceDate, conflict: "WFH record has no check-in; no attendance will be fabricated." };
    }
    if (WEEK_OFF_STATUSES.has(normalizedStatus)) {
      return { record, employee, personId: record.personId, attendanceDate: record.attendanceDate, conflict: "Weekly-off status must be reviewed by HR." };
    }
    if (PAID_LEAVE_STATUSES.has(normalizedStatus)) {
      return { record, employee, personId: record.personId, attendanceDate: record.attendanceDate, conflict: "Paid-leave status must be reviewed by HR." };
    }
    if (alreadySynced) {
      return {
        record,
        employee,
        locations,
        personId: record.personId,
        attendanceDate: record.attendanceDate,
        cameraRemark: cameraRemark(cameraDay),
        checkInSeconds: timeParts(record.checkInAt, timeZone),
        checkOutSeconds: record.checkOutAt ? timeParts(record.checkOutAt, timeZone) : null,
        timeZone,
        alreadySynced: true,
        needsTimeFormat: [locations.checkInRow, locations.checkOutRow].some((row) =>
          needsClockFormat(sheet.getCell(row, locations.column)),
        ),
        conflict: null,
      };
    }
    if (!ABSENT_STATUSES.has(normalizedStatus) ||
      cellValueIsPresent(sheet.getCell(locations.checkInRow, locations.column).value) ||
      cellValueIsPresent(sheet.getCell(locations.checkOutRow, locations.column).value)) {
      return { record, employee, personId: record.personId, attendanceDate: record.attendanceDate, conflict: "Existing biometric attendance or HR-entered values will be preserved." };
    }
    return {
      record,
      employee,
      locations,
      personId: record.personId,
      employeeName: mappings.find((mapping) => mapping.personId === record.personId)?.employeeName ?? employee.name,
      attendanceDate: record.attendanceDate,
      cameraRemark: cameraRemark(cameraDay),
      checkInSeconds: timeParts(record.checkInAt, timeZone),
      checkOutSeconds: record.checkOutAt ? timeParts(record.checkOutAt, timeZone) : null,
      timeZone,
      alreadySynced: false,
      conflict: null,
    };
  });
}

export function applyWfhWorkbookSync(workbook, preview, approvedKeys) {
  const sheet = workbook.worksheets[0];
  if (!sheet) throw new Error("The detailed report does not contain a worksheet.");
  const approved = preview.filter((item) =>
    !item.conflict && approvedKeys.has(`${item.personId}\u0000${item.attendanceDate}`),
  );
  const toApply = approved.filter((item) => !item.alreadySynced);
  const toFormat = approved.filter((item) => item.needsTimeFormat);
  for (const { locations } of toFormat) {
    for (const row of [locations.checkInRow, locations.checkOutRow]) {
      const cell = sheet.getCell(row, locations.column);
      if (needsClockFormat(cell)) cell.numFmt = EXCEL_CLOCK_FORMAT;
    }
  }
  const conflicts = preview.filter((item) => item.conflict);
  if (toApply.length === 0) {
    return { applied: 0, formatted: toFormat.length, alreadySynced: approved.length - toFormat.length, conflicts };
  }

  let metadata = workbook.getWorksheet(SYNC_SHEET_NAME);
  if (!metadata) {
    metadata = workbook.addWorksheet(SYNC_SHEET_NAME);
    metadata.addRow(["Person ID", "Attendance Date", "WFH Record ID", "Check-in Seconds IST", "Check-out Seconds IST"]);
  }
  metadata.state = "veryHidden";
  const rowByKey = new Map();
  for (let row = 2; row <= metadata.rowCount; row += 1) {
    rowByKey.set(`${metadata.getCell(row, 1).value}\u0000${metadata.getCell(row, 2).value}`, row);
  }

  for (const item of toApply) {
    const { record, locations } = item;
    const checkInCell = sheet.getCell(locations.checkInRow, locations.column);
    const checkOutCell = sheet.getCell(locations.checkOutRow, locations.column);
    const statusCell = sheet.getCell(locations.statusRow, locations.column);
    checkInCell.value = excelTime(record.checkInAt, item.timeZone);
    checkOutCell.value = record.checkOutAt ? excelTime(record.checkOutAt, item.timeZone) : null;
    checkInCell.numFmt = EXCEL_CLOCK_FORMAT;
    checkOutCell.numFmt = EXCEL_CLOCK_FORMAT;
    statusCell.value = "WFH";
    statusCell.note = item.cameraRemark;
    const key = `${item.personId}\u0000${item.attendanceDate}`;
    const rowNumber = rowByKey.get(key) ?? metadata.rowCount + 1;
    rowByKey.set(key, rowNumber);
    metadata.getCell(rowNumber, 1).value = item.personId;
    metadata.getCell(rowNumber, 2).value = item.attendanceDate;
    metadata.getCell(rowNumber, 3).value = record.id;
    metadata.getCell(rowNumber, 4).value = item.checkInSeconds;
    metadata.getCell(rowNumber, 5).value = item.checkOutSeconds;
  }

  recalculateWorkingDayTotals(workbook);
  return {
    applied: toApply.length,
    formatted: toFormat.length,
    alreadySynced: approved.length - toApply.length - toFormat.length,
    conflicts,
  };
}
