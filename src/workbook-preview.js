import { attendanceClockSeconds, excelClockDateSeconds } from "./work-duration.js";
import { EXCEL_CLOCK_FORMAT, REPORT_COLORS } from "./workbook-styles.js";

const WEEKLY_OFF_STATUSES = new Set(["WO", "WEEKLY OFF", "WEEK OFF"]);

export function getWorkbookPreviewDimensions(worksheet) {
  return {
    rowCount: worksheet.rowCount,
    columnCount: worksheet.columnCount,
  };
}

export function getWorkbookCellText(cell) {
  if (cell.isMerged && cell.master.address !== cell.address) return "";
  if (cell.value === null || cell.value === undefined) return "";
  const seconds = cell.value instanceof Date ? excelClockDateSeconds(cell.value)
    : [EXCEL_CLOCK_FORMAT.toLowerCase(), "hh:mm:ss", "hh:mm:ss am/pm"].includes(cell.numFmt?.toLowerCase()) && typeof cell.value === "number" &&
      cell.value >= 0 && cell.value < 1 ? cell.value * 86_400
      : typeof cell.value === "string" ? attendanceClockSeconds(cell.value) : null;
  if (seconds !== null) {
    const total = Math.round(seconds) % 86_400;
    const hour = Math.floor(total / 3600);
    const clock = [hour % 12 || 12, Math.floor(total / 60) % 60]
      .map((part) => String(part).padStart(2, "0")).join(":");
    return clock + (hour < 12 ? " AM" : " PM");
  }
  return cell.text ?? "";
}

export function getWorkbookCellStyle(cell) {
  return cell.isMerged ? cell.master.style : cell.style;
}

export function getWorkbookPreviewFillColor(cell, isStatusCell = false, isUnclassifiedStatusDay = false) {
  if (isUnclassifiedStatusDay) return undefined;
  const status = getWorkbookCellText(cell).trim().toUpperCase();
  if (isStatusCell && WEEKLY_OFF_STATUSES.has(status)) return `FF${REPORT_COLORS.weeklyOff}`;
  if (isStatusCell && ["A", "ABSENT"].includes(status)) return `FF${REPORT_COLORS.absent}`;
  const fillColor = getWorkbookCellStyle(cell).fill?.fgColor?.argb;
  if (typeof fillColor === "string" && fillColor.slice(-6).toUpperCase() === "F14C4C") {
    return `FF${REPORT_COLORS.shortTime}`;
  }
  return fillColor;
}

export function getWorkbookPreviewFillTone(argb) {
  if (typeof argb !== "string" || !/^(?:[0-9a-f]{6}|[0-9a-f]{8})$/i.test(argb)) return "theme";
  if (argb.length === 8 && argb.slice(0, 2).toLowerCase() === "00") return "theme";

  const hex = argb.slice(-6);
  const channels = [0, 2, 4].map((offset) => {
    const channel = Number.parseInt(hex.slice(offset, offset + 2), 16) / 255;
    return channel <= 0.04045 ? channel / 12.92 : ((channel + 0.055) / 1.055) ** 2.4;
  });
  const luminance = channels[0] * 0.2126 + channels[1] * 0.7152 + channels[2] * 0.0722;
  return luminance > 0.2 ? "light" : "dark";
}
