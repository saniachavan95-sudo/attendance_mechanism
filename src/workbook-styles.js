export const EXCEL_CLOCK_FORMAT = "hh:mm AM/PM";

export const REPORT_COLORS = Object.freeze({
  header: "176B55",
  headerText: "FFFFFF",
  subheader: "E6F2EB",
  metadata: "FFFF00",
  workedTime: "FFF0D1",
  shortTime: "F4CCCC",
  incompleteTime: "FCE5E2",
  present: "FFF0D1",
  absent: "F4CCCC",
  leave: "FFF0D1",
  weeklyOff: "DDEBF7",
  total: "EDF1F5",
  working: "FFF0D1",
  workFromHome: "E2F0D9",
  leaves: "E8F0FB",
  late: "F4CCCC",
  halfDay: "FCE5E2",
  afterLate: "E3F2E8",
  employeeName: "FFF2CC",
  balance: "FFC000",
  alternateRow: "F8FAF9",
});

export function applyCellFill(cell, color, { bold, fontColor } = {}) {
  if (cell.isMerged && cell.master.address !== cell.address) return;

  const style = structuredClone(cell.style);
  style.fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: `FF${color}` },
  };
  if (bold !== undefined || fontColor) {
    style.font = {
      ...style.font,
      ...(bold === undefined ? {} : { bold }),
      ...(fontColor ? { color: { argb: `FF${fontColor}` } } : {}),
    };
  }
  cell.style = style;
}

export function clearCellFill(cell) {
  if (cell.isMerged && cell.master.address !== cell.address) return;

  const style = structuredClone(cell.style);
  delete style.fill;
  cell.style = style;
}

export function applyRowFill(sheet, rowNumber, firstColumn, lastColumn, color, options) {
  for (let column = firstColumn; column <= lastColumn; column += 1) {
    applyCellFill(sheet.getCell(rowNumber, column), color, options);
  }
}
