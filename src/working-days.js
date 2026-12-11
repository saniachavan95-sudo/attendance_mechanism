import { parseWorkTimestampSeconds } from "./work-duration.js";

const ADDITIONAL_WORKING_DAY_STATUSES = new Set([
  "WO",
  "WEEKLY OFF",
  "WEEK OFF",
  "WFH",
  "WORK FROM HOME",
  "WORK-FROM-HOME",
  "WORKFROMHOME",
  "REMOTE",
  "SL",
  "PL",
  "CL",
  "DL",
  "DH",
]);

export function countWorkingDays(checkIns, statuses, totalDays = Math.max(checkIns.length, statuses.length)) {
  const dayCount = Math.min(totalDays, Math.max(checkIns.length, statuses.length));
  let workingDays = 0;
  for (let index = 0; index < dayCount; index += 1) {
    const hasCheckIn = parseWorkTimestampSeconds(checkIns[index]) !== null;
    const normalizedStatus = String(statuses[index] ?? "").trim().toUpperCase();
    const hasWorkingStatus = ADDITIONAL_WORKING_DAY_STATUSES.has(normalizedStatus);
    workingDays += Number(hasCheckIn || hasWorkingStatus);
  }
  return workingDays;
}
