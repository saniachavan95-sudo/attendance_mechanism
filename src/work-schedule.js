const SECONDS_PER_DAY = 24 * 60 * 60;

export const WEEKDAYS = [
  { value: "1", label: "Mon" },
  { value: "2", label: "Tue" },
  { value: "3", label: "Wed" },
  { value: "4", label: "Thu" },
  { value: "5", label: "Fri" },
  { value: "6", label: "Sat" },
  { value: "0", label: "Sun" },
];

export function normalizeCheckInTime(value, fallback = "10:00") {
  const text = String(value ?? "").trim();
  const match = text.match(/^(\d{1,2}):(\d{2})$/);
  if (!match) return fallback;
  const hours = Number(match[1]);
  const minutes = Number(match[2]);
  if (hours > 23 || minutes > 59) return fallback;
  return `${String(hours).padStart(2, "0")}:${String(minutes).padStart(2, "0")}`;
}

export function normalizeWeekOffDays(value) {
  if (!Array.isArray(value)) return [];
  return [...new Set(value.map(String).filter((day) => WEEKDAYS.some((item) => item.value === day)))];
}

export function checkInTimeSeconds(value) {
  const normalized = normalizeCheckInTime(value);
  const [hours, minutes] = normalized.split(":").map(Number);
  return hours * 3600 + minutes * 60;
}

export function expectedCheckOutTime(checkInTime) {
  const seconds = (checkInTimeSeconds(checkInTime) + 9 * 3600) % SECONDS_PER_DAY;
  const hours = Math.floor(seconds / 3600);
  const minutes = Math.floor((seconds % 3600) / 60);
  return `${String(hours).padStart(2, "0")}:${String(minutes).padStart(2, "0")}`;
}

export function isWeekOffDay(year, month, dayNumber, weekOffDays) {
  if (!year || !month || !dayNumber) return false;
  const weekday = new Date(year, month - 1, dayNumber).getDay();
  return normalizeWeekOffDays(weekOffDays).includes(String(weekday));
}
