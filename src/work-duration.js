const SECONDS_PER_DAY = 24 * 60 * 60;
const MINIMUM_WORK_SECONDS = 9 * 60 * 60;
const EXCEL_EPOCH_MS = Date.UTC(1899, 11, 30);
const EXCEL_1904_EPOCH_MS = Date.UTC(1904, 0, 1);

export function excelClockDateSeconds(date) {
  const ms = date.getTime();
  const dayMs = SECONDS_PER_DAY * 1000;
  return [EXCEL_EPOCH_MS, EXCEL_1904_EPOCH_MS].includes(Math.floor(ms / dayMs) * dayMs)
    ? (ms % dayMs + dayMs) % dayMs / 1000
    : null;
}

function parseTimestamp(value) {
  if (value == null || typeof value === "boolean") return null;
  if (value instanceof Date) {
    const clockSeconds = excelClockDateSeconds(value);
    if (clockSeconds !== null) return { type: "time", value: clockSeconds };
    const milliseconds = value.getTime();
    return Number.isFinite(milliseconds) ? { type: "absolute", value: milliseconds / 1000 } : null;
  }
  if (typeof value === "number") {
    if (!Number.isFinite(value) || value < 0) return null;
    return value < 1
      ? { type: "time", value: value * SECONDS_PER_DAY }
      : { type: "absolute", value: (EXCEL_EPOCH_MS + value * 86400000) / 1000 };
  }
  if (typeof value === "object") {
    if ("result" in value) return parseTimestamp(value.result);
    if (Array.isArray(value.richText)) return parseTimestamp(value.richText.map((item) => item.text ?? "").join(""));
    if (typeof value.text === "string") return parseTimestamp(value.text);
    return null;
  }

  const text = String(value).trim();
  if (!text || ["-", "false", "no"].includes(text.toLowerCase())) return null;

  const timeMatch = text.match(/^(\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d{1,3}))?)?\s*(am|pm)?$/i);
  if (timeMatch) {
    let hours = Number(timeMatch[1]);
    const minutes = Number(timeMatch[2]);
    const seconds = Number(timeMatch[3] ?? 0);
    const milliseconds = Number((timeMatch[4] ?? "").padEnd(3, "0") || 0);
    const meridiem = timeMatch[5]?.toLowerCase();
    if (minutes > 59 || seconds > 59) return null;
    if (meridiem) {
      if (hours < 1 || hours > 12) return null;
      hours = (hours % 12) + (meridiem === "pm" ? 12 : 0);
    } else if (hours > 23) {
      return null;
    }
    return {
      type: "time",
      value: hours * 3600 + minutes * 60 + seconds + milliseconds / 1000,
    };
  }

  if (/^\d+(?:\.\d+)?$/.test(text)) return parseTimestamp(Number(text));
  if (/^\d{4}[-/]\d{1,2}[-/]\d{1,2}/.test(text)) {
    const milliseconds = Date.parse(text);
    return Number.isFinite(milliseconds) ? { type: "absolute", value: milliseconds / 1000 } : null;
  }
  return null;
}

function getWorkDuration(checkIn, checkOut) {
  const start = parseTimestamp(checkIn);
  const end = parseTimestamp(checkOut);
  if (!start || !end || start.type !== end.type) return null;

  let duration = end.value - start.value;
  if (start.type === "time" && duration < 0) duration += SECONDS_PER_DAY;
  return duration;
}

export function hasMinimumWorkDuration(checkIn, checkOut) {
  const duration = getWorkDuration(checkIn, checkOut);
  return duration !== null && duration >= MINIMUM_WORK_SECONDS;
}

export function hasShortWorkDuration(checkIn, checkOut) {
  const duration = getWorkDuration(checkIn, checkOut);
  return duration !== null && duration >= 0 && duration < MINIMUM_WORK_SECONDS;
}

export function parseWorkTimestampSeconds(value) {
  const parsed = parseTimestamp(value);
  if (!parsed) return null;
  if (parsed.type === "time") return parsed.value;
  const date = new Date(parsed.value * 1000);
  return date.getHours() * 3600 + date.getMinutes() * 60 + date.getSeconds();
}

export function attendanceClockSeconds(value) {
  if (typeof value === "string" && !value.includes(":")) return null;
  const parsed = parseTimestamp(value);
  return parsed?.type === "time" ? parsed.value : null;
}
