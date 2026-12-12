export function meetSessionInterval(session, liveThrough) {
  const start = Date.parse(session.checkInAt);
  const end = session.checkOutAt ? Date.parse(session.checkOutAt) : liveThrough;
  return Number.isFinite(start) && Number.isFinite(end) && end >= start ? { start, end } : null;
}

export function dailyMeetSeconds(sessions, date, liveThrough) {
  const dayStart = Date.parse(date + "T00:00:00+05:30");
  if (!Number.isFinite(dayStart)) return null;
  const dayEnd = dayStart + 86_400_000;
  const intervals = sessions.flatMap((session) => {
    const interval = meetSessionInterval(session, liveThrough);
    if (!interval) return [];
    const start = Math.max(dayStart, interval.start);
    const end = Math.min(dayEnd, interval.end);
    return end >= start ? [{ start, end }] : [];
  }).sort((a, b) => a.start - b.start);
  if (!intervals.length) return null;
  let coveredThrough = dayStart;
  let total = 0;
  for (const interval of intervals) {
    total += Math.max(0, interval.end - Math.max(interval.start, coveredThrough));
    coveredThrough = Math.max(coveredThrough, interval.end);
  }
  return Math.floor(total / 1000);
}
