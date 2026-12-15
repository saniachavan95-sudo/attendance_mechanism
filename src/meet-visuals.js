import { dailyMeetSeconds, meetSessionInterval } from "./meet-duration.js";

const hour = 3_600_000;
const dayMs = 24 * hour;
const clock = new Intl.DateTimeFormat("en-IN", { hour: "numeric", minute: "2-digit", hour12: true, timeZone: "Asia/Kolkata" });
const exactClock = new Intl.DateTimeFormat("en-IN", {
  hour: "numeric", minute: "2-digit", second: "2-digit", hour12: true, timeZone: "Asia/Kolkata",
});
const dateLabel = new Intl.DateTimeFormat("en-IN", { dateStyle: "medium", timeZone: "Asia/Kolkata" });
const dayStart = (date) => Date.parse(date + "T00:00:00+05:30");

function text(tag, value, className) {
  const element = document.createElement(tag);
  element.textContent = value;
  if (className) element.className = className;
  return element;
}

function duration(seconds) {
  if (seconds === null) return "Duration pending";
  return Math.floor(seconds / 3600) + "h " + Math.floor(seconds % 3600 / 60) + "m";
}

function name(row) {
  return row.personId ? row.employeeName + " (" + row.personId + ")" : (row.meetDisplayName || "Unmapped participant");
}

function knownSessions(row, liveThrough) {
  return (row.sessions ?? []).flatMap((session, index) => {
    const interval = meetSessionInterval(session, liveThrough);
    if (!interval) return [];
    return [{ ...interval, open: !session.checkOutAt, index }];
  });
}

export function initializeMeetVisuals(loadReplayDate, currentDate) {
  const id = (name) => document.getElementById(name);
  const setupTab = id("meet-visual-setup-tab");
  const setup = id("meet-visual-setup");
  const liveTab = id("meet-visual-live-tab");
  const replayTab = id("meet-visual-replay-tab");
  const live = id("meet-visual-live");
  const replay = id("meet-visual-replay");
  const liveDate = id("meet-visual-date");
  const replayDate = id("meet-replay-date");
  const groups = id("meet-visual-groups");
  const timeline = id("meet-session-timeline");
  const all = id("meet-timeline-all");
  const detail = id("meet-session-detail");
  const slider = id("meet-replay-time");
  const manualTime = id("meet-replay-manual-time");
  const manualTimeError = id("meet-replay-time-error");
  const replayBody = id("meet-replay-body");
  const replayEmpty = id("meet-replay-empty");
  const timeOutput = id("meet-replay-clock");
  const atTime = id("meet-replay-people");
  const events = id("meet-replay-events");
  let results = [];
  let today;
  let capturedAt;
  let activeTab = "live";
  let selectedEmployee = null;
  let selectedSession = null;
  let replayRows = [];
  let replayEvents = [];

  const tabs = [["setup", setupTab, setup], ["live", liveTab, live], ["replay", replayTab, replay]];

  function selectTab(tab, focus = false) {
    if (tab === "setup" && setupTab.hidden) return;
    activeTab = tab;
    for (const [key, button, panel] of tabs) {
      const selected = key === tab;
      button.setAttribute("aria-selected", String(selected));
      button.tabIndex = selected ? 0 : -1;
      panel.hidden = !selected;
      if (selected && focus) button.focus();
    }
    if (tab === "live") renderLive();
    else if (tab === "replay") prepareReplay();
  }

  function fillDates(select, dates, preferred) {
    const previous = select.value;
    select.replaceChildren(...dates.map((date) => new Option(dateLabel.format(dayStart(date)), date)));
    select.value = dates.includes(previous) ? previous : dates.includes(preferred) ? preferred : dates.at(-1) ?? "";
    select.disabled = dates.length === 0;
  }

  function renderLive() {
    const date = liveDate.value;
    const rows = results.filter((row) => row.attendanceDate === date);
    if (!rows.includes(selectedEmployee)) {
      const previous = selectedEmployee ? name(selectedEmployee) : null;
      selectedEmployee = rows.find((row) => name(row) === previous) ?? null;
    }
    groups.replaceChildren();
    if (!rows.length) {
      groups.append(text("p", "No Meet sessions in this preview for the selected day.", "wfh-help"));
      renderTimeline(rows, date);
      return;
    }

    const statusGroups = new Map([
      ["In Meet", []], ["Left", []], ["Leave not reported", []],
    ]);
    for (const row of rows) {
      const status = row.checkOutAt ? "Left" : date === today ? "In Meet" : "Leave not reported";
      statusGroups.get(status).push(row);
    }
    for (const [status, employees] of statusGroups) {
      if (!employees.length) continue;
      const group = document.createElement("section");
      const style = status === "In Meet" ? " is-live" : status === "Left" ? " has-left" : "";
      group.append(text("h4", status + " (" + employees.length + ")", "meet-visual-group-label" + style));
      const cards = document.createElement("div");
      cards.className = "meet-visual-cards";
      for (const row of employees) {
        const button = document.createElement("button");
        button.type = "button";
        button.className = "secondary-button meet-person-card";
        button.setAttribute("aria-pressed", String(selectedEmployee === row));
        const seconds = dailyMeetSeconds(row.sessions ?? [], date, date === today ? capturedAt : undefined);
        button.append(text("strong", name(row)), text("span", duration(seconds) + " · " +
          row.sessionCount + (row.sessionCount === 1 ? " session" : " sessions")));
        button.addEventListener("click", () => {
          selectedEmployee = selectedEmployee === row ? null : row;
          selectedSession = null;
          for (const card of groups.querySelectorAll(".meet-person-card")) {
            card.setAttribute("aria-pressed", String(card === button && selectedEmployee !== null));
          }
          renderTimeline(rows, date);
        });
        cards.append(button);
      }
      group.append(cards);
      groups.append(group);
    }
    renderTimeline(rows, date);
  }

  function renderTimeline(rows, date) {
    all.hidden = !selectedEmployee;
    timeline.replaceChildren();
    detail.hidden = true;
    const shown = selectedEmployee ? [selectedEmployee] : rows;
    const startOfDay = dayStart(date);
    const endOfDay = startOfDay + dayMs;
    const now = date === today ? capturedAt : undefined;
    const series = shown.map((row) => ({ row, sessions: knownSessions(row, now) }));
    const sessions = series.flatMap((item) => item.sessions);
    if (!sessions.length) {
      timeline.append(text("p", "No sessions with a usable join and end time to plot.", "wfh-help"));
      return;
    }
    const start = Math.max(startOfDay, startOfDay + Math.floor((Math.min(...sessions.map((session) => session.start)) - startOfDay) / hour) * hour);
    const last = Math.max(now ?? 0, ...sessions.map((session) => session.end));
    const end = Math.min(endOfDay, Math.max(start + hour, startOfDay + Math.ceil((last - startOfDay) / hour) * hour));
    const span = end - start;
    const axis = document.createElement("div");
    axis.className = "meet-timeline-row";
    const labels = document.createElement("div");
    labels.className = "meet-timeline-axis";
    for (let step = 0; step <= 4; step += 1) labels.append(text("span", clock.format(start + span * step / 4)));
    axis.append(text("span", "IST"), labels);
    timeline.append(axis);

    for (const { row, sessions: intervals } of series) {
      const line = document.createElement("div");
      line.className = "meet-timeline-row";
      const track = document.createElement("div");
      track.className = "meet-timeline-track";
      if (now !== undefined && now >= start && now <= end) {
        const marker = text("span", "", "meet-timeline-now");
        marker.style.left = ((now - start) / span * 100) + "%";
        marker.title = "Last updated at " + clock.format(now);
        track.append(marker);
      }
      for (const interval of intervals) {
        const left = Math.max(interval.start, start);
        const right = Math.min(interval.end, end);
        if (right < left) continue;
        const block = document.createElement("button");
        block.type = "button";
        block.className = "meet-timeline-block" + (interval.open ? " is-live" : "");
        block.style.left = ((left - start) / span * 100) + "%";
        block.style.width = ((right - left) / span * 100) + "%";
        block.title = name(row) + " · " + clock.format(interval.start) + "–" +
          (interval.open ? "In Meet" : clock.format(interval.end));
        block.setAttribute("aria-label", block.title);
        const key = JSON.stringify([row.personId, row.meetDisplayName, date, interval.start, interval.index]);
        const showDetail = () => {
          detail.textContent = name(row) + " · Joined " + clock.format(interval.start) + " · " +
            (interval.open ? "Still in Meet" : "Left " + clock.format(interval.end)) + " · " +
            duration(Math.floor((interval.end - interval.start) / 1000));
          detail.hidden = false;
        };
        block.addEventListener("click", () => {
          selectedSession = key;
          showDetail();
        });
        if (selectedSession === key) showDetail();
        track.append(block);
      }
      if (!intervals.length) track.append(text("span", "End time unavailable", "meet-timeline-unavailable"));
      line.append(text("span", name(row)), track);
      timeline.append(line);
    }
  }

  function prepareReplay() {
    const date = replayDate.value;
    const start = dayStart(date);
    const end = start + dayMs;
    replayRows = results.filter((row) => row.attendanceDate === date);
    replayEvents = replayRows.flatMap((row) => (row.sessions ?? []).flatMap((session) => {
      const join = Date.parse(session.checkInAt);
      const leave = Date.parse(session.checkOutAt);
      return [
        ...(join >= start && join < end ? [{ time: join, row, label: "joined" }] : []),
        ...(Number.isFinite(leave) && leave >= join && leave >= start && leave < end
          ? [{ time: leave, row, label: "left" }] : []),
      ];
    })).sort((a, b) => a.time - b.time);
    replayBody.hidden = replayEvents.length === 0;
    replayEmpty.hidden = !replayBody.hidden;
    if (!replayEvents.length) {
      replayEmpty.textContent = date ? "No Meet sessions to replay in the current preview for this date."
        : "Choose a past date to load its Meet replay.";
      return;
    }
    const firstEventTime = Math.floor(replayEvents[0].time / 1000) * 1000;
    const high = end - 1000;
    const previous = Number(slider.value);
    const sameDate = slider.dataset.date === date;
    slider.min = String(start);
    slider.max = String(high);
    slider.step = "1000";
    slider.value = String(sameDate && previous >= start && previous <= high ? previous : firstEventTime);
    slider.dataset.date = date;
    renderReplay();
  }

  function renderReplay() {
    const time = Number(slider.value);
    const label = (time % 60_000 ? exactClock : clock).format(time);
    manualTime.value = label.toUpperCase();
    manualTime.removeAttribute("aria-invalid");
    manualTimeError.textContent = "";
    timeOutput.textContent = label + " IST";
    slider.setAttribute("aria-valuetext", timeOutput.textContent);
    const present = [];
    const uncertain = [];
    for (const row of replayRows) {
      if (knownSessions(row).some((session) => session.start <= time && time < session.end)) present.push(row);
      else if (row.sessions?.some((session) => !session.checkOutAt && Date.parse(session.checkInAt) <= time)) uncertain.push(row);
    }
    atTime.replaceChildren(text("h4", "In Meet at " + label));
    const list = document.createElement("ul");
    for (const row of present) list.append(text("li", name(row)));
    if (present.length) atTime.append(list);
    else atTime.append(text("p", "No confirmed participants.", "wfh-help"));
    if (uncertain.length) atTime.append(text("p", "Leave not reported: " + uncertain.map(name).join(", ") + ".", "wfh-help"));
    events.replaceChildren(...replayEvents.filter((event) => event.time <= time).map((event) =>
      text("li", clock.format(event.time) + " · " + name(event.row) + " " + event.label)));
    if (!events.childElementCount) events.append(text("li", "No events yet at this time."));
  }

  for (const [key, button] of tabs) {
    button.addEventListener("click", () => selectTab(key));
    button.addEventListener("keydown", (event) => {
      if (!["ArrowLeft", "ArrowRight", "Home", "End"].includes(event.key)) return;
      event.preventDefault();
      const visible = tabs.filter(([, tab]) => !tab.hidden);
      const index = visible.findIndex(([name]) => name === activeTab);
      const target = event.key === "Home" ? 0 : event.key === "End" ? visible.length - 1 :
        (index + visible.length + (event.key === "ArrowLeft" ? -1 : 1)) % visible.length;
      selectTab(visible[target][0], true);
    });
  }
  liveDate.addEventListener("change", () => {
    selectedEmployee = null;
    selectedSession = null;
    renderLive();
  });
  function updateReplayDateLimit() {
    const yesterday = new Date(dayStart(currentDate()) - 1 + 19800000);
    replayDate.max = yesterday.toISOString().slice(0, 10);
  }

  updateReplayDateLimit();
  replayDate.addEventListener("focus", updateReplayDateLimit);
  replayDate.addEventListener("change", () => {
    if (!replayDate.value) {
      prepareReplay();
      return;
    }
    if (!replayDate.checkValidity()) {
      replayBody.hidden = true;
      replayEmpty.hidden = false;
      replayEmpty.textContent = "Choose a date before today.";
      return;
    }
    loadReplayDate(replayDate.value);
  });
  slider.addEventListener("input", renderReplay);
  function applyManualTime() {
    if (!slider.dataset.date) return;
    const match = /^(0?[1-9]|1[0-2]):([0-5][0-9])(?::([0-5][0-9]))?\s*([ap]m)$/i.exec(manualTime.value.trim());
    if (!match) {
      manualTime.setAttribute("aria-invalid", "true");
      manualTimeError.textContent = "Enter a time with AM or PM, such as 3:36 PM.";
      return;
    }
    const [, hour, minute, second = "0", period] = match;
    const hours = Number(hour) % 12 + (period.toUpperCase() === "PM" ? 12 : 0);
    const seconds = hours * 3600 + Number(minute) * 60 + Number(second);
    slider.value = String(dayStart(slider.dataset.date) + seconds * 1000);
    renderReplay();
  }

  manualTime.addEventListener("change", applyManualTime);
  manualTime.addEventListener("keydown", (event) => {
    if (event.key !== "Enter") return;
    event.preventDefault();
    applyManualTime();
  });
  all.addEventListener("click", () => {
    selectedEmployee = null;
    selectedSession = null;
    renderLive();
  });

  return {
    update(rows, currentDate, timestamp, includesToday) {
      results = rows;
      today = currentDate;
      capturedAt = timestamp;
      const dates = [...new Set(rows.map((row) => row.attendanceDate))].sort();
      const liveDates = includesToday && !dates.includes(today) ? [...dates, today].sort() : dates;
      fillDates(liveDate, liveDates, today);
      if (!replayDate.value) replayDate.value = dates.filter((date) => date < today).at(-1) ?? "";
      if (activeTab === "live") renderLive();
      else if (activeTab === "replay") prepareReplay();
    },
    clear() {
      results = [];
      selectedEmployee = selectedSession = null;
      liveDate.replaceChildren();
      liveDate.disabled = true;
      replayEmpty.textContent = replayDate.value ? "Waiting for the Meet preview for this date."
        : "Choose a past date to load its Meet replay.";
      delete slider.dataset.date;
      replayBody.hidden = true;
      replayEmpty.hidden = false;
      atTime.replaceChildren();
      events.replaceChildren();
      renderLive();
    },
  };
}

