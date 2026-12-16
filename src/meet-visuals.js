import { dailyMeetSeconds } from "./meet-duration.js";

const dayMs = 86_400_000;
const clock = new Intl.DateTimeFormat("en-IN", { hour: "numeric", minute: "2-digit", hour12: true, timeZone: "Asia/Kolkata" });
const dayStart = (date) => Date.parse(date + "T00:00:00+05:30");

const shortDate = new Intl.DateTimeFormat("en-IN", {
  day: "numeric", month: "short", timeZone: "Asia/Kolkata",
});

function formatDuration(seconds) {
  return Math.floor(seconds / 3600) + "h " + Math.floor(seconds % 3600 / 60) + "m " + seconds % 60 + "s";
}

function name(row) {
  return row.personId ? row.employeeName + " (" + row.personId + ")" : (row.meetDisplayName || "Unmapped participant");
}

export function initializeMeetVisuals(loadReplayDate, currentDate, loadArchive) {
  const id = (name) => document.getElementById(name);
  const replayTab = id("meet-visual-replay-tab");
  const replay = id("meet-visual-replay");
  const replayDate = id("meet-replay-date");
  const replayBody = id("meet-replay-body");
  const replayEmpty = id("meet-replay-empty");
  const employeeTemplate = id("meet-replay-employee-template");
  const archiveMonth = id("meet-archive-month");
  const archiveStatus = id("meet-archive-status");
  const archiveTable = id("meet-archive-table");
  const archiveRows = id("meet-archive-rows");
  let archiveVersion = 0;
  let replayVersion = 0;
  let archivedReplay = null;
  let results = [];
  let activeTab = "records";

  const tabs = [
    ["records", id("meet-visual-records-tab"), id("meet-visual-records")],
    ["archive", id("meet-visual-archive-tab"), id("meet-visual-archive")],
    ["replay", replayTab, replay],
  ];

  function selectTab(tab, focus = false) {
    activeTab = tab;
    for (const [key, button, panel] of tabs) {
      const selected = key === tab;
      button.setAttribute("aria-selected", String(selected));
      button.tabIndex = selected ? 0 : -1;
      panel.hidden = !selected;
      if (selected && focus) button.focus();
    }
    if (tab === "replay") prepareReplay();
    if (tab === "archive") void renderArchive();
  }

  async function renderArchive() {
    if (!archiveMonth.value) archiveMonth.value = currentDate().slice(0, 7);
    const version = ++archiveVersion;
    archiveTable.hidden = true;
    archiveRows.replaceChildren();
    archiveStatus.textContent = "Loading saved Meet records…";
    try {
      const archive = await loadArchive(archiveMonth.value);
      if (version !== archiveVersion) return;
      for (const entry of archive.rows.toSorted((a, b) =>
        b.attendanceDate.localeCompare(a.attendanceDate) || name(a).localeCompare(name(b)))) {
        const row = archiveRows.insertRow();
        const total = dailyMeetSeconds(entry.sessions, entry.attendanceDate);
        row.insertCell().textContent = shortDate.format(dayStart(entry.attendanceDate));
        row.insertCell().textContent = name(entry);
        row.insertCell().textContent = String(entry.sessions.length);
        row.insertCell().textContent = total === null ? "—" : formatDuration(total);
      }
      archiveTable.hidden = archive.rows.length === 0;
      archiveStatus.textContent = (archive.rows.length
        ? archive.rows.length + " saved employee-day records. " : "No saved Meet records for this month. ") + archive.message;
    } catch (error) {
      if (version === archiveVersion) archiveStatus.textContent = error.message;
    }
  }

  archiveMonth.addEventListener("change", renderArchive);

  function prepareReplay() {
    const date = replayDate.value;
    const start = dayStart(date);
    const end = start + dayMs;
    const employees = new Map();
    const source = archivedReplay?.date === date ? archivedReplay.rows : results;
    for (const entry of source) {
      if (entry.attendanceDate !== date) continue;
      const key = entry.personId ? "employee:" + entry.personId : entry.googleUser || entry;
      const sessions = (entry.sessions ?? []).filter((session) => {
        const joined = Date.parse(session.checkInAt);
        return joined >= start && joined < end;
      });
      if (!sessions.length) continue;
      if (!employees.has(key)) employees.set(key, { label: name(entry), sessions: [] });
      employees.get(key).sessions.push(...sessions);
    }

    replayBody.replaceChildren();
    replayBody.hidden = employees.size === 0;
    replayEmpty.hidden = !replayBody.hidden;
    if (!employees.size) {
      replayEmpty.textContent = date ? "No Meet sessions found for this date."
        : "Choose a past date to load its Meet sessions.";
      return;
    }
    for (const employee of [...employees.values()].sort((a, b) => a.label.localeCompare(b.label))) {
      const details = employeeTemplate.content.firstElementChild.cloneNode(true);
      details.querySelector("[data-employee-name]").textContent = employee.label;
      details.querySelector("table").setAttribute("aria-label", "Meet sessions for " + employee.label);
      const body = details.querySelector("tbody");
      const total = dailyMeetSeconds(employee.sessions, date);
      details.querySelector("[data-meet-total]").textContent = total === null ? "Total pending" : formatDuration(total);
      replayBody.append(details);

      const sessions = employee.sessions.toSorted((a, b) => Date.parse(a.checkInAt) - Date.parse(b.checkInAt));
      for (const [index, session] of sessions.entries()) {
        const joined = Date.parse(session.checkInAt);
        const left = Date.parse(session.checkOutAt);
        const hasLeave = Number.isFinite(left) && left >= joined;
        const row = body.insertRow();
        row.insertCell().textContent = "Session " + (index + 1);
        row.insertCell().textContent = clock.format(joined);
        row.insertCell().textContent = !hasLeave ? "Leave not reported" :
          clock.format(left) + (left >= end ? " (" + shortDate.format(left) + ")" : "");
        row.insertCell().textContent = hasLeave ? formatDuration(Math.floor((Math.min(left, end) - joined) / 1000)) : "—";
      }
    }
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
  function updateReplayDateLimit() {
    const yesterday = new Date(dayStart(currentDate()) - 1 + 19800000);
    replayDate.max = yesterday.toISOString().slice(0, 10);
  }

  updateReplayDateLimit();
  replayDate.addEventListener("focus", updateReplayDateLimit);
  replayDate.addEventListener("change", async () => {
    const version = ++replayVersion;
    archivedReplay = null;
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
    const date = replayDate.value;
    if (dayStart(currentDate()) - dayStart(date) < 29 * dayMs) {
      loadReplayDate(date);
      return;
    }
    replayBody.hidden = true;
    replayEmpty.hidden = false;
    replayEmpty.textContent = "Loading saved Meet sessions…";
    try {
      const archive = await loadArchive(date.slice(0, 7));
      if (version !== replayVersion) return;
      archivedReplay = { date, rows: archive.rows };
      prepareReplay();
    } catch (error) {
      if (version === replayVersion) replayEmpty.textContent = error.message;
    }
  });
  return {
    update(rows, today) {
      results = rows;
      if (!replayDate.value) {
        replayDate.value = rows.map((row) => row.attendanceDate).filter((date) => date < today).sort().at(-1) ?? "";
      }
      if (activeTab === "replay") prepareReplay();
    },
    clear() {
      results = [];
      archiveVersion += 1;
      replayVersion += 1;
      archivedReplay = null;
      archiveRows.replaceChildren();
      archiveTable.hidden = true;
      archiveStatus.textContent = "";
      replayEmpty.textContent = replayDate.value ? "Waiting for the Meet preview for this date."
        : "Choose a past date to load its Meet replay.";
      replayBody.hidden = true;
      replayEmpty.hidden = false;
      replayBody.replaceChildren();
    },
  };
}

