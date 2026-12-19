import { initializeMeetVisuals } from "./meet-visuals.js";
import { dailyMeetSeconds, meetSessionInterval } from "./meet-duration.js";

const byId = (id) => document.getElementById(id);
let csrfToken = "";
let state = null;
let initialized = false;
let meetConnected = false;
let startMeetRefresh = () => {};
let clearMeetReview = () => {};

function message(element, text, isError = false) {
  element.textContent = text;
  element.hidden = !text;
  element.classList.toggle("message-error", isError);
  element.classList.toggle("message-success", Boolean(text) && !isError);
}

async function requestJson(url, options = {}) {
  const response = await fetch(url, { credentials: "same-origin", ...options });
  if (response.headers.get("X-Daymark-Private-Change") === "1" &&
      options.method && options.method !== "GET" && !url.endsWith("/meet-preview")) {
    window.dispatchEvent(new Event("daymark-private-change"));
  }
  let payload;
  try {
    payload = await response.json();
  } catch {
    throw Object.assign(new Error("The WFH service returned an unreadable response."), { status: response.status });
  }
  if (!response.ok) {
    const fallback = "The WFH request could not be completed.";
    const detail = /reserved for the owner|only the owner/i.test(payload.error) ? fallback : payload.error;
    throw Object.assign(new Error(detail || fallback), { status: response.status });
  }
  return payload;
}

async function loadSavedMeetArchive(month) {
  try {
    return await requestJson("/api/hr/wfh/meet-archive?month=" + encodeURIComponent(month));
  } catch (error) {
    if (error.status !== 403 && error.status !== 404) throw error;
  }

  const { attendance, mappings } = await requestJson("/api/hr/wfh");
  const names = new Map(mappings.map((mapping) => [mapping.personId, mapping.employeeName]));
  const rows = attendance
    .filter((record) => record.source === "GOOGLE_MEET" && record.attendanceDate.startsWith(month + "-"))
    .map((record) => ({
      personId: record.personId,
      employeeName: names.get(record.personId) ?? record.meetParticipantName ?? "Employee",
      attendanceDate: record.attendanceDate,
      sessions: record.meetSessions?.length ? record.meetSessions :
        [{ checkInAt: record.checkInAt, checkOutAt: record.checkOutAt }],
    }));
  return { rows, message: "" };
}

function postOptions(payload) {
  return {
    method: "POST",
    headers: { "Content-Type": "application/json", "X-CSRF-Token": csrfToken },
    body: JSON.stringify(payload),
  };
}

function putOptions(payload) {
  return {
    method: "PUT",
    headers: { "Content-Type": "application/json", "X-CSRF-Token": csrfToken },
    body: JSON.stringify(payload),
  };
}

function todayInIndia() {
  return new Intl.DateTimeFormat("en-CA", {
    timeZone: "Asia/Kolkata",
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
  }).format(new Date());
}

function formatTime(value) {
  if (!value) return "Pending";
  const date = new Date(value);
  return Number.isNaN(date.getTime())
    ? "Unknown"
    : date.toLocaleString("en-IN", { timeZone: "Asia/Kolkata", dateStyle: "medium", timeStyle: "short", hour12: true });
}

function formatMeetDate(value) {
  const [year, month, day] = value.split("-");
  return day + "/" + month + "/" + year.slice(-2);
}

const meetClock = new Intl.DateTimeFormat("en-US", {
  timeZone: "Asia/Kolkata",
  hour: "numeric",
  minute: "2-digit",
  hour12: true,
});

function formatMeetClock(value) {
  if (!value) return "Pending";
  const date = new Date(value);
  return Number.isNaN(date.getTime()) ? "Unknown" : meetClock.format(date);
}

function durationLabel(seconds) {
  const hours = Math.floor(seconds / 3600);
  const minutes = Math.floor((seconds % 3600) / 60);
  const remaining = seconds % 60;
  return `${hours}h ${minutes}m ${remaining}s`;
}

function makeMeetSessionsCell(entry, expandedSessions, liveThrough) {
  const cell = document.createElement("td");
  if (!entry.sessions?.length) {
    cell.textContent = String(entry.sessionCount);
    return cell;
  }

  const details = document.createElement("details");
  details.className = "wfh-meet-sessions";
  details.dataset.sessionKey = JSON.stringify([entry.personId, entry.attendanceDate]);
  details.open = expandedSessions.has(details.dataset.sessionKey);
  const summary = document.createElement("summary");
  summary.textContent = entry.sessionCount + (entry.sessionCount === 1 ? " session" : " sessions");
  const list = document.createElement("ol");
  for (const session of entry.sessions) {
    const item = document.createElement("li");
    const joined = document.createElement("div");
    joined.textContent = "Joined " + formatTime(session.checkInAt);
    const left = document.createElement("div");
    left.textContent = session.checkOutAt ? "Left " + formatTime(session.checkOutAt) : "Leave time pending";
    const duration = document.createElement("div");
    const interval = meetSessionInterval(session, liveThrough);
    duration.textContent = interval
      ? "Duration: " + durationLabel(Math.floor((interval.end - interval.start) / 1000)) + (session.checkOutAt ? "" : " so far")
      : "Duration pending";
    item.append(joined, left, duration);
    list.append(item);
  }
  details.append(summary, list);
  cell.append(details);
  return cell;
}

function makeCell(value) {
  const cell = document.createElement("td");
  cell.textContent = value == null || value === "" ? "—" : String(value);
  return cell;
}

function compareEmployeeIds(a, b) {
  return a.personId.localeCompare(b.personId, undefined, { numeric: true }) ||
    a.personId.localeCompare(b.personId);
}

function confirmRosterRemoval(mapping) {
  const dialog = byId("hr-roster-delete-dialog");
  byId("hr-roster-delete-description").textContent =
    "Remove " + mapping.employeeName + " (" + mapping.personId + ") from the active roster and future imports? Saved attendance and reports will be kept.";
  dialog.returnValue = "cancel";
  dialog.showModal();
  return new Promise((resolve) => {
    dialog.addEventListener("close", () => resolve(dialog.returnValue === "delete"), { once: true });
  });
}

const defaultRosterView = "table";
let rosterView = defaultRosterView;

function renderRosterView() {
  const hasEmployees = Boolean(state?.mappings.length) && Boolean(csrfToken);
  const showCards = rosterView === "cards";
  const showChart = rosterView === "chart";
  const showSetup = rosterView === "setup" && Boolean(state?.canManageEmployeeSetup);
  byId("hr-employee-setup-view").hidden = !state?.canManageEmployeeSetup;
  byId("hr-employee-setup-view").setAttribute("aria-pressed", String(showSetup));
  byId("hr-employee-setup").hidden = !hasEmployees || !showSetup;
  byId("hr-attendance-view-controls").hidden = !hasEmployees;
  byId("hr-attendance-chart").hidden = !hasEmployees || !showChart;
  byId("hr-attendance-cards").hidden = !hasEmployees || !showCards;
  byId("hr-overview-roster-table").hidden = !hasEmployees || rosterView !== "table";
  byId("hr-attendance-month-label").hidden = !showChart && !showCards;
  byId("hr-attendance-chart-view").setAttribute("aria-pressed", String(showChart));
  byId("hr-attendance-card-view").setAttribute("aria-pressed", String(showCards));
  byId("hr-attendance-table-view").setAttribute("aria-pressed", String(rosterView === "table"));
  if (!hasEmployees || rosterView === "table") return;
  if (showSetup) {
    renderEmployeeSetup();
    return;
  }
  if (!showChart && !showCards) return;
  const picker = byId("hr-attendance-month");
  if (!/^\d{4}-(?:0[1-9]|1[0-2])$/.test(picker.value)) picker.value = todayInIndia().slice(0, 7);
  const month = picker.value;
  const savedDays = savedAttendanceDays(month);
  if (showChart) renderAttendanceChart(savedDays);
  else renderAttendanceCards(month, savedDays);
}

function renderEmployeeSetup() {
  const filter = byId("hr-employee-setup-filter").value;
  const status = byId("hr-employee-setup-status");
  const rows = byId("hr-employee-setup-rows");
  rows.replaceChildren();
  const camera = new Map((state.cameraSetup ?? []).map((entry) => [entry.personId, entry]));
  const clock = new Intl.DateTimeFormat("en-IN", {
    timeZone: "Asia/Kolkata", day: "numeric", month: "short", year: "numeric",
    hour: "numeric", minute: "2-digit", second: "2-digit",
  });
  const active = state.mappings.filter((entry) => entry.mappingStatus === "ACTIVE");
  for (const employee of active) {
    const enrollment = camera.get(employee.personId);
    const waiting = Boolean(employee.workEmailPending || !employee.registeredEmail);
    const needsSetup = waiting || !employee.externalIdentityRef || (state.cameraSetup !== null && !enrollment?.enrolled);
    if ((filter === "waiting-email" && !waiting) || (filter === "needs-setup" && !needsSetup)) continue;
    const row = document.createElement("tr");
    const toggle = document.createElement("input");
    toggle.type = "checkbox";
    toggle.checked = Boolean(employee.workEmailPending);
    toggle.setAttribute("aria-label", employee.employeeName + " is waiting for a work email");
    toggle.addEventListener("change", async () => {
      toggle.disabled = true;
      try {
        const updated = await requestJson("/api/hr/employee-mappings/" + encodeURIComponent(employee.personId),
          putOptions({ workEmailPending: toggle.checked }));
        employee.workEmailPending = updated.workEmailPending;
        renderEmployeeSetup();
      } catch (error) {
        toggle.checked = Boolean(employee.workEmailPending);
        status.textContent = error.message;
      } finally {
        toggle.disabled = false;
      }
    });
    const waitingCell = document.createElement("td");
    waitingCell.append(toggle);
    row.append(
      makeCell(employee.employeeName + " (" + employee.personId + ")"),
      makeCell(waiting ? "Waiting for work email" : employee.registeredEmail),
      makeCell(employee.externalIdentityRef ? "Linked" : "Unlinked"),
      makeCell(state.cameraSetup === null ? "Status unavailable" :
        enrollment?.enrolled ? "Paired" : enrollment ? "Code pending" : "Not paired"),
      makeCell(enrollment?.lastUpdateAt ? clock.format(new Date(enrollment.lastUpdateAt)) : "—"),
      waitingCell,
    );
    rows.append(row);
  }
  status.textContent = rows.children.length
    ? "Showing " + rows.children.length + " of " + active.length + " active employees"
    : "No employees match this filter.";
}

function savedAttendanceDays(month) {
  const savedDays = new Map();
  for (const record of state.attendance ?? []) {
    if (record.status !== "WFH" || !record.attendanceDate.startsWith(month + "-")) continue;
    if (!savedDays.has(record.personId)) savedDays.set(record.personId, new Set());
    savedDays.get(record.personId).add(Number(record.attendanceDate.slice(-2)));
  }
  return savedDays;
}

function renderAttendanceChart(savedDays) {
  const employees = state.mappings.map((employee) => ({
    ...employee, days: savedDays.get(employee.personId)?.size ?? 0,
  })).sort((a, b) => b.days - a.days || compareEmployeeIds(a, b));
  const maximum = Math.max(5, Math.ceil(employees[0].days / 5) * 5);
  const axis = document.createElement("div");
  axis.className = "attendance-chart-scale";
  for (let count = 0; count <= maximum; count += maximum / 5) {
    const tick = document.createElement("span");
    tick.textContent = String(count);
    axis.append(tick);
  }
  byId("hr-attendance-chart-axis").replaceChildren(axis);
  const rows = employees.map((employee) => {
    const row = document.createElement("li");
    const button = document.createElement("button");
    button.type = "button";
    button.className = "attendance-chart-row";
    button.setAttribute("aria-label", employee.employeeName + " (" + employee.personId +
      "), " + employee.days + " saved WFH days. View calendar.");
    const name = document.createElement("span");
    name.className = "attendance-chart-name";
    name.textContent = employee.employeeName + " (" + employee.personId + ")";
    const track = document.createElement("span");
    track.className = "attendance-chart-track";
    track.setAttribute("aria-hidden", "true");
    const bar = document.createElement("span");
    bar.style.width = (employee.days / maximum * 100) + "%";
    track.append(bar);
    const value = document.createElement("strong");
    value.textContent = String(employee.days);
    value.setAttribute("aria-hidden", "true");
    button.append(name, track, value);
    button.addEventListener("click", () => {
      rosterView = "cards";
      renderRosterView();
      [...byId("hr-attendance-card-grid").children]
        .find((card) => card.dataset.personId === employee.personId)?.focus();
    });
    row.append(button);
    return row;
  });
  byId("hr-attendance-chart-rows").replaceChildren(...rows);
}

function renderAttendanceCards(month, savedDays) {
  const first = new Date(month + "-01T00:00:00Z");
  const last = new Date(first);
  last.setUTCMonth(last.getUTCMonth() + 1, 0);
  const offset = (first.getUTCDay() + 6) % 7;
  const dayName = new Intl.DateTimeFormat("en-IN", { dateStyle: "long", timeZone: "UTC" });
  const fragment = document.createDocumentFragment();
  for (const employee of state.mappings.toSorted(compareEmployeeIds)) {
    const days = savedDays.get(employee.personId) ?? new Set();
    const card = document.createElement("article");
    card.className = "attendance-card";
    card.dataset.personId = employee.personId;
    card.tabIndex = -1;
    const heading = document.createElement("h3");
    heading.textContent = employee.employeeName + " (" + employee.personId + ")";
    const total = document.createElement("p");
    total.className = "attendance-card-total";
    total.textContent = days.size + (days.size === 1 ? " saved WFH day" : " saved WFH days");
    const weekdays = document.createElement("div");
    weekdays.className = "attendance-card-calendar";
    weekdays.setAttribute("aria-hidden", "true");
    for (const label of ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]) {
      const weekday = document.createElement("span");
      weekday.textContent = label;
      weekdays.append(weekday);
    }
    const calendar = document.createElement("ol");
    calendar.className = "attendance-card-calendar";
    calendar.setAttribute("aria-label", "WFH records by date");
    for (let day = 1; day <= last.getUTCDate(); day += 1) {
      const item = document.createElement("li");
      if (day === 1) item.style.gridColumnStart = String(offset + 1);
      const date = new Date(first);
      date.setUTCDate(day);
      item.title = dayName.format(date) + (days.has(day) ? " · Saved WFH" : " · No saved WFH");
      item.classList.toggle("has-wfh", days.has(day));
      const dayNumber = document.createElement("span");
      dayNumber.textContent = String(day);
      dayNumber.setAttribute("aria-hidden", "true");
      const accessibleDate = document.createElement("span");
      accessibleDate.className = "visually-hidden";
      accessibleDate.textContent = item.title;
      item.append(dayNumber, accessibleDate);
      calendar.append(item);
    }
    card.append(heading, total, weekdays, calendar);
    fragment.append(card);
  }
  byId("hr-attendance-card-grid").replaceChildren(fragment);
}

function renderMappings() {
  const count = state.mappings.length;
  const cameraByEmployee = new Map((state.cameraTeam ?? []).map((record) => [record.personId, record]));
  const enrolled = state.mappings.filter((mapping) => cameraByEmployee.get(mapping.personId)?.enrolled).length;
  byId("hr-overview-camera-count").textContent = enrolled + " camera enrolled";
  byId("hr-overview-roster-count").textContent = count + (count === 1 ? " employee" : " employees");
  const rows = byId("hr-overview-roster-rows");
  rows.replaceChildren();
  renderRosterView();
  byId("hr-overview-roster-empty").hidden = state.mappings.length > 0;
  for (const [index, mapping] of state.mappings.toSorted(compareEmployeeIds).entries()) {
    const row = document.createElement("tr");
    const action = document.createElement("td");
    const remove = document.createElement("button");
    remove.className = "secondary-button";
    remove.type = "button";
    remove.classList.add("hr-roster-icon-button", "hr-roster-icon-delete");
    remove.title = "Delete employee";
    const deleteIcon = document.createElement("span");
    deleteIcon.className = "hr-roster-action-glyph";
    deleteIcon.setAttribute("aria-hidden", "true");
    remove.append(deleteIcon);
    remove.setAttribute("aria-label", "Delete " + mapping.employeeName + " from the roster");
    remove.addEventListener("click", async () => {
      if (!(await confirmRosterRemoval(mapping))) return;
      const status = byId("hr-roster-add-status");
      remove.disabled = true;
      message(status, "");
      try {
        await requestJson("/api/hr/employee-mappings/" + encodeURIComponent(mapping.personId), {
          method: "DELETE", headers: { "X-CSRF-Token": csrfToken },
        });
        await refreshWfhRoster();
        message(status, mapping.employeeName + " removed from the roster.");
      } catch (error) {
        message(status, error.message, true);
      } finally {
        remove.disabled = false;
      }
    });
    const editEmployee = document.createElement("button");
    editEmployee.type = "button";
    editEmployee.className = "secondary-button";
    editEmployee.classList.add("hr-roster-icon-button", "hr-roster-icon-edit");
    editEmployee.title = "Edit employee";
    const editIcon = document.createElement("span");
    editIcon.className = "hr-roster-action-glyph";
    editIcon.setAttribute("aria-hidden", "true");
    editEmployee.append(editIcon);
    editEmployee.setAttribute("aria-label", "Edit " + mapping.employeeName);
    editEmployee.addEventListener("click", () => {
      const form = byId("hr-roster-add-form");
      form.dataset.editingId = mapping.personId;
      form.elements.personId.value = mapping.personId;
      form.elements.personId.readOnly = true;
      form.elements.employeeName.value = mapping.employeeName;
      form.elements.cameraReceiverLogin.value = mapping.cameraReceiverLogin ?? "";
      form.elements.joiningDate.value = mapping.joiningDate ?? "";
      form.elements.employeeType.value = mapping.probationEndDate ? "probation" : "permanent";
      form.elements.joiningDate.required = form.elements.employeeType.value === "probation";
      byId("hr-roster-form-title").textContent = "Edit employee";
      byId("hr-roster-form-title").hidden = false;
      byId("hr-roster-cancel-edit").hidden = false;
      byId("hr-roster-add").open = true;
      message(byId("hr-roster-add-status"), "");
      form.elements.employeeName.focus();
    });
    const actions = document.createElement("div");
    actions.className = "hr-roster-actions";
    actions.append(editEmployee);
    if (byId("hr-view").dataset.manage !== "false") actions.append(remove);
    action.append(actions);
    const camera = cameraByEmployee.get(mapping.personId);
    const cameraStatus = camera?.connected ? "Connected" : camera?.enrolled ? "Enrolled" :
      camera ? "Code pending" : "Unenrolled";
    row.append(
      makeCell(index + 1),
      makeCell(mapping.personId),
      makeCell(mapping.employeeName),
      makeCell(mapping.joiningDate ? formatMeetDate(mapping.joiningDate) : null),
      makeCell(mapping.probationEndDate ? "Probation employee" : "Permanent employee"),
      makeCell(mapping.probationEndDate ? formatMeetDate(mapping.probationEndDate) : null),
      makeCell(mapping.externalIdentityRef),
      makeCell(mapping.externalIdentityRef ? "Linked" : "Unlinked"),
      makeCell(cameraStatus),
      makeCell(mapping.registeredEmail || "—"),
      action,

    );
    rows.append(row);
  }
}

function renderSettings() {
  byId("wfh-provider").value = state.settings.configuredAttendanceProvider === "MOCK"
    ? "DAYMARK_MANUAL" : state.settings.configuredAttendanceProvider;
  byId("wfh-allowance").value = String(state.settings.dailyCameraOffAllowanceSeconds / 60);
  byId("wfh-notifications-enabled").checked = state.settings.hrCameraOffThresholdNotificationsEnabled;
  byId("wfh-retention").value = String(state.settings.dataRetentionDays);
  const employees = byId("wfh-camera-team-person");
  const selected = employees.value;
  employees.replaceChildren(new Option("Select employee", ""));
  for (const mapping of state.mappings.filter((item) => item.mappingStatus === "ACTIVE" && item.wfhTrackingEnabled)) {
    const enrollment = state.cameraTeam?.find((item) => item.personId === mapping.personId);
    const status = enrollment?.connected ? "Connected" : enrollment?.enrolled ? "Enrolled" : enrollment ? "Code pending" : "Unenrolled";
    employees.add(new Option(`${mapping.employeeName} (${mapping.personId}) — ${status}`, mapping.personId));
  }
  if ([...employees.options].some((option) => option.value === selected)) employees.value = selected;
  const connected = state.cameraTeam?.filter((item) => item.connected).length ?? 0;
  const monitoring = connected ? `${connected} connected` : state.cameraTest?.connected ? "Connected (local test)" : state.cameraTest?.active
    ? "Waiting for Chrome and Meet" : "Live camera monitoring is off.";
  byId("wfh-camera-status").textContent = monitoring;
}

function renderSavedWfhRecords() {
  const picker = byId("wfh-saved-month");
  if (!picker.value) picker.value = todayInIndia().slice(0, 7);
  const employees = new Map(state.mappings.map(({ personId, employeeName }) => [personId, employeeName]));
  const records = state.attendance
    .filter((record) => record.status === "WFH" && record.attendanceDate.startsWith(picker.value + "-"))
    .toSorted((a, b) => b.attendanceDate.localeCompare(a.attendanceDate) ||
      (employees.get(a.personId) ?? a.personId).localeCompare(employees.get(b.personId) ?? b.personId));

  byId("wfh-saved-records-rows").replaceChildren(...records.map((record) => {
    const row = document.createElement("tr");
    const employee = employees.get(record.personId);
    const fromMeet = record.source === "GOOGLE_MEET";
    const seconds = fromMeet ? dailyMeetSeconds(record.meetSessions?.length ? record.meetSessions : [record], record.attendanceDate) : null;
    row.append(
      makeCell(formatMeetDate(record.attendanceDate)),
      makeCell(employee ? employee + " (" + record.personId + ")" : record.meetParticipantName ?? record.personId),
      makeCell(formatMeetClock(record.checkInAt)),
      makeCell(formatMeetClock(record.checkOutAt)),
      makeCell(seconds === null ? "—" : durationLabel(seconds)),
      makeCell(fromMeet ? "Google Meet" : record.source === "DAYMARK_MANUAL" ? "Manual entry" : record.source),
    );
    return row;
  }));
  byId("wfh-saved-records-table").hidden = records.length === 0;
  byId("wfh-saved-records-status").textContent = records.length
    ? records.length + (records.length === 1 ? " saved WFH record" : " saved WFH records")
    : "No saved WFH records for this month.";
}

function render() {
  byId("hr-overview-employees").textContent = String(state.mappings.filter((mapping) => mapping.mappingStatus === "ACTIVE").length);
  renderMappings();
  renderSettings();
  if (!byId("wfh-saved-records").hidden) renderSavedWfhRecords();
}

export async function refreshWfhRoster() {
  byId("wfh-loading").hidden = false;
  try {
    state = await requestJson("/api/hr/wfh");
    render();
  } catch (error) {
    message(byId("wfh-error"), error.message, true);
  } finally {
    byId("wfh-loading").hidden = true;
  }
}

async function mutate(operation, successText = "", errorId = "wfh-error") {
  message(byId(errorId), "");
  message(byId("wfh-success"), "");
  try {
    await operation();
    await refreshWfhRoster();
    if (successText) message(byId("wfh-success"), successText);
  } catch (error) {
    message(byId(errorId), error instanceof Error ? error.message : "The WFH request failed.", true);
  }
}

function renderMeetConnection({ connected, staysLinked }) {
  const wasConnected = meetConnected;
  meetConnected = Boolean(connected);
  if (meetConnected && !wasConnected) startMeetRefresh();
  byId("hr-overview-meet").textContent = connected ? "Connected" : "Not connected";
  const link = byId("wfh-meet-sign-in");
  const button = byId("wfh-meet-connect");
  const status = byId("wfh-meet-connect-status");
  const actions = byId(staysLinked ? "wfh-meet-account-actions" : "wfh-meet-connect-actions");
  if (button.parentElement !== actions) actions.append(button);
  button.textContent = staysLinked ? "Change Google account" : connected ? "Reconnect Google Meet" : "Connect Google Meet";
  if (!link.hidden && !connected) return;
  link.hidden = true;
  status.textContent = staysLinked ? "Google Meet is linked on this PC. Choose a date range and preview attendance."
    : connected ? "Google Meet is connected for this session." : "";
}

function showMeetClientUpload(show) {
  const clientFile = byId("wfh-meet-client-file");
  const replace = byId("wfh-meet-replace-client");
  byId("wfh-meet-client-upload").hidden = !show;
  clientFile.disabled = !show;
  clientFile.required = show;
  if (!show) clientFile.value = "";
  replace.setAttribute("aria-expanded", String(show));
  replace.textContent = show ? "Cancel replacement" : "Replace JSON file";
}

function renderMeetSetup({ meetingCode, hasClient, connected, staysLinked }) {
  byId("wfh-meet-link").value = meetingCode ? "https://meet.google.com/" + meetingCode : "";
  const clientFile = byId("wfh-meet-client-file");
  clientFile.value = "";
  byId("wfh-meet-replace-client").hidden = !hasClient;
  showMeetClientUpload(!hasClient);
  byId("wfh-meet-connect").disabled = !hasClient;
  byId("wfh-meet-saved-code").textContent = hasClient
    ? "Saved meeting: " + meetingCode + " · Desktop client saved"
    : "Save the meeting link and Desktop client file once to connect.";
  renderMeetConnection({ connected, staysLinked });
}

function showDashboardSection(focus = false) {
  if (byId("hr-view").hidden) return;
  const canManage = byId("hr-view").dataset.manage !== "false";
  const links = [...byId("hr-dashboard").querySelectorAll("nav a")];
  byId("hr-setup-nav").hidden = !canManage;
  const current = links.find((link) => !link.closest("[hidden]") && link.hash === window.location.hash) ?? links[0];
  const target = byId(current.hash.slice(1));
  const wfhWorkspace = byId("wfh-workspace");
  wfhWorkspace.hidden = !wfhWorkspace.contains(target);
  for (const link of links) {
    const section = byId(link.hash.slice(1));
    section.hidden = section !== target;
    if (section === target) link.setAttribute("aria-current", "location");
    else link.removeAttribute("aria-current");
  }
  if (target instanceof HTMLDetailsElement && target.id !== "wfh-advanced-settings") target.open = true;
  if (focus) {
    const focusTarget = target instanceof HTMLDetailsElement ? target.querySelector("summary") : target;
    focusTarget.focus({ preventScroll: true });
    window.scrollTo(0, 0);
    if (target.id === "wfh-saved-records") void refreshWfhRoster();
  }
}

function initializeHandlers() {
  byId("wfh-saved-month").addEventListener("change", () => {
    if (state && csrfToken) renderSavedWfhRecords();
  });
  byId("wfh-saved-refresh").addEventListener("click", refreshWfhRoster);
  byId("hr-attendance-chart-view").addEventListener("click", () => {
    rosterView = "chart";
    renderRosterView();
  });
  byId("hr-attendance-card-view").addEventListener("click", () => {
    rosterView = "cards";
    renderRosterView();
  });
  byId("hr-attendance-table-view").addEventListener("click", () => {
    rosterView = "table";
    renderRosterView();
  });
  byId("hr-attendance-month").addEventListener("change", renderRosterView);
  byId("hr-employee-setup-view").addEventListener("click", () => {
    rosterView = "setup";
    renderRosterView();
    void refreshWfhRoster();
  });
  byId("hr-employee-setup-filter").addEventListener("change", renderRosterView);
  const addEmployee = byId("hr-roster-add-form");
  const addStatus = byId("hr-roster-add-status");
  const resetEmployeeForm = () => {
    addEmployee.reset();
    delete addEmployee.dataset.editingId;
    addEmployee.elements.personId.readOnly = false;
    addEmployee.elements.joiningDate.required = true;
    byId("hr-roster-form-title").textContent = "Add employee";
    byId("hr-roster-form-title").hidden = byId("hr-view").dataset.manage === "false";
    byId("hr-roster-cancel-edit").hidden = true;
    byId("hr-roster-add").open = false;
  };
  byId("hr-roster-cancel-edit").addEventListener("click", resetEmployeeForm);
  addEmployee.elements.employeeType.addEventListener("change", () => {
    addEmployee.elements.joiningDate.required = !addEmployee.dataset.editingId || addEmployee.elements.employeeType.value === "probation";
  });
  addEmployee.addEventListener("submit", async (event) => {
    event.preventDefault();
    const button = addEmployee.querySelector('button[type="submit"]');
    const fields = Object.fromEntries(new FormData(addEmployee));
    const id = addEmployee.dataset.editingId;
    const email = fields.cameraReceiverLogin.trim().toLowerCase();
    const currentLogin = state?.mappings.find((row) => row.personId === id)?.cameraReceiverLogin ?? "";
    const loginChanged = byId("hr-view").dataset.manage !== "false" && email !== currentLogin;
    if (loginChanged && !window.confirm(email
      ? "Save this Tailscale login for camera receiver access?"
      : "Remove this employee’s camera receiver access?")) return;
    button.disabled = true;
    message(addStatus, "");
    let employee;
    try {
      const profile = { employeeName: fields.employeeName.trim(), joiningDate: fields.joiningDate, employeeType: fields.employeeType };
      employee = id
        ? await requestJson("/api/hr/employee-mappings/" + encodeURIComponent(id), putOptions(profile))
        : await requestJson("/api/hr/employee-mappings", postOptions({ ...profile, personId: fields.personId.trim(), wfhTrackingEnabled: true }));
      if (loginChanged) {
        await requestJson("/api/hr/wfh/camera-receiver-login", putOptions({ personId: employee.personId, email }));
      }
      resetEmployeeForm();
      await refreshWfhRoster();
      message(addStatus, employee.employeeName + (id ? " updated." : " added to the roster.") +
        (loginChanged ? (email ? " Tailscale login saved." : " Tailscale login removed.") : ""));
    } catch (error) {
      if (employee) {
        addEmployee.dataset.editingId = employee.personId;
        addEmployee.elements.personId.value = employee.personId;
        addEmployee.elements.personId.readOnly = true;
        byId("hr-roster-form-title").textContent = "Edit employee";
        byId("hr-roster-cancel-edit").hidden = false;
        await refreshWfhRoster();
      }
      message(addStatus, employee ? "Employee details saved. Tailscale login could not be saved. " + error.message : error.message, true);
    } finally {
      button.disabled = false;
    }
  });
  window.addEventListener("hashchange", () => showDashboardSection(true));
  byId("hr-dashboard").addEventListener("click", (event) => {
    const link = event.target.closest("a[href^='#']");
    if (link && link.hash === window.location.hash) {
      event.preventDefault();
      showDashboardSection(true);
    }
  });
  byId("wfh-meet-replace-client").addEventListener("click", () => {
    const show = byId("wfh-meet-client-upload").hidden;
    showMeetClientUpload(show);
    if (show) byId("wfh-meet-client-file").focus();
  });
  byId("wfh-meet-setup-form").addEventListener("submit", async (event) => {
    event.preventDefault();
    const submit = event.currentTarget.querySelector("button");
    const status = byId("wfh-meet-setup-status");
    const file = byId("wfh-meet-client-file").files[0];
    submit.disabled = true;
    status.textContent = "";
    try {
      const body = { meeting: byId("wfh-meet-link").value };
      if (file) {
        let installed;
        try {
          if (file.size <= 16_384) installed = JSON.parse(await file.text()).installed;
        } catch {
          // An invalid JSON file and a web OAuth client use the same prompt.
        }
        if (!installed?.client_id || !installed.client_secret) {
          throw new Error("Select the JSON downloaded from your Google Desktop OAuth client.");
        }
        body.clientId = installed.client_id;
        body.clientSecret = installed.client_secret;
      }
      const setup = await requestJson("/api/hr/wfh/meet-setup", putOptions(body));
      renderMeetSetup(setup);
      await refreshMeetConnection();
      resetMeetReview();
      const link = byId("wfh-meet-sign-in");
      link.hidden = true;
      link.removeAttribute("href");
    } catch (error) {
      status.textContent = error instanceof Error ? error.message : "The Meet setup could not be saved.";
    } finally {
      submit.disabled = false;
    }
  });
  byId("wfh-meet-connect").addEventListener("click", async (event) => {
    const submit = event.currentTarget;
    const status = byId("wfh-meet-connect-status");
    const link = byId("wfh-meet-sign-in");
    link.hidden = true;
    link.removeAttribute("href");
    status.textContent = "";
    submit.disabled = true;
    try {
      const { authorizationUrl } = await requestJson("/api/hr/wfh/meet-connect", postOptions({}));
      link.href = authorizationUrl;
      link.hidden = false;
      link.focus();
      status.textContent = "Continue to Google, then return here to preview attendance.";
    } catch (error) {
      status.textContent = error instanceof Error ? error.message : "Google sign-in could not start.";
    } finally {
      submit.disabled = false;
    }
  });
  window.addEventListener("focus", () => {
    if (csrfToken) void refreshMeetConnection();
  });
  const meetFrom = byId("wfh-meet-from");
  const meetTo = byId("wfh-meet-to");
  meetFrom.value = meetTo.value = todayInIndia();
  const meetForm = byId("wfh-meet-preview-form");
  const meetRows = byId("wfh-meet-rows");
  const meetResults = byId("wfh-meet-results");
  const employeeFilter = byId("wfh-meet-employee");
  const filterPanel = byId("wfh-meet-filter");
  const filterCount = byId("wfh-meet-filter-count");
  const approvalForm = byId("wfh-meet-approval-form");
  const saveButton = byId("wfh-meet-save");
  const saveStatus = byId("wfh-meet-save-status");
  const previewStatus = byId("wfh-meet-status");
  const meetVisuals = initializeMeetVisuals((date) => {
    if (savingMeet) return;
    meetFrom.value = meetTo.value = date;
    resetMeetReview();
    void refreshMeet(true);
  }, todayInIndia, loadSavedMeetArchive);
  let reviewVersion = 0;
  let meetPreviewId = null;
  let savingMeet = false;
  let refreshingMeet = false;
  let reloadPending = false;
  const canRefreshMeet = () => csrfToken && meetConnected && !document.hidden &&
    !byId("hr-view").hidden && !byId("wfh-meet-import").hidden;
  const eligibleRows = new Map();
  const updateSaveButton = () => {
    saveButton.disabled = savingMeet || refreshingMeet || !meetPreviewId || !eligibleRows.size;
    saveButton.textContent = eligibleRows.size
      ? "Save all eligible attendance (" + eligibleRows.size + ")" : "Save all eligible attendance";
  };
  const filterMeetRows = () => {
    const selected = employeeFilter.value;
    let visible = 0;
    for (const row of meetRows.rows) {
      row.hidden = Boolean(selected && row.dataset.employeeFilter !== selected);
      if (!row.hidden) visible += 1;
    }
    filterCount.textContent = "Showing " + visible + " of " + meetRows.rows.length + " rows";
    updateSaveButton();
  };
  employeeFilter.addEventListener("change", filterMeetRows);
  const resetMeetReview = () => {
    reviewVersion += 1;
    meetPreviewId = null;
    eligibleRows.clear();
    meetResults.hidden = true;
    filterPanel.hidden = true;
    employeeFilter.replaceChildren(new Option("All employees", ""));
    filterCount.textContent = "";
    approvalForm.hidden = true;
    meetRows.replaceChildren();
    saveStatus.textContent = "";
    previewStatus.textContent = "";
    meetVisuals.clear();
    updateSaveButton();
  };
  clearMeetReview = resetMeetReview;
  const refreshMeet = async (manual = false) => {
    if ((!manual && !canRefreshMeet()) || savingMeet) return;
    if (refreshingMeet) {
      reloadPending = true;
      return;
    }
    if (!meetFrom.value || !meetTo.value) return;
    const version = reviewVersion;
    if (meetFrom.value > meetTo.value) {
      previewStatus.textContent = "From date must be on or before To date.";
      if (manual) meetFrom.focus();
      return;
    }
    const buttons = meetForm.querySelectorAll("button");
    buttons.forEach((button) => { button.disabled = true; });
    refreshingMeet = true;
    updateSaveButton();
    if (meetResults.hidden) previewStatus.textContent = "Loading Google Meet attendance…";
    try {
      const preview = await requestJson("/api/hr/wfh/meet-preview", postOptions({
        fromDate: meetFrom.value,
        toDate: meetTo.value,
        sample: false,
      }));
      if (version !== reviewVersion) return;
      const selectedEmployee = employeeFilter.value;
      const expandedSessions = new Set([...meetRows.querySelectorAll(".wfh-meet-sessions[open]")]
        .map((details) => details.dataset.sessionKey));
      meetRows.replaceChildren();
      employeeFilter.replaceChildren(new Option("All employees", ""));
      eligibleRows.clear();
      meetPreviewId = preview.previewId;
      const employeesInPreview = new Map();
      const today = todayInIndia();
      const refreshedAt = Date.now();
      for (const entry of preview.rows) {
        const liveThrough = entry.attendanceDate === today ? refreshedAt : undefined;
        const totalSeconds = dailyMeetSeconds(entry.sessions ?? [], entry.attendanceDate, liveThrough);
        const totalLabel = totalSeconds === null ? "Pending" : durationLabel(totalSeconds);
        const hasOpenSession = entry.sessions?.some((session) => !session.checkOutAt);
        const row = document.createElement("tr");
        const employeeLabel = entry.personId ? entry.employeeName + " (" + entry.personId + ")" : "Unmapped";
        row.dataset.employeeFilter = entry.personId ? "employee:" + entry.personId : "unmapped";
        if (entry.personId) employeesInPreview.set(row.dataset.employeeFilter, employeeLabel);
        const status = makeCell(entry.blockedReason ?? "Ready to save");
        if (!entry.blockedReason) eligibleRows.set((entry.savePersonId ?? entry.personId) + ":" + entry.attendanceDate, status);
        const statusLabel = document.createElement("span");
        statusLabel.textContent = entry.checkOutAt ? "Left" : entry.attendanceDate === today ? "In Meet" : "Leave not reported";
        if (entry.checkOutAt) statusLabel.className = "wfh-meet-status wfh-meet-status-left";
        else if (entry.attendanceDate === today) statusLabel.className = "wfh-meet-status wfh-meet-status-active";
        const meetStatus = document.createElement("td");
        meetStatus.append(statusLabel);
        const cameraCell = makeCell(entry.cameraOffSeconds == null ? "No camera data" : durationLabel(entry.cameraOffSeconds));
        if (entry.cameraOffSeconds == null && entry.cameraDataReason) {
          const reason = document.createElement("small");
          reason.className = "wfh-camera-data-reason";
          reason.textContent = entry.cameraDataReason;
          cameraCell.append(reason);
        }
        row.append(
          makeCell(entry.meetDisplayName || "Name unavailable"),
          makeCell(formatMeetDate(entry.attendanceDate)),
          makeCell(formatMeetClock(entry.checkInAt)),
          makeCell(formatMeetClock(entry.checkOutAt)),
          meetStatus,
          makeMeetSessionsCell(entry, expandedSessions, liveThrough),
          makeCell(hasOpenSession && totalSeconds !== null ? totalLabel + (liveThrough ? " so far" : " recorded") : totalLabel),
          cameraCell,
          status,
        );
        meetRows.append(row);
      }
      for (const [key, label] of [...employeesInPreview].sort((a, b) => a[1].localeCompare(b[1]))) {
        employeeFilter.add(new Option(label, key));
      }
      meetResults.hidden = preview.rows.length === 0;
      filterPanel.hidden = meetResults.hidden;
      approvalForm.hidden = eligibleRows.size === 0;
      if (employeesInPreview.has(selectedEmployee)) employeeFilter.value = selectedEmployee;
      filterMeetRows();
      meetVisuals.update(preview.rows, today);
      const skipped = preview.skippedParticipants
        ? " Skipped " + preview.skippedParticipants + " participant record(s) without a usable Google identity."
        : "";
      const linked = preview.autoLinkedEmployees
        ? " Linked " + preview.autoLinkedEmployees + " employee(s) by matching Meet names." : "";
      if (preview.autoLinkedEmployees) void refreshWfhRoster();
      previewStatus.textContent = "Google Meet. " +
        (preview.rows.length ? preview.rows.length + " rows in preview." : "No sessions matched employee names in this date range.") +
        " Last refreshed at " + formatTime(new Date().toISOString()) + "." + linked + skipped +
        " Google Meet keeps conference records for 30 days after each call.";
    } catch (error) {
      if (version === reviewVersion) {
        previewStatus.textContent = error instanceof Error ? error.message : "The Meet preview failed.";
        void refreshMeetConnection();
      }
    } finally {
      refreshingMeet = false;
      buttons.forEach((button) => { button.disabled = false; });
      updateSaveButton();
      if (reloadPending) {
        reloadPending = false;
        startMeetRefresh();
      }
    }
  };
  startMeetRefresh = () => { void refreshMeet(); };
  meetForm.addEventListener("change", () => {
    resetMeetReview();
    startMeetRefresh();
  });
  meetForm.addEventListener("submit", (event) => {
    event.preventDefault();
    void refreshMeet(true);
  });
  window.addEventListener("hashchange", startMeetRefresh);
  document.addEventListener("visibilitychange", startMeetRefresh);
  window.setInterval(() => {
    const today = todayInIndia();
    if (meetFrom.value <= today && meetTo.value >= today && !refreshingMeet) startMeetRefresh();
  }, 60_000);
  approvalForm.addEventListener("submit", async (event) => {
    event.preventDefault();
    if (!meetPreviewId || !eligibleRows.size || savingMeet || refreshingMeet) return;
    savingMeet = true;
    saveButton.disabled = true;
    employeeFilter.disabled = true;
    const previewControls = meetForm.querySelectorAll("input, button, select");
    previewControls.forEach((control) => { control.disabled = true; });
    saveStatus.textContent = "Saving attendance…";
    try {
      const result = await requestJson("/api/hr/wfh/meet-approve", postOptions({
        previewId: meetPreviewId,
        allEligible: true,
      }));
      const outcomes = new Map([
        ...result.saved.map(({ personId, attendanceDate }) => [personId + ":" + attendanceDate, "Saved"]),
        ...result.skipped.map(({ personId, attendanceDate, reason }) => [personId + ":" + attendanceDate, reason]),
      ]);
      for (const [key, status] of eligibleRows) {
        status.textContent = outcomes.get(key) ?? "Run a fresh preview";
      }
      eligibleRows.clear();
      saveStatus.textContent = "Saved " + result.saved.length + " attendance record(s)." +
        (result.skipped.length ? " Skipped " + result.skipped.length + " record(s). See the Save status column." : "");
      previewStatus.textContent = "To add saved WFH entries to Excel, open the matching detailed report under Saved reports and click Sync WFH Attendance.";
      await refreshWfhRoster();
    } catch (error) {
      saveStatus.textContent = error instanceof Error ? error.message : "Attendance could not be saved.";
    } finally {
      previewControls.forEach((control) => { control.disabled = false; });
      savingMeet = false;
      employeeFilter.disabled = false;
      updateSaveButton();
    }
  });
  const settingsEdit = byId("wfh-settings-edit");
  const settingsForm = byId("wfh-settings-form");
  const showSettingsForm = (editing) => {
    settingsForm.hidden = !editing;
    settingsEdit.setAttribute("aria-expanded", String(editing));
    settingsEdit.textContent = editing ? "Cancel edit" : "Edit settings";
  };
  settingsEdit.addEventListener("click", () => {
    const editing = settingsForm.hidden;
    if (!editing && state) renderSettings();
    showSettingsForm(editing);
  });
  settingsForm.addEventListener("submit", async (event) => {
    event.preventDefault();
    const allowanceMinutes = Number(byId("wfh-allowance").value);
    if (!Number.isInteger(allowanceMinutes) || allowanceMinutes < 0 || allowanceMinutes > 1440) {
      message(byId("wfh-error"), "Allowance must be from 0 to 1,440 whole minutes.", true);
      return;
    }
    await mutate(async () => {
      await requestJson("/api/hr/wfh/settings", putOptions({
        configuredAttendanceProvider: byId("wfh-provider").value,
        dailyCameraOffAllowanceSeconds: allowanceMinutes * 60,
        hrCameraOffThresholdNotificationsEnabled: byId("wfh-notifications-enabled").checked,
        dataRetentionDays: Number(byId("wfh-retention").value),
      }));
      showSettingsForm(false);
    }, "WFH settings saved.");
  });
  const clearEnrollmentCode = () => {
    byId("wfh-camera-team-code").value = "";
    byId("wfh-camera-team-code-label").hidden = true;
  };
  byId("wfh-camera-team-person").addEventListener("change", clearEnrollmentCode);
  byId("wfh-camera-team-form").addEventListener("submit", async (event) => {
    event.preventDefault();
    clearEnrollmentCode();
    await mutate(async () => {
      const code = await requestJson("/api/hr/wfh/camera-team/issue", postOptions({
        personId: byId("wfh-camera-team-person").value,
      }));
      byId("wfh-camera-team-code").value = JSON.stringify(code);
      byId("wfh-camera-team-code-label").hidden = false;
    });
  });
  byId("wfh-camera-team-revoke").addEventListener("click", async () => {
    const select = byId("wfh-camera-team-person");
    if (!select.reportValidity()) return;
    clearEnrollmentCode();
    await mutate(() => requestJson("/api/hr/wfh/camera-team/revoke", postOptions({ personId: select.value })), "Camera enrollment revoked.");
  });
}

async function refreshMeetConnection() {
  try {
    renderMeetConnection(await requestJson("/api/hr/wfh/meet-setup"));
  } catch {
    // The preview and connect buttons show their own request errors.
  }
}

export async function initializeWfhInterface(token) {
  const canManage = byId("hr-view").dataset.manage !== "false";
  byId("hr-roster-login-field").hidden = !canManage;
  byId("hr-roster-form-title").hidden = !canManage;
  byId("wfh-meet-connect-actions").hidden = !canManage;
  csrfToken = token;
  if (!initialized) {
    initializeHandlers();
    initialized = true;
  }
  showDashboardSection();
  byId("hr-overview-roster-count").textContent = "";
  byId("hr-overview-camera-count").textContent = "";
  byId("hr-overview-roster-rows").replaceChildren();
  byId("hr-overview-roster-table").hidden = true;
  byId("hr-overview-roster-empty").hidden = true;
  for (const id of ["hr-overview-employees", "hr-overview-meet"]) byId(id).textContent = "—";
  await Promise.all([
    refreshWfhRoster(),
    requestJson("/api/hr/wfh/meet-setup").then(renderMeetSetup).catch((error) => {
      byId("wfh-meet-setup-status").textContent = error.message;
    }),
  ]);
}

export function resetWfhInterface() {
  csrfToken = "";
  byId("wfh-saved-records-rows").replaceChildren();
  byId("wfh-saved-records-table").hidden = true;
  byId("wfh-saved-records-status").textContent = "";
  rosterView = defaultRosterView;
  byId("hr-attendance-chart-rows").replaceChildren();
  byId("hr-attendance-month").value = "";
  byId("hr-attendance-card-grid").replaceChildren();
  renderRosterView();
  meetConnected = false;
  clearMeetReview();
  byId("wfh-camera-team-code").value = "";
  byId("wfh-camera-team-code-label").hidden = true;
}
