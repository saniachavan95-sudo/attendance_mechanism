import { applyWorkbookPaidLeaveBalances } from "./workbook-paid-leave.js";
import { showWorkbookInfographic } from "./workbook-infographic.js";
import { reportDayNumber } from "./reports.js";
import { excelClockDateSeconds } from "./work-duration.js";
import {
  extractAttendanceData,
  fillAttendanceTemplate,
  recalculateWorkingDayTotals,
} from "./attendance.js";
import {
  extractDetailedReportEmployees,
  extractSimplifiedReportEmployees,
  consolidateSimplifiedReportHeader,
  fillSimplifiedReportTemplate,
} from "./reports.js";
import {
  APPROVED_HALF_DAY,
  firstPaidLeaveApril,
  probationEndFromJoiningDate,
} from "./paid-leaves.js";
import {
  getWorkbookPreviewFillTone,
  getWorkbookCellText,
  getWorkbookCellStyle,
  getWorkbookPreviewFillColor,
  getWorkbookPreviewDimensions,
} from "./workbook-preview.js";
import { resetWfhInterface, initializeWfhInterface, refreshWfhRoster } from "./wfh-ui.js";
import "./style.css";
import "./remember-me.css";
import "./publish.css";
import "./theme.css";
import "./employee-selection.css";
import "./wfh.css";
import { createOwnerReview } from "./owner-review.js";

const elements = {
  loginView: document.querySelector("#login-view"),
  hrView: document.querySelector("#hr-view"),
  adminView: document.querySelector("#admin-view"),
  loginForm: document.querySelector("#login-form"),
  username: document.querySelector("#username"),
  password: document.querySelector("#password"),
  rememberMe: document.querySelector("#remember-me"),
  loginButton: document.querySelector("#login-button"),
  loginError: document.querySelector("#login-error"),
  setupNote: document.querySelector("#setup-note"),
  topbarNote: document.querySelector("#topbar-note"),
  themeToggle: document.querySelector("#theme-toggle"),
  themeToggleLabel: document.querySelector("#theme-toggle-label"),
  sessionControls: document.querySelector("#session-controls"),
  roleBadge: document.querySelector("#role-badge"),
  logoutButton: document.querySelector("#logout-button"),
  rawInput: document.querySelector("#raw-file"),
  dropZone: document.querySelector("#drop-zone"),
  fileSummary: document.querySelector("#file-summary"),
  fileName: document.querySelector("#file-name"),
  fileDetails: document.querySelector("#file-details"),
  editEmployeeSelection: document.querySelector("#edit-employee-selection"),
  changeFile: document.querySelector("#change-file"),
  employeeSelection: document.querySelector("#employee-selection"),
  employeeSelectionCount: document.querySelector("#employee-selection-count"),
  employeeSearch: document.querySelector("#employee-search"),
  employeeSelectAll: document.querySelector("#employee-select-all"),
  employeeClearSelection: document.querySelector("#employee-clear-selection"),
  employeeList: document.querySelector("#employee-list"),
  employeeScheduleStatus: document.querySelector("#employee-schedule-status"),
  generateButton: document.querySelector("#generate-button"),
  errorMessage: document.querySelector("#error-message"),
  successMessage: document.querySelector("#success-message"),
  refreshHrWorkbooks: document.querySelector("#refresh-hr-workbooks"),
  hrWorkbooksError: document.querySelector("#hr-workbooks-error"),
  hrWorkbooksSuccess: document.querySelector("#hr-workbooks-success"),
  hrWorkbooksLoading: document.querySelector("#hr-workbooks-loading"),
  hrWorkbooksEmpty: document.querySelector("#hr-workbooks-empty"),
  hrWorkbooksPanel: document.querySelector("#hr-workbooks-panel"),
  hrWorkbooksBody: document.querySelector("#hr-workbooks-body"),
  workbookPreviewDialog: document.querySelector("#workbook-preview-dialog"),
  workbookPreviewTitle: document.querySelector("#workbook-preview-title"),
  workbookPreviewStatus: document.querySelector("#workbook-preview-status"),
  workbookPreviewContent: document.querySelector("#workbook-preview-content"),
  workbookPreviewHeading: document.querySelector(".workbook-preview-header .eyebrow"),
  saveWorkbookEdit: document.querySelector("#save-workbook-edit"),
  closeWorkbookPreview: document.querySelector("#close-workbook-preview"),
  refreshWorkbooks: document.querySelector("#refresh-workbooks"),
  adminError: document.querySelector("#admin-error"),
  adminLoading: document.querySelector("#admin-loading"),
  adminEmpty: document.querySelector("#admin-empty"),
  workbooksPanel: document.querySelector("#workbooks-panel"),
  workbooksBody: document.querySelector("#workbooks-body"),
  workbooksCount: document.querySelector("#workbooks-count"),
};

let selectedFile = null;
let attendanceData = null;
let selectedEmployeeIds = new Set();
let employeeSchedules = new Map();
let excelJsPromise;
let canManage = false;
let csrfToken = null;
let activeEmployeePreview = null;
const employeeScheduleSaveQueues = new Map();

function getExcelJS() {
  if (!excelJsPromise) {
    excelJsPromise = import("exceljs").then((module) => module.default);
  }
  return excelJsPromise;
}

function applyTheme(theme) {
  const isDark = theme === "dark";
  document.documentElement.dataset.theme = isDark ? "dark" : "light";
  elements.themeToggle.setAttribute("aria-label", `Switch to ${isDark ? "light" : "dark"} theme`);
  elements.themeToggle.setAttribute("aria-pressed", String(isDark));
  elements.themeToggleLabel.textContent = `${isDark ? "Light" : "Dark"} mode`;
  document.querySelector('meta[name="theme-color"]').content = getComputedStyle(document.documentElement).getPropertyValue("--page").trim();
}

function initializeTheme() {
  const savedTheme = localStorage.getItem("daymark-theme");
  const systemPrefersDark = window.matchMedia("(prefers-color-scheme: dark)").matches;
  const theme = savedTheme === "light" || savedTheme === "dark"
    ? savedTheme
    : systemPrefersDark ? "dark" : "light";
  applyTheme(theme);
  elements.themeToggle.addEventListener("click", () => {
    const nextTheme = document.documentElement.dataset.theme === "dark" ? "light" : "dark";
    applyTheme(nextTheme);
    localStorage.setItem("daymark-theme", nextTheme);
  });
}

function setDefaultDropText() {
  elements.dropZone.querySelector(".drop-primary").textContent = "Drop your workbook here";
  const browseText = document.createElement("span");
  browseText.textContent = "browse files";
  elements.dropZone.querySelector(".drop-secondary").replaceChildren("or ", browseText);
}

function setMessage(element, message) {
  element.textContent = message;
  element.hidden = false;
}

function clearUploadMessages() {
  elements.errorMessage.hidden = true;
  elements.successMessage.hidden = true;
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
    throw new Error("The server returned an unreadable response. Try again.");
  }
  if (!response.ok) throw new Error(payload.error || "The request could not be completed.");
  return payload;
}

const pairingPanel = document.querySelector("#daymark-pairing");
const hrActivityButton = document.querySelector("#hr-activity-open");
const hrActivityDialog = document.querySelector("#hr-activity-dialog");
const hrActivityFilter = document.querySelector("#hr-activity-filter");
const hrActivityEmployee = document.querySelector("#hr-activity-employee");
const hrActivityDate = document.querySelector("#hr-activity-date");
const hrActivityAction = document.querySelector("#hr-activity-action");
const hrActivityDay = new Intl.DateTimeFormat("en-CA", {
  timeZone: "Asia/Kolkata", year: "numeric", month: "2-digit", day: "2-digit",
});
let hrActivityEntries = [];

async function loadHrActivity(feedback = "") {
  const status = document.querySelector("#hr-activity-status");
  document.querySelector("#hr-activity-entries").replaceChildren();
  status.textContent = "Loading HR activity…";
  if (!hrActivityDialog.open) hrActivityDialog.showModal();
  try {
    hrActivityEntries = await requestJson("/api/owner/hr-activity");
    const selected = hrActivityAction.value;
    const actions = [...new Set(hrActivityEntries.map((entry) => entry.action))].sort();
    hrActivityAction.replaceChildren(new Option("All actions", ""),
      ...actions.map((action) => new Option(action, action)));
    if (actions.includes(selected)) hrActivityAction.value = selected;
    renderHrActivity(feedback);
  } catch (error) {
    hrActivityEntries = [];
    status.textContent = error.message;
  }
}

function renderHrActivity(feedback = "") {
  const status = document.querySelector("#hr-activity-status");
  const entries = document.querySelector("#hr-activity-entries");
  entries.replaceChildren();
  const activity = hrActivityEntries;
  const query = hrActivityEmployee.value.trim().toLowerCase();
  const visible = activity.filter((entry) => {
    const reviewStatus = entry.undoneAt ? "undone" : entry.reviewedAt ? "reviewed" : "pending";
    return (hrActivityFilter.value === "all" || hrActivityFilter.value === reviewStatus)
      && (!query || entry.employees?.some(({ personId, name }) => (name + " " + personId).toLowerCase().includes(query)))
      && (!hrActivityDate.value || hrActivityDay.format(new Date(entry.at)) === hrActivityDate.value)
      && (!hrActivityAction.value || entry.action === hrActivityAction.value);
  });
  status.textContent = feedback || (visible.length ? "" : activity.length
    ? "No changes match this view." : "No HR changes recorded yet.");
  for (const entry of visible) {
    const item = document.createElement("article");
    item.className = "wfh-sync-proposal";
    const heading = document.createElement("h3");
    heading.textContent = entry.action;
    const time = document.createElement("p");
    time.textContent = entry.username + " · " + new Date(entry.at).toLocaleString();
    const details = document.createElement("p");
    details.textContent = entry.labels.join(", ") +
      (entry.additionalChanges ? " and " + entry.additionalChanges + " more" : "");
    item.append(heading, time, details);
    const employeeTypes = { permanent: "Permanent employee", probation: "Probation employee" };
    for (const change of entry.employeeTypeChanges ?? []) {
      const line = document.createElement("p");
      const previous = employeeTypes[change.before] ?? change.before ?? "No value";
      const current = employeeTypes[change.after] ?? change.after ?? "No value";
      line.textContent = change.name + " (" + change.personId + ") · " + previous + " → " + current;
      item.append(line);
    }
    if (entry.dailyAttendanceChanges?.length) {
      const { name, personId } = entry.attendanceEmployee;
      item.append(createPreviewTable("Daily attendance edits for " + name + " (" + personId + ")",
        ["Attendance date", "Previous status", "New status"],
        entry.dailyAttendanceChanges.map(({ date, before, after }) => [date, before || "—", after || "—"])));
    }
    if (entry.reviewedAt) {
      const reviewed = document.createElement("p");
      reviewed.textContent = "Reviewed · " + new Date(entry.reviewedAt).toLocaleString();
      item.append(reviewed);
    }
    if (!entry.reviewedAt && !entry.undoneAt) {
      const review = document.createElement("button");
      review.type = "button";
      review.className = "secondary-button";
      review.textContent = "Changes saved";
      review.addEventListener("click", async () => {
        review.disabled = true;
        try {
          await requestJson("/api/owner/hr-activity/" + encodeURIComponent(entry.id) + "/review", postOptionsForMain({}));
          await loadHrActivity("Marked as reviewed.");
        } catch (error) {
          status.textContent = error.message;
          review.disabled = false;
        }
      });
      item.append(review);
    }
    if (entry.canUndo) {
      const undo = document.createElement("button");
      undo.type = "button";
      undo.className = "secondary-button";
      undo.textContent = "Undo change";
      undo.addEventListener("click", async () => {
        if (!window.confirm("Undo this HR change and restore the previous values for everyone?")) return;
        undo.disabled = true;
        try {
          await requestJson("/api/owner/hr-activity/" + encodeURIComponent(entry.id) + "/undo", postOptionsForMain({}));
          await loadHrActivity("Change undone.");
          await Promise.all([refreshWfhRoster(), refreshHrWorkbookList()]);
        } catch (error) {
          status.textContent = error.message;
          undo.disabled = false;
        }
      });
      item.append(undo);
    } else if (entry.undoneAt) {
      const notice = document.createElement("p");
      notice.textContent = "Undone";
      item.append(notice);
    }
    entries.append(item);
  }

}
hrActivityButton.addEventListener("click", () => void loadHrActivity());
hrActivityFilter.addEventListener("change", () => renderHrActivity());
hrActivityEmployee.addEventListener("input", () => renderHrActivity());
hrActivityDate.addEventListener("change", () => renderHrActivity());
hrActivityAction.addEventListener("change", () => renderHrActivity());

const ownerSyncPanel = document.querySelector("#daymark-owner-sync");
const pairingForm = document.querySelector("#daymark-pair-form");
const pairingStatus = document.querySelector("#daymark-pair-status");
const issuedCode = document.querySelector("#daymark-issued-code");
const ownerSyncStatus = document.querySelector("#daymark-owner-sync-status");
let sharedRefreshTimer;
const ownerReview = createOwnerReview(requestJson, () => csrfToken,
  () => Promise.all([refreshWfhRoster(), refreshHrWorkbookList()]));

pairingForm.addEventListener("submit", async (event) => {
  event.preventDefault();
  const button = pairingForm.querySelector("button");
  button.disabled = true;
  try {
    await requestJson("/api/viewer/pair", postOptionsForMain({ code: pairingForm.elements.code.value.trim() }));
    pairingForm.reset();
    pairingStatus.textContent = "Laptop paired.";
    await showDashboard(await requestJson("/api/session"));
  } catch (error) {
    pairingStatus.textContent = error.message;
  } finally {
    button.disabled = false;
  }
});

document.querySelector("#daymark-issue-code").addEventListener("click", async () => {
  try {
    const { code } = await requestJson("/api/hr/viewer-code", postOptionsForMain({}));
    issuedCode.value = code;
    issuedCode.hidden = false;
    ownerSyncStatus.textContent = "Copy this one-time code to HR’s laptop within 10 minutes.";
  } catch (error) {
    ownerSyncStatus.textContent = error.message;
  }
});

document.querySelector("#daymark-revoke-pairing").addEventListener("click", async () => {
  if (!window.confirm("Disconnect all paired Daymark devices?")) return;
  try {
    await requestJson("/api/hr/viewer-code", { method: "DELETE", headers: { "X-CSRF-Token": csrfToken } });
    issuedCode.value = "";
    issuedCode.hidden = true;
    ownerSyncStatus.textContent = "Paired devices disconnected.";
  } catch (error) {
    ownerSyncStatus.textContent = error.message;
  }
});

function showLogin(setupRequired = false) {
  ownerReview.setEnabled(false);
  hrActivityButton.hidden = true;
  clearInterval(sharedRefreshTimer);
  pairingPanel.hidden = true;
  ownerSyncPanel.hidden = true;
  issuedCode.value = "";
  issuedCode.hidden = true;
  pairingForm.reset();
  ownerSyncStatus.textContent = "";
  document.querySelector("#hr-roster-cancel-edit").click();
  csrfToken = null;
  resetWfhInterface();
  elements.loginView.hidden = false;
  elements.hrView.hidden = true;
  elements.adminView.hidden = true;
  elements.sessionControls.hidden = true;
  elements.topbarNote.hidden = false;
  elements.setupNote.hidden = !setupRequired;
}

async function showDashboard(session) {
  csrfToken = session.csrfToken;
  elements.loginView.hidden = true;
  canManage = Boolean(session.canManage);
  elements.hrView.dataset.manage = String(canManage);
  elements.hrView.hidden = session.user.role === "admin";
  elements.adminView.hidden = session.user.role !== "admin";
  elements.sessionControls.hidden = false;
  elements.topbarNote.hidden = true;
  elements.roleBadge.textContent = `${session.user.role.toUpperCase()} · ${session.user.username}`;
  clearInterval(sharedRefreshTimer);
  ownerSyncPanel.hidden = session.user.role !== "owner" || session.hostedPortal;
  ownerReview.setEnabled(session.user.role === "owner" && !session.viewerMode);
  hrActivityButton.hidden = session.user.role !== "owner" || session.viewerMode;
  pairingPanel.hidden = true;
  if (session.viewerMode) {
    const { paired } = await requestJson("/api/viewer/connection");
    pairingPanel.hidden = paired;
    pairingForm.hidden = session.user.role !== "hr";
    pairingStatus.textContent = paired ? "" : session.user.role === "hr"
      ? "Enter your one-time Daymark pairing code."
      : "HR needs to pair this laptop before reports can be viewed.";
    if (!paired) {
      elements.hrView.hidden = true;
      elements.adminView.hidden = true;
      return;
    }
  }
  if (session.viewerMode || session.user.role === "owner" || session.user.role === "admin") {
    sharedRefreshTimer = setInterval(async () => {
      if (document.hidden) return;
      if (session.viewerMode) {
        const response = await fetch("/api/viewer/connection").catch(() => null);
        if (response?.ok && !(await response.json()).paired) {
          await showDashboard(session);
          return;
        }
      }
      if (session.user.role === "admin") await refreshWorkbookList();
      else if (!location.hash || location.hash === "#hr-overview") {
        if (!document.querySelector("#hr-roster-add-form").dataset.editingId) await refreshWfhRoster();
        await refreshHrWorkbookList();
      } else if (location.hash === "#hr-saved-reports" && !document.querySelector("dialog[open]")) {
        await refreshHrWorkbookList();
      }
    }, 30000);
  }
  if (session.user.role === "admin") await refreshWorkbookList();
  else {
    if (!localStorage.getItem("daymark-theme")) applyTheme("dark");
    document.querySelector("#hr-overview-reports").textContent = "—";
    await Promise.all([refreshHrWorkbookList(), initializeWfhInterface(csrfToken)]);
  }
}

function formatDate(value) {
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return "Unknown date";
  return date.toLocaleString(undefined, { dateStyle: "medium", timeStyle: "short" });
}

function createTableCell(value) {
  const cell = document.createElement("td");
  cell.textContent = value;
  return cell;
}

function renderWorkbooks(records) {
  elements.workbooksBody.replaceChildren();
  for (const record of records) {
    const row = document.createElement("tr");
    row.append(
      createTableCell(record.filename),
      createTableCell(String(record.employeeCount)),
      createTableCell(record.createdBy),
      createTableCell(formatDate(record.createdAt)),
    );
    const downloadCell = document.createElement("td");
    const downloadLink = document.createElement("a");
    downloadLink.className = "download-link";
    downloadLink.href = `/api/workbooks/${encodeURIComponent(record.id)}/download`;
    downloadLink.textContent = "Download";
    downloadCell.className = "hr-report-actions";
    const previewButton = document.createElement("button");
    previewButton.type = "button";
    previewButton.className = "secondary-button";
    previewButton.textContent = "Preview";
    previewButton.addEventListener("click", () => previewWorkbook(record, previewButton, { admin: true }));
    downloadCell.append(previewButton, createWorkbookInfographicButton(record, true), downloadLink);
    row.append(downloadCell);
    elements.workbooksBody.append(row);
  }
  elements.workbooksCount.textContent = `${records.length} ${records.length === 1 ? "workbook" : "workbooks"} available`;
  elements.workbooksPanel.hidden = records.length === 0;
  elements.adminEmpty.hidden = records.length !== 0;
}

function renderHrWorkbooks(records) {
  document.querySelector("#hr-overview-reports").textContent = String(records.length);
  elements.hrWorkbooksBody.replaceChildren();
  for (const record of records) {
    const isSimplified = record.kind === "simplified";
    const row = document.createElement("tr");
    row.append(
      createTableCell(record.filename),
      createTableCell(isSimplified ? "Simplified" : "Detailed · HR only"),
      createTableCell(String(record.employeeCount)),
      createTableCell(formatDate(record.createdAt)),
      createTableCell(
        isSimplified
          ? record.stale ? "Simplified · Stale draft" : record.status === "draft" ? "Simplified · Draft" : "Simplified · Published"
          : "HR only",
      ),
    );
    const actionCell = document.createElement("td");
    actionCell.className = "hr-report-actions";
    const previewButton = document.createElement("button");
    previewButton.className = "preview-button";
    previewButton.type = "button";
    previewButton.textContent = "Preview";
    previewButton.setAttribute("aria-label", `Preview ${record.filename}`);
    previewButton.addEventListener("click", () => previewWorkbook(record, previewButton));
    actionCell.append(previewButton);

    if (isSimplified) {
      actionCell.append(createWorkbookInfographicButton(record));
      if (record.status === "draft" && !record.stale) {
        const publishButton = document.createElement("button");
        publishButton.className = "publish-button";
        publishButton.type = "button";
        publishButton.textContent = "Review & publish";
        publishButton.addEventListener("click", () => reviewBeforePublishing(record, publishButton));
        actionCell.append(publishButton);
      }
    } else {
      const employeePreviewButton = document.createElement("button");
      employeePreviewButton.className = "employee-preview-button";
      employeePreviewButton.type = "button";
      employeePreviewButton.textContent = "Employees";
      employeePreviewButton.setAttribute("aria-label", `Preview employees in ${record.filename}`);
      employeePreviewButton.addEventListener("click", () =>
        previewHrEmployees(record, employeePreviewButton),
      );
      actionCell.append(employeePreviewButton);

      const simplifiedButton = document.createElement("button");
      simplifiedButton.className = "simplified-button";
      simplifiedButton.type = "button";
      simplifiedButton.textContent = "Create simplified";
      simplifiedButton.setAttribute("aria-label", `Create simplified report from ${record.filename}`);
      simplifiedButton.addEventListener("click", () => createSimplifiedReport(record, simplifiedButton));
      actionCell.append(simplifiedButton);

      if (record.canSyncWfh) {
        const syncButton = document.createElement("button");
        syncButton.className = "simplified-button";
        syncButton.type = "button";
        syncButton.textContent = "Sync WFH Attendance";
        syncButton.setAttribute("aria-label", `Sync WFH attendance into ${record.filename}`);
        syncButton.addEventListener("click", () => syncWfhAttendance(record, syncButton));
        actionCell.append(syncButton);
      }
    }

    const deleteButton = document.createElement("button");
    deleteButton.className = "delete-button";
    deleteButton.type = "button";
    deleteButton.textContent = "Delete";
    deleteButton.setAttribute("aria-label", `Delete ${record.filename}`);
    deleteButton.addEventListener("click", () => deleteHrWorkbook(record.id, record.filename, deleteButton));
    actionCell.append(deleteButton);
    row.append(actionCell);
    elements.hrWorkbooksBody.append(row);
  }
  elements.hrWorkbooksPanel.hidden = records.length === 0;
  elements.hrWorkbooksEmpty.hidden = records.length !== 0;
}

async function refreshWorkbookList() {
  elements.adminError.hidden = true;
  elements.adminLoading.hidden = false;
  elements.adminEmpty.hidden = true;
  elements.workbooksPanel.hidden = true;
  elements.refreshWorkbooks.disabled = true;
  try {
    renderWorkbooks(await requestJson("/api/workbooks"));
  } catch (error) {
    setMessage(elements.adminError, error instanceof Error ? error.message : "The workbook list could not be loaded.");
  } finally {
    elements.adminLoading.hidden = true;
    elements.refreshWorkbooks.disabled = false;
  }
}

async function refreshHrWorkbookList() {
  elements.hrWorkbooksError.hidden = true;
  elements.hrWorkbooksSuccess.hidden = true;
  elements.hrWorkbooksLoading.hidden = false;
  elements.hrWorkbooksEmpty.hidden = true;
  elements.hrWorkbooksPanel.hidden = true;
  elements.refreshHrWorkbooks.disabled = true;
  try {
    renderHrWorkbooks(await requestJson("/api/hr/workbooks"));
  } catch (error) {
    setMessage(elements.hrWorkbooksError, error instanceof Error ? error.message : "Your reports could not be loaded.");
  } finally {
    elements.hrWorkbooksLoading.hidden = true;
    elements.refreshHrWorkbooks.disabled = false;
  }
}

async function reviewBeforePublishing(record, button) {
  const dialog = document.querySelector("#month-end-review-dialog");
  const status = document.querySelector("#month-end-review-status");
  const results = document.querySelector("#month-end-review-results");
  const publish = document.querySelector("#month-end-confirm-publish");
  const controller = new AbortController();
  results.replaceChildren();
  status.textContent = "Checking " + record.reportMonth + "…";
  publish.disabled = true;
  publish.onclick = null;
  dialog.addEventListener("close", () => controller.abort(), { once: true });
  dialog.showModal();
  try {
    const review = await requestJson("/api/hr/workbooks/" + encodeURIComponent(record.id) + "/month-end-review",
      { signal: controller.signal });
    if (controller.signal.aborted) return;
    status.textContent = "Report month: " + review.reportMonth + ". " + review.warnings.join(" ");
    for (const [label, items] of [
      ["Unmatched Meet records", review.unmatched],
      ["Open Meet sessions", review.openSessions],
      ["Skipped or unsynced WFH entries", review.skippedWfh],
    ]) {
      const section = createPreviewSection(label + " (" + items.length + ")", "employee-table-section");
      if (items.length) {
        section.append(createPreviewTable(label, ["Employee or participant", "Date", "Reason"],
          items.map(({ name, date, reason }) => [name, date, reason])));
      } else {
        const empty = document.createElement("p");
        empty.textContent = "No entries found.";
        section.append(empty);
      }
      results.append(section);
    }
    const note = document.createElement("p");
    note.className = "wfh-help";
    note.textContent = "Open sessions are based on the history Google Meet still provides.";
    results.append(note);
    publish.disabled = false;
    publish.onclick = () => {
      publish.disabled = true;
      dialog.close();
      void publishHrWorkbook(record.id, button);
    };
  } catch (error) {
    if (!controller.signal.aborted) status.textContent = error.message;
  }
}

async function publishHrWorkbook(id, button) {
  button.disabled = true;
  elements.hrWorkbooksError.hidden = true;
  try {
    const record = await requestJson(`/api/hr/workbooks/${encodeURIComponent(id)}/publish`, {
      method: "POST",
      headers: { "X-CSRF-Token": csrfToken ?? "" },
    });
    await refreshHrWorkbookList();
    setMessage(elements.hrWorkbooksSuccess, `${record.filename} is now published for admin review.`);
  } catch (error) {
    setMessage(elements.hrWorkbooksError, error instanceof Error ? error.message : "The report could not be published.");
    button.disabled = false;
  }
}

function getColumnLabel(columnNumber) {
  let label = "";
  let number = columnNumber;
  while (number > 0) {
    const remainder = (number - 1) % 26;
    label = String.fromCharCode(65 + remainder) + label;
    number = Math.floor((number - 1) / 26);
  }
  return label;
}

function renderWorkbookPreview(workbook, { simplified = false } = {}) {
  const worksheet = workbook.worksheets[0];
  if (!worksheet) throw new Error("This report does not contain a worksheet to preview.");

  if (simplified) consolidateSimplifiedReportHeader(worksheet);
  const { rowCount, columnCount } = getWorkbookPreviewDimensions(worksheet);
  if (!worksheet.actualRowCount || !worksheet.actualColumnCount) {
    elements.workbookPreviewStatus.textContent = "This worksheet has no report data to preview.";
    elements.workbookPreviewContent.replaceChildren();
    return;
  }

  const visibleRows = Math.min(rowCount, 300);
  const visibleColumns = Math.min(columnCount, 40);
  const table = document.createElement("table");
  table.className = simplified ? "preview-table simplified-preview-table" : "preview-table";
  table.setAttribute("aria-label", `${worksheet.name} report preview`);

  const tableHead = document.createElement("thead");
  const headingRow = document.createElement("tr");
  const rowHeading = document.createElement("th");
  rowHeading.scope = "col";
  rowHeading.textContent = "#";
  headingRow.append(rowHeading);
  for (let columnNumber = 1; columnNumber <= visibleColumns; columnNumber += 1) {
    const heading = document.createElement("th");
    heading.scope = "col";
    heading.textContent = getColumnLabel(columnNumber);
    headingRow.append(heading);
  }
  tableHead.append(headingRow);

  const tableBody = document.createElement("tbody");
  for (let rowNumber = 1; rowNumber <= visibleRows; rowNumber += 1) {
    const row = document.createElement("tr");
    const rowLabel = document.createElement("th");
    rowLabel.scope = "row";
    rowLabel.textContent = String(rowNumber);
    row.append(rowLabel);
    for (let columnNumber = 1; columnNumber <= visibleColumns; columnNumber += 1) {
      const cell = document.createElement("td");
      const workbookCell = worksheet.getCell(rowNumber, columnNumber);
      const dayNumber = !simplified && rowNumber === 7 && columnNumber >= 2 && columnNumber <= 32
        ? reportDayNumber(workbookCell.value) : null;
      cell.textContent = dayNumber === null ? getWorkbookCellText(workbookCell) : String(dayNumber);
      if (!simplified) {
        const workbookCellStyle = getWorkbookCellStyle(workbookCell);
        const isStatusRow = worksheet.getCell(rowNumber, 1).text?.trim().toLowerCase() === "status";
        const isUnclassifiedStatusDay = columnNumber >= 2 && columnNumber <= 32 && (
          (isStatusRow && getWorkbookCellText(workbookCell).trim().toUpperCase() === "A-#") ||
          [1, 2].some((rowOffset) => {
            const statusRow = worksheet.getCell(rowNumber + rowOffset, 1);
            const statusCell = worksheet.getCell(rowNumber + rowOffset, columnNumber);
            return statusRow.text?.trim().toLowerCase() === "status" &&
              getWorkbookCellText(statusCell).trim().toUpperCase() === "A-#";
          })
        );
        const fillColor = getWorkbookPreviewFillColor(
          workbookCell,
          isStatusRow && columnNumber >= 2 && columnNumber <= 32,
          isUnclassifiedStatusDay,
        );
        const fillTone = getWorkbookPreviewFillTone(fillColor);
        cell.classList.add(`workbook-cell-${fillTone}-fill`);
        if (fillTone !== "theme") cell.style.backgroundColor = `#${fillColor.slice(-6)}`;
        const fontColor = workbookCellStyle.font?.color?.argb;
        if (typeof fontColor === "string") cell.style.color = `#${fontColor.slice(-6)}`;
        if (workbookCellStyle.font?.bold) cell.style.fontWeight = "700";
      }
      row.append(cell);
    }
    tableBody.append(row);
  }
  table.append(tableHead, tableBody);
  elements.workbookPreviewContent.replaceChildren(table);

  const limitsReached = rowCount > visibleRows || columnCount > visibleColumns;
  elements.workbookPreviewStatus.textContent = `Worksheet: ${worksheet.name}. Showing ${visibleRows} of ${rowCount} rows and ${visibleColumns} of ${columnCount} columns.` +
      (limitsReached ? " Download the workbook to review the full report." : "");
}

function createWorkbookInfographicButton(record, admin = false) {
  const button = document.createElement("button");
  button.className = "secondary-button";
  button.type = "button";
  button.textContent = "Infographic";
  button.setAttribute("aria-label", "View infographic for " + record.filename);
  button.addEventListener("click", () => openWorkbookInfographic(record, button, admin));
  return button;
}

async function openWorkbookInfographic(record, button, admin) {
  button.disabled = true;
  try {
    const workbook = await loadHrWorkbook(record.id, admin);
    showWorkbookInfographic(record, extractSimplifiedReportEmployees(workbook));
  } catch (error) {
    setMessage(admin ? elements.adminError : elements.hrWorkbooksError,
      error instanceof Error ? error.message : "The workbook infographic could not be opened.");
  } finally {
    button.disabled = false;
  }
}

async function loadHrWorkbook(id, admin = false) {
  const encodedId = encodeURIComponent(id);
  const url = admin ? "/api/workbooks/" + encodedId + "/download" : "/api/hr/workbooks/" + encodedId + "/preview";
  const response = await fetch(url, { credentials: "same-origin" });
  if (!response.ok) {
    let payload;
    try {
      payload = await response.json();
    } catch {
      throw new Error("The report could not be loaded. Try again.");
    }
    throw new Error(payload.error || "The report could not be loaded. Try again.");
  }
  const ExcelJS = await getExcelJS();
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(await response.arrayBuffer());
  return workbook;
}

async function previewWorkbook({ id, filename, kind, reportMonth }, button, { admin = false } = {}) {
  button.disabled = true;
  activeEmployeePreview = null;
  elements.saveWorkbookEdit.hidden = true;
  elements.workbookPreviewHeading.textContent = "REPORT PREVIEW";
  elements.workbookPreviewTitle.textContent = filename;
  elements.workbookPreviewStatus.className = "preview-status";
  elements.workbookPreviewStatus.textContent = "Loading report preview…";
  elements.workbookPreviewContent.replaceChildren();
  elements.workbookPreviewDialog.showModal();
  try {
    const workbook = await loadHrWorkbook(id, admin);
    if (!admin && kind === "detailed") await updatePaidLeaveBalances(workbook, reportMonth);
    renderWorkbookPreview(workbook, { simplified: admin || kind === "simplified" });
  } catch (error) {
    elements.workbookPreviewStatus.classList.add("message-error");
    elements.workbookPreviewStatus.textContent =
      error instanceof Error ? error.message : "The report preview could not be loaded. Try again.";
  } finally {
    button.disabled = false;
  }
}

function displayPreviewValue(value) {
  const text = value == null ? "" : String(value).trim();
  return text || "—";
}

function createPreviewTable(label, headers, rows) {
  const table = document.createElement("table");
  table.className = "employee-data-table";
  table.setAttribute("aria-label", label);
  const head = document.createElement("thead");
  const headingRow = document.createElement("tr");
  for (const header of headers) {
    const cell = document.createElement("th");
    cell.scope = "col";
    cell.textContent = header;
    headingRow.append(cell);
  }
  head.append(headingRow);

  const body = document.createElement("tbody");
  for (const values of rows) {
    const row = document.createElement("tr");
    for (const value of values) {
      const cell = document.createElement("td");
      cell.textContent = displayPreviewValue(value);
      row.append(cell);
    }
    body.append(row);
  }
  table.append(head, body);
  return table;
}

function employeeProfileRows(employee) {
  return [
    ["Person ID", employee.personId],
    ["Department", employee.department],
    ["Position", employee.position],
    ["Joining date", employee.joiningDate],
  ];
}

function employeeSummaryRows(employee) {
  return [
    ["Total days", employee.totalDays],
    ["Working days", employee.totalWorkingDays],
    ["Leaves", employee.leaves],
    ["Late marks", employee.lateMarks],
    ["Half days", employee.lateMarkHalfDays],
    ["After late mark working days", employee.afterLateWorkingDays],
    ["Paid leaves remaining", employee.leaveBalance],
  ];
}

function createPreviewSection(title, className) {
  const section = document.createElement("section");
  section.className = className;
  const heading = document.createElement("h3");
  heading.textContent = title;
  section.append(heading);
  return section;
}

function renderEmployeeInfographic(container, employee) {
  const profile = document.createElement("section");
  profile.className = "employee-profile-card";
  const identity = document.createElement("div");
  identity.className = "employee-profile-identity";
  const avatar = document.createElement("span");
  avatar.className = "employee-avatar";
  avatar.setAttribute("aria-hidden", "true");
  avatar.textContent = employee.name
    .split(/\s+/)
    .filter(Boolean)
    .slice(0, 2)
    .map((part) => part[0].toUpperCase())
    .join("");
  const identityText = document.createElement("div");
  const name = document.createElement("h3");
  name.textContent = employee.name;
  const identifier = document.createElement("p");
  identifier.textContent = employee.personId
    ? `Employee record · ${employee.personId}`
    : "Employee record";
  identityText.append(name, identifier);
  identity.append(avatar, identityText);
  const profileFields = document.createElement("dl");
  profileFields.className = "employee-profile-fields";
  for (const [label, value] of employeeProfileRows(employee)) {
    const field = document.createElement("div");
    const term = document.createElement("dt");
    term.textContent = label;
    const description = document.createElement("dd");
    description.textContent = displayPreviewValue(value);
    field.append(term, description);
    profileFields.append(field);
  }
  profile.append(identity, profileFields);
  container.append(profile);

  const summary = createPreviewSection("Monthly summary", "employee-summary-section");
  const metricGrid = document.createElement("div");
  metricGrid.className = "employee-metric-grid";
  employeeSummaryRows(employee).forEach(([label, value], index) => {
    const card = document.createElement("article");
    card.className = "employee-metric-card";
    card.dataset.metric = String(index);
    const metricLabel = document.createElement("span");
    metricLabel.textContent = label;
    const metricValue = document.createElement("strong");
    metricValue.textContent = displayPreviewValue(value);
    card.append(metricLabel, metricValue);
    metricGrid.append(card);
  });
  summary.append(metricGrid);
  container.append(summary);

  const dailySection = createPreviewSection("Daily attendance", "employee-daily-section");
  const days = document.createElement("div");
  days.className = "employee-day-grid";
  for (const day of employee.dailyAttendance) {
    const card = document.createElement("article");
    card.className = `employee-day-card ${attendanceStatusClass(day.status)}`;
    const date = document.createElement("strong");
    date.textContent = `${day.weekday ? `${day.weekday} · ` : ""}${day.date || "Date unavailable"}`;
    const status = document.createElement("span");
    status.className = "employee-day-status";
    status.textContent = displayPreviewValue(day.status);
    const times = document.createElement("div");
    times.className = "employee-day-times";
    const checkIn = document.createElement("span");
    checkIn.textContent = `In ${displayPreviewValue(day.checkIn)}`;
    const checkOut = document.createElement("span");
    checkOut.textContent = `Out ${displayPreviewValue(day.checkOut)}`;
    times.append(checkIn, checkOut);
    card.append(date, status, times);
    days.append(card);
  }
  dailySection.append(days);
  container.append(dailySection);
}

function attendanceStatusClass(status) {
  const normalized = String(status ?? "").trim().toUpperCase();
  if (["P", "PRESENT", "W", "WORKED"].includes(normalized)) return "is-present";
  if (["A", "ABSENT"].includes(normalized)) return "is-absent";
  if (["L", "LEAVE", APPROVED_HALF_DAY].includes(normalized)) return "is-leave";
  if (["WO", "WEEKLY OFF"].includes(normalized)) return "is-weekly-off";
  return "is-unknown";
}

function renderEmployeeTable(container, employee) {
  const profile = createPreviewSection("Employee details", "employee-table-section");
  profile.append(createPreviewTable("Employee details", ["Field", "Value"], employeeProfileRows(employee)));
  container.append(profile);

  const summary = createPreviewSection("Monthly summary", "employee-table-section");
  summary.append(createPreviewTable("Monthly summary", ["Measure", "Value"], employeeSummaryRows(employee)));
  container.append(summary);

  const daily = createPreviewSection("Daily attendance", "employee-table-section");
  daily.append(createPreviewTable(
    "Daily attendance",
    ["Date", "Weekday", "Check-in", "Check-out", "Status"],
    employee.dailyAttendance.map((day) => [day.date, day.weekday, day.checkIn, day.checkOut, day.status]),
  ));
  container.append(daily);
}

function addWorkbookCellLocation(input, workbook, location, mirrorLocation = null) {
  const cell = workbook.worksheets[0].getCell(location.row, location.column);
  input.dataset.row = String(location.row);
  input.dataset.column = String(location.column);
  input.dataset.originalText = cell.text ?? "";
  if (mirrorLocation) {
    input.dataset.mirrorRow = String(mirrorLocation.row);
    input.dataset.mirrorColumn = String(mirrorLocation.column);
  }
}

function appendEmployeeEditField(container, workbook, labelText, value, location, mirrorLocation = null) {
  const field = document.createElement("label");
  field.className = "employee-edit-field";
  const label = document.createElement("span");
  label.textContent = labelText;
  const input = document.createElement("input");
  input.className = "employee-edit-input";
  input.type = "text";
  input.value = value == null ? "" : String(value);
  input.autocomplete = "off";
  input.setAttribute("aria-label", labelText);
  addWorkbookCellLocation(input, workbook, location, mirrorLocation);
  field.append(label, input);
  container.append(field);
  return input;
}

function appendEmployeeAttendanceInput(row, workbook, value, location, label) {
  const cell = document.createElement("td");
  const input = document.createElement("input");
  input.className = "employee-edit-input employee-attendance-input";
  input.type = "text";
  input.value = value ?? "";
  input.autocomplete = "off";
  input.setAttribute("aria-label", label);
  addWorkbookCellLocation(input, workbook, location);
  cell.append(input);
  row.append(cell);
  return input;
}

const EMPLOYEE_STATUS_OPTIONS = [
  ["", "—"],
  ["P", "Present (P)"],
  ["A", "Absent (A)"],
  ["WO", "Week Off (WO)"],
  ["PL", "Planned Leave (PL)"],
  ["SL", "Sick Leave (SL)"],
  ["CL", "Casual Leave (CL)"],
  ["WFH", "Work From Home (WFH)"],
  ["DL", "Declared Holiday (DL)"],
  [APPROVED_HALF_DAY, "Approved half day (0.5 paid leave)"],
];

function appendEmployeeStatusSelect(row, workbook, value, location, label) {
  const cell = document.createElement("td");
  const select = document.createElement("select");
  select.className = "employee-edit-input employee-attendance-input employee-status-select";
  select.setAttribute("aria-label", label);
  const currentStatus = String(value ?? "").trim();
  const normalizedStatus = currentStatus.toUpperCase();
  const options = [...EMPLOYEE_STATUS_OPTIONS];
  if (currentStatus && !options.some(([optionValue]) => optionValue === normalizedStatus)) {
    options.push([normalizedStatus, `Existing status (${currentStatus})`]);
  }
  for (const [optionValue, optionLabel] of options) {
    const option = document.createElement("option");
    option.value = optionValue;
    option.textContent = optionLabel;
    select.append(option);
  }
  select.value = normalizedStatus;
  addWorkbookCellLocation(select, workbook, location);
  cell.append(select);
  row.append(cell);
  return select;
}

function appendWeekdayOffControls(container, employee, statusInputs) {
  const controls = document.createElement("div");
  controls.className = "employee-week-off-controls";
  const weekdayLabel = document.createElement("label");
  weekdayLabel.textContent = "Weekday";
  const weekdaySelect = document.createElement("select");
  weekdaySelect.className = "employee-weekday-select";
  weekdaySelect.setAttribute("aria-label", "Select weekday to set as week off");
  const weekdays = [...new Set(employee.dailyAttendance.map((day) => day.weekday).filter(Boolean))];
  for (const weekday of weekdays) {
    const option = document.createElement("option");
    option.value = weekday;
    option.textContent = weekday;
    weekdaySelect.append(option);
  }
  weekdayLabel.append(weekdaySelect);

  const button = document.createElement("button");
  button.className = "employee-edit-button employee-week-off-button";
  button.type = "button";
  button.textContent = "Set week off";
  button.disabled = weekdays.length === 0;
  button.addEventListener("click", () => {
    const weekday = weekdaySelect.value;
    const matchingDays = statusInputs.filter((day) => day.weekday === weekday);
    for (const day of matchingDays) day.input.value = "WO";
    elements.workbookPreviewStatus.textContent =
      `Marked ${matchingDays.length} ${weekday} date${matchingDays.length === 1 ? "" : "s"} as week off. Save changes to apply.`;
  });
  controls.append(weekdayLabel, button);
  container.append(controls);
}

function appendProbationSettings(container, employee, joiningDate) {
  const section = createPreviewSection("Paid leave eligibility", "employee-table-section");
  const label = document.createElement("label");
  const employeeType = document.createElement("select");
  employeeType.add(new Option("Permanent employee", "permanent"));
  employeeType.add(new Option("Probation employee", "probation"));
  const preview = activeEmployeePreview;
  employeeType.value = preview.probationEnds[employee.personId] ? "probation" : "permanent";
  label.append("Employee type ", employeeType);
  const save = document.createElement("button");
  save.type = "button";
  save.className = "secondary-button";
  save.textContent = "Save paid leave eligibility";
  const status = document.createElement("p");
  status.setAttribute("aria-live", "polite");
  const describe = (endDate) => {
    const april = firstPaidLeaveApril(endDate);
    return april ? "Probation ends " + endDate + ". First paid-leave allowance: 1 April " + april.slice(0, 4) + "."
      : "No probation date set. The regular April allowance applies.";
  };
  status.textContent = describe(preview.probationEnds[employee.personId]);
  const showCalculatedDate = () => {
    try {
      status.textContent = describe(employeeType.value === "probation" ? probationEndFromJoiningDate(joiningDate.value.trim()) : null);
    } catch (error) {
      status.textContent = error.message;
    }
  };
  joiningDate.addEventListener("input", showCalculatedDate);
  employeeType.addEventListener("change", showCalculatedDate);
  save.addEventListener("click", async () => {
    save.disabled = true;
    try {
      const { endDate } = await requestJson("/api/hr/paid-leave-probation/" + encodeURIComponent(employee.personId), {
        method: "PUT",
        headers: { "Content-Type": "application/json", "X-CSRF-Token": csrfToken },
        body: JSON.stringify({ joiningDate: employeeType.value === "probation" ? joiningDate.value.trim() : null }),
      });
      if (endDate) preview.probationEnds[employee.personId] = endDate;
      else delete preview.probationEnds[employee.personId];
      status.textContent = "Saved. " + describe(endDate) + " Reopen the preview to refresh the balance.";
    } catch (error) {
      status.textContent = error.message;
    } finally {
      save.disabled = false;
    }
  });
  section.append(label, save, status);
  container.append(section);
}

function renderEmployeeEditForm(container, employee, workbook) {
  const profile = createPreviewSection("Editable employee details", "employee-table-section");
  const fields = document.createElement("div");
  fields.className = "employee-edit-fields";
  const id = document.createElement("div");
  id.className = "employee-edit-field employee-edit-id";
  const idLabel = document.createElement("span");
  idLabel.textContent = "Person ID";
  const idValue = document.createElement("strong");
  idValue.textContent = displayPreviewValue(employee.personId);
  id.append(idLabel, idValue);
  fields.append(id);
  appendEmployeeEditField(
    fields,
    workbook,
    "Name",
    employee.name,
    employee.cellLocations.name,
    { row: employee.cellLocations.name.mirrorRow, column: employee.cellLocations.name.mirrorColumn },
  );
  appendEmployeeEditField(fields, workbook, "Department", employee.department, employee.cellLocations.department);
  appendEmployeeEditField(fields, workbook, "Position", employee.position, employee.cellLocations.position);
  const location = employee.cellLocations.joiningDate;
  const value = workbook.worksheets[0].getCell(location.row, location.column).value;
  const joiningDate = appendEmployeeEditField(fields, workbook, "Joining date",
    value instanceof Date ? value.toISOString().slice(0, 10) : employee.joiningDate, location);
  profile.append(fields);
  container.append(profile);
  appendProbationSettings(container, employee, joiningDate);

  const summary = createPreviewSection("Calculated monthly totals", "employee-table-section");
  summary.append(createPreviewTable(
    "Calculated monthly totals",
    ["Measure", "Value"],
    employeeSummaryRows(employee),
  ));
  const leaveHelp = document.createElement("p");
  leaveHelp.className = "preview-status";
  leaveHelp.textContent = "Paid leave is calculated from April through this report month. An approved half day uses 0.5 days.";
  summary.append(leaveHelp);
  container.append(summary);

  const daily = createPreviewSection("Edit daily attendance", "employee-table-section");
  const table = document.createElement("table");
  table.className = "employee-data-table employee-edit-attendance-table";
  table.setAttribute("aria-label", "Edit daily attendance");
  const head = document.createElement("thead");
  const headerRow = document.createElement("tr");
  for (const header of ["Date", "Weekday", "Check-in", "Check-out", "Status"]) {
    const headerCell = document.createElement("th");
    headerCell.scope = "col";
    headerCell.textContent = header;
    headerRow.append(headerCell);
  }
  head.append(headerRow);
  const dayStatusInputs = [];
  const body = document.createElement("tbody");
  employee.dailyAttendance.forEach((day, index) => {
    const row = document.createElement("tr");
    const dateCell = document.createElement("td");
    dateCell.textContent = day.date || "—";
    const weekdayCell = document.createElement("td");
    weekdayCell.textContent = day.weekday || "—";
    row.append(dateCell, weekdayCell);
    const location = employee.cellLocations.daily[index];
    if (canManage) {
      appendEmployeeAttendanceInput(
        row,
        workbook,
        day.checkIn,
        { row: location.checkInRow, column: location.column },
        `${day.date} check-in`,
      );
      appendEmployeeAttendanceInput(
        row,
        workbook,
        day.checkOut,
        { row: location.checkOutRow, column: location.column },
        `${day.date} check-out`,
      );
    } else {
      row.append(createTableCell(displayPreviewValue(day.checkIn)), createTableCell(displayPreviewValue(day.checkOut)));
    }
    const statusInput = appendEmployeeStatusSelect(
      row,
      workbook,
      day.status,
      { row: location.statusRow, column: location.column },
      `${day.date} status`,
    );
    dayStatusInputs.push({ weekday: day.weekday, input: statusInput });
    body.append(row);
  });
  table.append(head, body);
  appendWeekdayOffControls(daily, employee, dayStatusInputs);
  daily.append(table);
  container.append(daily);
}

function renderActiveEmployeePreview() {
  if (!activeEmployeePreview) return;
  const employee = activeEmployeePreview.employees[activeEmployeePreview.index];
  const { editing } = activeEmployeePreview;
  activeEmployeePreview.employeeSelect.disabled = editing;
  activeEmployeePreview.formatToggle.hidden = editing;
  activeEmployeePreview.editButton.textContent = editing ? "Cancel edit" : "Edit employee";
  elements.saveWorkbookEdit.hidden = !editing;
  activeEmployeePreview.employeeSelect.setAttribute(
    "aria-label",
    `Select employee, ${activeEmployeePreview.employees.length} employees`,
  );
  activeEmployeePreview.infographicButton.setAttribute(
    "aria-pressed",
    String(activeEmployeePreview.format === "infographic"),
  );
  activeEmployeePreview.tableButton.setAttribute(
    "aria-pressed",
    String(activeEmployeePreview.format === "table"),
  );
  activeEmployeePreview.body.replaceChildren();
  if (editing) {
    renderEmployeeEditForm(activeEmployeePreview.body, employee, activeEmployeePreview.workbook);
  } else if (activeEmployeePreview.format === "table") {
    renderEmployeeTable(activeEmployeePreview.body, employee);
  } else {
    renderEmployeeInfographic(activeEmployeePreview.body, employee);
  }
}

async function previewHrEmployees({ id, filename, reportMonth, updatedAt }, button) {
  button.disabled = true;
  activeEmployeePreview = null;
  elements.saveWorkbookEdit.hidden = true;
  elements.workbookPreviewHeading.textContent = "EMPLOYEE ATTENDANCE";
  elements.workbookPreviewTitle.textContent = filename;
  elements.workbookPreviewStatus.className = "preview-status";
  elements.workbookPreviewStatus.textContent = "Loading employee attendance…";
  elements.workbookPreviewContent.replaceChildren();
  elements.workbookPreviewDialog.showModal();

  try {
    const workbook = await loadHrWorkbook(id);
    const probationEnds = await updatePaidLeaveBalances(workbook, reportMonth);
    const employees = extractDetailedReportEmployees(workbook);
    if (employees.length === 0) throw new Error("No employee attendance records were found in this report.");

    const toolbar = document.createElement("div");
    toolbar.className = "employee-preview-toolbar";
    const employeeLabel = document.createElement("label");
    employeeLabel.className = "employee-preview-select-label";
    employeeLabel.textContent = "Employee";
    const employeeSelect = document.createElement("select");
    employeeSelect.className = "employee-preview-select";
    employees.forEach((employee, index) => {
      const option = document.createElement("option");
      option.value = String(index);
      option.textContent = employee.personId
        ? `${employee.name} · ${employee.personId}`
        : employee.name;
      employeeSelect.append(option);
    });
    employeeLabel.append(employeeSelect);

    const formatToggle = document.createElement("div");
    formatToggle.className = "employee-preview-format";
    formatToggle.setAttribute("role", "group");
    formatToggle.setAttribute("aria-label", "Employee preview format");
    const infographicButton = document.createElement("button");
    infographicButton.className = "employee-preview-mode-button";
    infographicButton.type = "button";
    infographicButton.textContent = "Infographic";
    const tableButton = document.createElement("button");
    tableButton.className = "employee-preview-mode-button";
    tableButton.type = "button";
    tableButton.textContent = "Table";
    formatToggle.append(infographicButton, tableButton);
    const editButton = document.createElement("button");
    editButton.className = "employee-edit-button";
    editButton.type = "button";
    editButton.textContent = "Edit employee";

    const body = document.createElement("div");
    body.className = "employee-preview-body";
    elements.workbookPreviewContent.replaceChildren(toolbar);
    toolbar.append(employeeLabel, formatToggle);
    toolbar.append(editButton);
    elements.workbookPreviewContent.append(body);
    activeEmployeePreview = {
      id,
      updatedAt,
      reportMonth,
      probationEnds,
      filename,
      workbook,
      employees,
      index: 0,
      format: "infographic",
      editing: false,
      employeeSelect,
      formatToggle,
      infographicButton,
      tableButton,
      editButton,
      body,
    };
    employeeSelect.addEventListener("change", () => {
      activeEmployeePreview.index = Number(employeeSelect.value);
      renderActiveEmployeePreview();
    });
    infographicButton.addEventListener("click", () => {
      activeEmployeePreview.format = "infographic";
      renderActiveEmployeePreview();
    });
    tableButton.addEventListener("click", () => {
      activeEmployeePreview.format = "table";
      renderActiveEmployeePreview();
    });
    editButton.addEventListener("click", () => {
      if (!activeEmployeePreview) return;
      activeEmployeePreview.editing = !activeEmployeePreview.editing;
      elements.workbookPreviewStatus.textContent = activeEmployeePreview.editing
        ? "Edit the employee details or daily records, then save to recalculate attendance totals."
        : "Employee changes were not applied. Preview is unchanged.";
      renderActiveEmployeePreview();
    });
    elements.workbookPreviewStatus.textContent =
      `${employees.length} employees found. Choose an employee and display format.`;
    renderActiveEmployeePreview();
  } catch (error) {
    activeEmployeePreview = null;
    elements.workbookPreviewStatus.classList.add("message-error");
    elements.workbookPreviewStatus.textContent =
      error instanceof Error ? error.message : "Employee attendance could not be loaded.";
  } finally {
    button.disabled = false;
  }
}

function editedExcelTime(value, address) {
  const match = value.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(am|pm)?$/i);
  if (!match) throw new Error(`Enter a valid time in cell ${address}.`);
  let hours = Number(match[1]);
  const minutes = Number(match[2]);
  const seconds = Number(match[3] ?? 0);
  const meridiem = match[4]?.toLowerCase();
  if (minutes > 59 || seconds > 59) throw new Error(`Enter a valid time in cell ${address}.`);
  if (meridiem) {
    if (hours < 1 || hours > 12) throw new Error(`Enter a valid time in cell ${address}.`);
    hours = (hours % 12) + (meridiem === "pm" ? 12 : 0);
  } else if (hours > 23) {
    throw new Error(`Enter a valid time in cell ${address}.`);
  }
  return (hours * 3600 + minutes * 60 + seconds) / 86400;
}

function editedCellValue(originalValue, text, address, numberFormat = "") {
  const value = text.trim();
  if (!value) return null;
  if (typeof originalValue === "number") {
    if (originalValue >= 0 && originalValue < 1 && /h/i.test(numberFormat)) {
      return editedExcelTime(value, address);
    }
    if (originalValue >= 1 && /[dyh]/i.test(numberFormat)) {
      const date = new Date(value);
      if (Number.isNaN(date.getTime())) throw new Error(`Enter a valid date and time in cell ${address}.`);
      return (date.getTime() - Date.UTC(1899, 11, 30)) / 86400000;
    }
    const number = Number(value.replace(/,/g, ""));
    if (!Number.isFinite(number)) throw new Error(`Enter a valid number in cell ${address}.`);
    return number;
  }
  if (originalValue instanceof Date) {
    if (excelClockDateSeconds(originalValue) !== null) return editedExcelTime(value, address);
    const date = new Date(value);
    if (Number.isNaN(date.getTime())) throw new Error(`Enter a valid date in cell ${address}.`);
    return date;
  }
  return value;
}

async function saveWorkbookEdits() {
  if (!activeEmployeePreview?.editing || !csrfToken) return;
  elements.saveWorkbookEdit.disabled = true;
  elements.workbookPreviewStatus.className = "preview-status";
  elements.workbookPreviewStatus.textContent =
    "Checking annual paid-leave limits, recalculating totals, and saving…";
  try {
    const { workbook, id: workbookId } = activeEmployeePreview;
    const cells = elements.workbookPreviewContent.querySelectorAll("[data-row][data-column]");
    const changes = [];
    for (const cell of cells) {
      const text = cell instanceof HTMLInputElement || cell instanceof HTMLSelectElement
        ? cell.value
        : cell.textContent ?? "";
      if (text === cell.dataset.originalText) continue;
      const row = Number(cell.dataset.row);
      const column = Number(cell.dataset.column);
      if (!canManage) {
        changes.push({ row, column, text });
        continue;
      }
      const workbookCell = workbook.worksheets[0].getCell(row, column);
      const editedValue = editedCellValue(workbookCell.value, text, workbookCell.address, workbookCell.numFmt);
      workbookCell.value = editedValue;
      if (cell.dataset.mirrorRow && cell.dataset.mirrorColumn) {
        const mirrorCell = workbook.worksheets[0].getCell(
          Number(cell.dataset.mirrorRow),
          Number(cell.dataset.mirrorColumn),
        );
        mirrorCell.value = editedCellValue(mirrorCell.value, text, mirrorCell.address, mirrorCell.numFmt);
      }
    }
    if (canManage) {
      recalculateWorkingDayTotals(workbook);
      await updatePaidLeaveBalances(workbook, activeEmployeePreview.reportMonth, { validate: true });
      const buffer = await workbook.xlsx.writeBuffer();
      await requestJson(`/api/hr/workbooks/${encodeURIComponent(workbookId)}`, {
        method: "PUT",
        headers: {
          "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          "X-CSRF-Token": csrfToken,
        },
        body: new Blob([buffer], {
          type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        }),
      });
    } else {
      await requestJson(`/api/hr/workbooks/${encodeURIComponent(workbookId)}/employee-edits`, postOptionsForMain({
        personId: activeEmployeePreview.employees[activeEmployeePreview.index].personId,
        updatedAt: activeEmployeePreview.updatedAt ?? null,
        changes,
      }));
    }
    const title = elements.workbookPreviewTitle.textContent;
    activeEmployeePreview = null;
    elements.workbookPreviewDialog.close();
    await refreshHrWorkbookList();
    if (elements.hrWorkbooksError.hidden) setMessage(elements.hrWorkbooksSuccess, `${title} was updated.`);
  } catch (error) {
    elements.workbookPreviewStatus.classList.add("message-error");
    elements.workbookPreviewStatus.textContent =
      error instanceof Error ? error.message : "The report edits could not be saved.";
  } finally {
    elements.saveWorkbookEdit.disabled = false;
  }
}

async function updatePaidLeaveBalances(workbook, reportMonth, { validate = false } = {}) {
  const [records, closingBalances, probationEnds] = await Promise.all([
    requestJson("/api/hr/workbooks"),
    requestJson("/api/hr/paid-leave-closing-balances"),
    requestJson("/api/hr/paid-leave-probation"),
  ]);
  return applyWorkbookPaidLeaveBalances(workbook, reportMonth, {
    records, closingBalances, probationEnds, loadWorkbook: loadHrWorkbook, validate,
  });
}

function downloadWorkbook(blob, filename) {
  const downloadUrl = URL.createObjectURL(blob);
  const downloadLink = document.createElement("a");
  downloadLink.href = downloadUrl;
  downloadLink.download = filename;
  document.body.append(downloadLink);
  downloadLink.click();
  downloadLink.remove();
  setTimeout(() => URL.revokeObjectURL(downloadUrl), 1000);
}

async function createSimplifiedReport(record, button) {
  button.disabled = true;
  elements.hrWorkbooksError.hidden = true;
  elements.hrWorkbooksSuccess.hidden = true;
  try {
    const detailedWorkbook = await loadHrWorkbook(record.id);
    await updatePaidLeaveBalances(detailedWorkbook, record.reportMonth);
    const employees = extractDetailedReportEmployees(detailedWorkbook);
    const templateResponse = await fetch("/simplified-report-template.xlsx");
    if (!templateResponse.ok) {
      throw new Error("The simplified-report template could not be loaded. Refresh the page and try again.");
    }
    const ExcelJS = await getExcelJS();
    const templateWorkbook = new ExcelJS.Workbook();
    await templateWorkbook.xlsx.load(await templateResponse.arrayBuffer());
    const outputWorkbook = fillSimplifiedReportTemplate(templateWorkbook, employees);
    const buffer = await outputWorkbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
    const savedWorkbook = await requestJson(`/api/hr/workbooks/${encodeURIComponent(record.id)}/simplified`, {
      method: "POST",
      headers: {
        "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "X-CSRF-Token": csrfToken ?? "",
        "X-Employee-Count": String(employees.length),
      },
      body: blob,
    });
    downloadWorkbook(blob, savedWorkbook.filename);
    await refreshHrWorkbookList();
    if (elements.hrWorkbooksError.hidden) {
      setMessage(elements.hrWorkbooksSuccess, `${savedWorkbook.filename} was created as a separate draft.`);
    }
  } catch (error) {
    setMessage(elements.hrWorkbooksError, error instanceof Error ? error.message : "The simplified report could not be created.");
  } finally {
    button.disabled = false;
  }
}

async function syncWfhAttendance(record, button) {
  button.disabled = true;
  elements.hrWorkbooksError.hidden = true;
  setMessage(elements.hrWorkbooksSuccess, "Syncing saved WFH records for " + record.reportMonth + "…");
  try {
    const url = "/api/hr/workbooks/" + encodeURIComponent(record.id);
    const summary = await requestJson(url + "/sync-wfh", postOptionsForMain({ updatedAt: record.updatedAt }));
    await refreshHrWorkbookList();
    setMessage(elements.hrWorkbooksSuccess,
      summary.matchedCount === 0 ? "No saved WFH records for " + record.reportMonth + "." :
        summary.applied + " WFH entries added, " + summary.formatted + " reformatted, " +
        summary.alreadySynced + " already current, and " + summary.conflictCount + " skipped. " +
        "Use Create simplified to generate the report from this detailed workbook.");
  } catch (error) {
    elements.hrWorkbooksSuccess.hidden = true;
    setMessage(elements.hrWorkbooksError, error instanceof Error ? error.message : "WFH synchronization could not be saved.");
  } finally {
    button.disabled = false;
  }
}

function postOptionsForMain(payload) {
  return {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      "X-CSRF-Token": csrfToken ?? "",
    },
    body: JSON.stringify(payload),
  };
}

async function deleteHrWorkbook(id, filename, button) {
  const confirmed = window.confirm(
    `Delete ${filename}? This permanently removes it from HR storage and, if published, the admin's report list.`,
  );
  if (!confirmed) return;

  button.disabled = true;
  elements.hrWorkbooksError.hidden = true;
  elements.hrWorkbooksSuccess.hidden = true;
  try {
    await requestJson(`/api/hr/workbooks/${encodeURIComponent(id)}`, {
      method: "DELETE",
      headers: { "X-CSRF-Token": csrfToken ?? "" },
    });
    await refreshHrWorkbookList();
    if (elements.hrWorkbooksError.hidden) {
      setMessage(elements.hrWorkbooksSuccess, `${filename} was deleted.`);
    }
  } catch (error) {
    setMessage(elements.hrWorkbooksError, error instanceof Error ? error.message : "The report could not be deleted.");
    button.disabled = false;
  }
}

async function initialize() {
  try {
    const session = await requestJson("/api/session");
    if (session.authenticated) await showDashboard(session);
    else showLogin(session.setupRequired);
  } catch (error) {
    showLogin(false);
    setMessage(elements.loginError, error instanceof Error ? error.message : "The sign-in service is unavailable.");
  }
}

async function submitLogin(event) {
  event.preventDefault();
  elements.loginError.hidden = true;
  elements.setupNote.hidden = true;
  elements.loginButton.disabled = true;
  elements.loginButton.querySelector("span").textContent = "Signing in…";

  try {
    const session = await requestJson("/api/login", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        username: elements.username.value,
        password: elements.password.value,
        rememberMe: elements.rememberMe.checked,
      }),
    });
    elements.password.value = "";
    await showDashboard(session);
  } catch (error) {
    const message = error instanceof Error ? error.message : "Sign-in failed.";
    setMessage(elements.loginError, message);
    elements.setupNote.hidden = !message.includes("not been set up");
  } finally {
    elements.loginButton.disabled = false;
    elements.loginButton.querySelector("span").textContent = "Sign in";
  }
}

async function signOut() {
  elements.logoutButton.disabled = true;
  try {
    await requestJson("/api/logout", {
      method: "POST",
      headers: { "X-CSRF-Token": csrfToken ?? "" },
    });
    elements.loginForm.reset();
    showLogin(false);
    elements.loginError.hidden = true;
    clearUploadMessages();
    elements.adminError.hidden = true;
    resetSelection();
  } catch (error) {
    const target = elements.adminView.hidden ? elements.errorMessage : elements.adminError;
    setMessage(target, error instanceof Error ? error.message : "Sign out failed. Try again.");
  } finally {
    elements.logoutButton.disabled = false;
  }
}

function resetSelection() {
  selectedFile = null;
  attendanceData = null;
  selectedEmployeeIds = new Set();
  employeeSchedules = new Map();
  elements.rawInput.value = "";
  elements.fileSummary.hidden = true;
  elements.employeeSelection.hidden = true;
  elements.editEmployeeSelection.hidden = true;
  elements.employeeList.replaceChildren();
  elements.employeeSearch.value = "";
  elements.employeeSelectAll.checked = false;
  elements.employeeSelectAll.indeterminate = false;
  setEmployeeScheduleStatus("");
  elements.generateButton.disabled = true;
  elements.dropZone.classList.remove("has-file");
  setDefaultDropText();
  clearUploadMessages();
}

function employeeSelectionKey(employee) {
  return String(employee.personId ?? employee.metadata?.personId ?? "").trim();
}

function employeeSelectionLabel(employee) {
  const name = String(employee.metadata?.name ?? "").trim();
  const personId = employeeSelectionKey(employee);
  return name ? `${name} (${personId})` : personId;
}

function updateEmployeeSelectionControls() {
  const total = attendanceData?.employees.length ?? 0;
  const selectedCount = selectedEmployeeIds.size;
  elements.employeeSelectionCount.textContent = `${selectedCount} selected`;
  elements.employeeSelectAll.checked = total > 0 && selectedCount === total;
  elements.employeeSelectAll.indeterminate = selectedCount > 0 && selectedCount < total;
  elements.generateButton.disabled = selectedCount === 0;
  elements.generateButton.querySelector("span").textContent =
    selectedCount === total ? "Generate workbook" : `Generate workbook (${selectedCount})`;
}

function setEmployeeScheduleStatus(message, isError = false) {
  elements.employeeScheduleStatus.textContent = message;
  elements.employeeScheduleStatus.hidden = !message;
  elements.employeeScheduleStatus.classList.toggle("is-error", isError);
}

function saveEmployeeSchedule(personId, schedule) {
  const snapshot = {
    fixedCheckIn: schedule.fixedCheckIn,
    weekOffDays: [...schedule.weekOffDays],
  };
  const previous = employeeScheduleSaveQueues.get(personId) ?? Promise.resolve();
  const next = previous.catch(() => {}).then(() => requestJson("/api/hr/employee-schedules", {
    method: "PUT",
    headers: {
      "Content-Type": "application/json",
      "X-CSRF-Token": csrfToken ?? "",
    },
    body: JSON.stringify({ personId, ...snapshot }),
  }));
  employeeScheduleSaveQueues.set(personId, next);
  next.then(
    () => {
      if (employeeScheduleSaveQueues.get(personId) === next) employeeScheduleSaveQueues.delete(personId);
    },
    () => {
      if (employeeScheduleSaveQueues.get(personId) === next) employeeScheduleSaveQueues.delete(personId);
    },
  );
  return next;
}

function renderEmployeeSelection() {
  if (!attendanceData) return;
  const search = elements.employeeSearch.value.trim().toLowerCase();
  const visibleEmployees = attendanceData.employees.filter((employee) => {
    if (!search) return true;
    return employeeSelectionLabel(employee).toLowerCase().includes(search);
  });

  const fragment = document.createDocumentFragment();
  visibleEmployees.forEach((employee) => {
    const key = employeeSelectionKey(employee);
    const schedule = employeeSchedules.get(key) ?? { fixedCheckIn: "10:00", weekOffDays: [] };
    const card = document.createElement("div");
    card.className = "employee-option-card";

    const selectionRow = document.createElement("label");
    selectionRow.className = "employee-option";
    const checkbox = document.createElement("input");
    checkbox.type = "checkbox";
    checkbox.value = key;
    checkbox.checked = selectedEmployeeIds.has(key);
    checkbox.addEventListener("change", () => {
      if (checkbox.checked) selectedEmployeeIds.add(key);
      else selectedEmployeeIds.delete(key);
      updateEmployeeSelectionControls();
    });
    const text = document.createElement("span");
    text.textContent = employeeSelectionLabel(employee);
    selectionRow.append(checkbox, text);

    const shiftRow = document.createElement("label");
    shiftRow.className = "employee-shift-row";
    const shiftLabel = document.createElement("span");
    shiftLabel.className = "visually-hidden";
    shiftLabel.textContent = "Shift check-in";
    const shiftInput = document.createElement("input");
    shiftInput.type = "time";
    shiftInput.value = schedule.fixedCheckIn;
    shiftInput.addEventListener("change", () => {
      schedule.fixedCheckIn = shiftInput.value || "10:00";
      employeeSchedules.set(key, schedule);
      setEmployeeScheduleStatus(`Saving ${employeeSelectionLabel(employee)}'s schedule…`);
      saveEmployeeSchedule(key, schedule).then(
        () => setEmployeeScheduleStatus(`${employeeSelectionLabel(employee)}'s schedule is saved for future months.`),
        (error) => setEmployeeScheduleStatus(
          error instanceof Error ? error.message : "The employee schedule could not be saved.",
          true,
        ),
      );
    });
    shiftRow.append(shiftLabel, shiftInput);

    const weekOffRow = document.createElement("div");
    weekOffRow.className = "employee-weekoffs";
    const weekOffLabel = document.createElement("span");
    weekOffLabel.className = "visually-hidden";
    weekOffLabel.textContent = "Week off";
    weekOffRow.append(weekOffLabel);

    [
      ["1", "Mon"], ["2", "Tue"], ["3", "Wed"], ["4", "Thu"],
      ["5", "Fri"], ["6", "Sat"], ["0", "Sun"],
    ].forEach(([day, label]) => {
      const dayLabel = document.createElement("label");
      dayLabel.className = "employee-weekoff-day";
      const dayCheckbox = document.createElement("input");
      dayCheckbox.type = "checkbox";
      dayCheckbox.checked = schedule.weekOffDays.includes(day);
      dayCheckbox.addEventListener("change", () => {
        const weekOffDays = new Set(schedule.weekOffDays);
        if (dayCheckbox.checked) weekOffDays.add(day);
        else weekOffDays.delete(day);
        schedule.weekOffDays = [...weekOffDays];
        employeeSchedules.set(key, schedule);
        setEmployeeScheduleStatus(`Saving ${employeeSelectionLabel(employee)}'s schedule…`);
        saveEmployeeSchedule(key, schedule).then(
          () => setEmployeeScheduleStatus(`${employeeSelectionLabel(employee)}'s schedule is saved for future months.`),
          (error) => setEmployeeScheduleStatus(
            error instanceof Error ? error.message : "The employee schedule could not be saved.",
            true,
          ),
        );
      });
      dayLabel.append(dayCheckbox, document.createTextNode(label));
      weekOffRow.append(dayLabel);
    });

    card.append(selectionRow, shiftRow, weekOffRow);
    fragment.append(card);
  });
  elements.employeeList.replaceChildren(fragment);
  updateEmployeeSelectionControls();
}

async function loadSource(file) {
  resetSelection();
  if (!file) return;
  if (!file.name.toLowerCase().endsWith(".xlsx")) {
    setMessage(elements.errorMessage, "Please choose an Excel workbook in .xlsx format.");
    return;
  }
  selectedFile = file;
  elements.dropZone.classList.add("is-loading");
  elements.dropZone.querySelector(".drop-primary").textContent = "Reading your workbook…";

  try {
    const ExcelJS = await getExcelJS();
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(await file.arrayBuffer());
    const parsedAttendanceData = extractAttendanceData(workbook);
    let savedSchedules;
    try {
      const [schedules, retiredIds] = await Promise.all([
        requestJson("/api/hr/employee-schedules"),
        requestJson("/api/hr/retired-employee-ids"),
      ]);
      savedSchedules = schedules;
      const retired = new Set(retiredIds);
      parsedAttendanceData.employees = parsedAttendanceData.employees.filter((employee) => !retired.has(employeeSelectionKey(employee)));
    } catch (error) {
      throw new Error(
        `Could not load saved employee schedules: ${error instanceof Error ? error.message : "Please try again."}`,
      );
    }
    if (!parsedAttendanceData.employees.length) throw new Error("The workbook has no current employees to include.");
    attendanceData = parsedAttendanceData;
    selectedEmployeeIds = new Set(attendanceData.employees.map(employeeSelectionKey).filter(Boolean));
    employeeSchedules = new Map(
      attendanceData.employees.map((employee) => [
        employeeSelectionKey(employee),
        savedSchedules[employeeSelectionKey(employee)] ?? { fixedCheckIn: "10:00", weekOffDays: [] },
      ]),
    );
    setEmployeeScheduleStatus("");
    elements.fileName.textContent = file.name;
    elements.fileDetails.textContent =
      `${attendanceData.employees.length} employees · ${attendanceData.days.length} days · ${attendanceData.period.fileMonth}`;
    elements.fileSummary.hidden = false;
    elements.employeeSelection.hidden = false;
    elements.employeeSearch.value = "";
    renderEmployeeSelection();
    updateEmployeeSelectionControls();
    elements.dropZone.classList.add("has-file");
    elements.dropZone.querySelector(".drop-primary").textContent = "Workbook ready";
    elements.dropZone.querySelector(".drop-secondary").textContent = "Select another file to replace it";
    setMessage(elements.successMessage, "Attendance records found and checked. Your template is ready to generate.");
  } catch (error) {
    selectedFile = null;
    attendanceData = null;
    setDefaultDropText();
    setMessage(elements.errorMessage, error instanceof Error ? error.message : "The workbook could not be read.");
  } finally {
    elements.dropZone.classList.remove("is-loading");
  }
}

async function generateWorkbook() {
  if (!selectedFile || !attendanceData) {
    setMessage(elements.errorMessage, "Choose a valid raw attendance workbook before generating the output.");
    return;
  }
  if (!csrfToken) {
    setMessage(elements.errorMessage, "Your session has expired. Sign in again before generating the workbook.");
    return;
  }

  clearUploadMessages();
  const selectedEmployees = attendanceData.employees.filter((employee) =>
    selectedEmployeeIds.has(employeeSelectionKey(employee)),
  ).map((employee) => {
    const schedule = employeeSchedules.get(employeeSelectionKey(employee)) ?? {
      fixedCheckIn: "10:00",
      weekOffDays: [],
    };
    return {
      ...employee,
      fixedCheckIn: schedule.fixedCheckIn,
      weekOffDays: schedule.weekOffDays,
    };
  });
  if (selectedEmployees.length === 0) {
    setMessage(elements.errorMessage, "Select at least one employee before generating the workbook.");
    elements.generateButton.disabled = false;
    return;
  }
  try {
    await Promise.all(selectedEmployees.map((employee) =>
      saveEmployeeSchedule(employeeSelectionKey(employee), employeeSchedules.get(employeeSelectionKey(employee))),
    ));
  } catch (error) {
    setMessage(
      elements.errorMessage,
      error instanceof Error ? `Employee schedules could not be saved: ${error.message}` : "Employee schedules could not be saved.",
    );
    return;
  }
  const selectedAttendanceData = {
    ...attendanceData,
    employees: selectedEmployees,
  };
  elements.generateButton.disabled = true;
  elements.generateButton.classList.add("is-busy");
  elements.generateButton.querySelector("span").textContent = "Generating…";
  try {
    const response = await fetch("/attendance-template.xlsx");
    if (!response.ok) throw new Error("The attendance sheet template could not be loaded. Refresh the page and try again.");
    const ExcelJS = await getExcelJS();
    const templateWorkbook = new ExcelJS.Workbook();
    await templateWorkbook.xlsx.load(await response.arrayBuffer());
    const outputWorkbook = fillAttendanceTemplate(templateWorkbook, selectedAttendanceData);
    await updatePaidLeaveBalances(outputWorkbook, selectedAttendanceData.period.fileMonth);
    const buffer = await outputWorkbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
    const savedWorkbook = await requestJson("/api/workbooks", {
      method: "POST",
      headers: {
        "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "X-CSRF-Token": csrfToken,
        "X-Report-Month": selectedAttendanceData.period.fileMonth,
        "X-Employee-Count": String(selectedAttendanceData.employees.length),
      },
      body: blob,
    });

    downloadWorkbook(blob, savedWorkbook.filename);
    await Promise.all([refreshHrWorkbookList(), refreshWfhRoster()]);
    if (savedWorkbook.rosterWarning) setMessage(elements.errorMessage, savedWorkbook.rosterWarning);
    elements.employeeSelection.hidden = true;
    elements.editEmployeeSelection.hidden = false;
    setMessage(
      elements.successMessage,
      `Detailed report generated for ${selectedEmployees.length} selected employee${selectedEmployees.length === 1 ? "" : "s"} and saved to your HR-only reports.`,
    );
  } catch (error) {
    setMessage(elements.errorMessage, error instanceof Error ? error.message : "The output workbook could not be generated.");
  } finally {
    elements.generateButton.disabled = false;
    elements.generateButton.classList.remove("is-busy");
    elements.generateButton.querySelector("span").textContent = "Generate workbook";
  }
}

function promptForFile() {
  elements.rawInput.value = "";
  elements.rawInput.click();
}

elements.loginForm.addEventListener("submit", submitLogin);
elements.logoutButton.addEventListener("click", signOut);
elements.dropZone.addEventListener("click", promptForFile);
elements.rawInput.addEventListener("change", (event) => loadSource(event.target.files?.[0]));
elements.changeFile.addEventListener("click", promptForFile);
elements.editEmployeeSelection.addEventListener("click", () => {
  elements.employeeSelection.hidden = false;
  elements.editEmployeeSelection.hidden = true;
});
elements.generateButton.addEventListener("click", generateWorkbook);
elements.employeeSearch.addEventListener("input", renderEmployeeSelection);
elements.employeeSelectAll.addEventListener("change", () => {
  if (!attendanceData) return;
  if (elements.employeeSelectAll.checked) {
    selectedEmployeeIds = new Set(attendanceData.employees.map(employeeSelectionKey).filter(Boolean));
  } else {
    selectedEmployeeIds.clear();
  }
  renderEmployeeSelection();
});
elements.employeeClearSelection.addEventListener("click", () => {
  selectedEmployeeIds.clear();
  renderEmployeeSelection();
});
elements.refreshHrWorkbooks.addEventListener("click", refreshHrWorkbookList);
elements.refreshWorkbooks.addEventListener("click", refreshWorkbookList);
elements.saveWorkbookEdit.addEventListener("click", saveWorkbookEdits);
elements.closeWorkbookPreview.addEventListener("click", () => {
  activeEmployeePreview = null;
  elements.saveWorkbookEdit.hidden = true;
  elements.workbookPreviewDialog.close();
});
elements.workbookPreviewDialog.addEventListener("close", () => {
  activeEmployeePreview = null;
  elements.saveWorkbookEdit.hidden = true;
});
elements.workbookPreviewDialog.addEventListener("click", (event) => {
  if (event.target === elements.workbookPreviewDialog) {
    activeEmployeePreview = null;
    elements.saveWorkbookEdit.hidden = true;
    elements.workbookPreviewDialog.close();
  }
});
elements.dropZone.addEventListener("dragover", (event) => {
  event.preventDefault();
  elements.dropZone.classList.add("is-dragging");
});
elements.dropZone.addEventListener("dragleave", () => elements.dropZone.classList.remove("is-dragging"));
elements.dropZone.addEventListener("drop", (event) => {
  event.preventDefault();
  elements.dropZone.classList.remove("is-dragging");
  loadSource(event.dataTransfer?.files?.[0]);
});

initializeTheme();
initialize();
