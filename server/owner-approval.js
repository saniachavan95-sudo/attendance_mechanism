import { AsyncLocalStorage } from "node:async_hooks";
import { randomUUID, createHash } from "node:crypto";
import { promises as fs } from "node:fs";
import path from "node:path";
import { isDeepStrictEqual as equal } from "node:util";

export const reviewWorkspace = new AsyncLocalStorage();

const files = new Map([
  ["employee-mapping.json", ["personId", "Employee profile"]],
  ["employee-schedules.json", ["", "Employee schedule"]],
  ["retired-employee-ids.json", ["value", "Employee roster"]],
  ["paid-leave-probation.json", ["", "Probation"]],
  ["paid-leave-closing-balances.json", ["personId", "Paid leave"]],
  ["registered-meet-emails.json", ["personId", "Meet email"]],
  ["camera-receiver-logins.json", ["", "Camera login"]],
  ["camera-team.json", ["personId", "Camera enrollment"]],
  ["wfh-attendance.json", ["attendance", "WFH attendance"]],
  ["workbooks.json", ["id", "Report"]],
  ["wfh-settings.json", ["", "Attendance settings"]],
  ["wfh-sync-history.json", ["id", "WFH sync history"]],
  ["meet-link-reset.json", ["", "Meet links"]],
  [".env.daymark-meet.json", ["", "Google Meet setup"]],
]);

export function reviewedFile(directory, filename) {
  const workspace = reviewWorkspace.getStore();
  return path.join(workspace && (files.has(filename) || filename === "workbooks") ? workspace : directory, filename);
}

async function read(file) {
  try { return await fs.readFile(file); }
  catch (error) { if (error.code === "ENOENT") return null; throw error; }
}

async function write(file, data) {
  if (data === null) {
    await fs.rm(file, { force: true });
    return;
  }
  const temp = file + "." + randomUUID() + ".tmp";
  try {
    await fs.writeFile(temp, data, { flag: "wx", mode: 0o600 });
    await fs.rename(temp, file);
  } finally {
    await fs.rm(temp, { force: true });
  }
}

const json = (value) => JSON.stringify(value, null, 2) + "\n";
const blank = [false, null];
const present = (value) => [true, value];
const boxed = (record, key) => Object.hasOwn(record, key) ? present(record[key]) : blank;
const isObject = (value) => value && typeof value === "object" && !Array.isArray(value);
const version = (value) => createHash("sha256").update(JSON.stringify(value)).digest("hex");
const workbookName = /^[a-f0-9-]{36}\.xlsx$/i;

function unpack(buffer, key) {
  const value = buffer ? JSON.parse(buffer) : key ? [] : {};
  if (!key) return new Map(Object.entries(value));
  return new Map(value.map((row) => {
    const index = key === "attendance" ? [row.personId, row.attendanceDate, row.source === "MOCK_SIMULATED" ? "sample" : ""].filter(Boolean).join(" / ")
      : key === "value" ? row : row[key];
    return [String(index), row];
  }));
}

function rows(buffer, filename) {
  return unpack(buffer, files.get(filename)[0]);
}

function encode(values, filename) {
  return json(files.get(filename)[0] ? [...values.values()] : Object.fromEntries(values));
}

function compareRows(before, after, filename) {
  const left = rows(before, filename);
  const right = rows(after, filename);
  return [...new Set([...left.keys(), ...right.keys()])].flatMap((key) => {
    const old = left.has(key) ? present(left.get(key)) : blank;
    const current = right.has(key) ? present(right.get(key)) : blank;
    if (equal(old, current)) return [];
    if (["workbooks.json", ".env.daymark-meet.json", "camera-team.json"].includes(filename) ||
        !old[0] || !current[0] || !isObject(old[1]) || !isObject(current[1])) {
      return [{ filename, key, field: null, before: old, after: current }];
    }
    return [...new Set([...Object.keys(old[1]), ...Object.keys(current[1])])].flatMap((field) => {
      const before = boxed(old[1], field);
      const after = boxed(current[1], field);
      return equal(before, after) ? [] : [{ filename, key, field, before, after }];
    });
  });
}

function readValue(values, patch) {
  if (!values.has(patch.key)) return blank;
  const row = values.get(patch.key);
  return patch.field === null ? present(row) : boxed(row, patch.field);
}

function updateValue(values, patch) {
  const [exists, value] = patch.after;
  if (patch.field === null) {
    if (exists) values.set(patch.key, value);
    else values.delete(patch.key);
    return;
  }
  const row = { ...values.get(patch.key) };
  if (exists) Object.defineProperty(row, patch.field, { value, enumerable: true, configurable: true, writable: true });
  else delete row[patch.field];
  values.set(patch.key, row);
}

function publicValue(patch, value) {
  if (!value[0]) return "No value";
  if (patch.binary) return "Workbook file";
  if (["camera-team.json", ".env.daymark-meet.json"].includes(patch.filename)) return "Private configuration";
  return value[1];
}

function reportKey(patch) {
  if (patch.binary) return path.basename(patch.filename, ".xlsx");
  if (patch.filename === "workbooks.json") return patch.key;
  return null;
}

function sameTarget(a, b) {
  return Boolean(reportKey(a) && reportKey(a) === reportKey(b)) ||
    (a.filename === b.filename && a.key === b.key &&
      (a.field === b.field || a.field === null || b.field === null) &&
      !(a.field === "updatedAt" && b.field === "updatedAt"));
}

function isProfileTimestamp(patch) {
  return patch.filename === "employee-mapping.json" && patch.field === "updatedAt";
}

function removeTimestampOnlyPatches(patches) {
  const editedProfiles = new Set(patches
    .filter((patch) => patch.filename === "employee-mapping.json" && !isProfileTimestamp(patch))
    .map((patch) => patch.key));
  return patches.filter((patch) => !isProfileTimestamp(patch) || editedProfiles.has(patch.key));
}

export function createApprovalReview(directory) {
  const queueFile = path.join(directory, "owner-review.json");
  const transactionFile = path.join(directory, "owner-review-transaction.json");
  const hrActivityFile = path.join(directory, "hr-activity.json");
  let requests = Promise.resolve();
  function lock(operation) {
    const result = requests.then(operation);
    requests = result.catch(() => {});
    return result;
  }
  const pending = async () => JSON.parse((await read(queueFile)) ?? "[]")
    .map((change) => ({ ...change, patches: removeTimestampOnlyPatches(change.patches) }))
    .filter(({ patches }) => patches.length > 0);
  const filepath = (root, filename) => path.join(root, filename);

  async function recovery() {
    const data = await read(transactionFile);
    if (!data) return;
    const transaction = JSON.parse(data);
    for (const [filename, value] of transaction.files) {
      await write(filepath(directory, filename), value === null ? null : Buffer.from(value, "base64"));
    }
    await write(queueFile, json(transaction.queue));
    await fs.rm(transactionFile);
  }

  async function materialize() {
    const workspace = await fs.mkdtemp(path.join(directory, ".owner-review-"));
    try {
      const queue = await pending();
      const bookDir = path.join(workspace, "workbooks");
      await fs.mkdir(bookDir);
      for (const name of await fs.readdir(path.join(directory, "workbooks"))) {
        if (!workbookName.test(name)) continue;
        const source = path.join(directory, "workbooks", name);
        const target = path.join(bookDir, name);
        await fs.link(source, target).catch(() => fs.copyFile(source, target));
      }
      for (const filename of files.keys()) {
        const shared = await read(filepath(directory, filename));
        const patches = queue.flatMap(({ patches }) => patches.filter((patch) => patch.filename === filename));
        if (!patches.length) {
          if (shared) await write(filepath(workspace, filename), shared);
          continue;
        }
        const values = rows(shared, filename);
        for (const patch of patches) {
          if (patch.field !== null && !values.has(patch.key) && patch.rowBefore) {
            values.set(patch.key, patch.rowBefore);
          }
          updateValue(values, patch);
        }
        await write(filepath(workspace, filename), encode(values, filename));
      }
      for (const { patches } of queue) for (const patch of patches) {
        if (patch.binary) {
          const file = filepath(workspace, patch.filename);
          await write(file, patch.after[0] ? Buffer.from(patch.after[1], "base64") : null);
        }
      }
      return { workspace, queue };
    } catch (error) {
      await fs.rm(workspace, { recursive: true, force: true });
      throw error;
    }
  }

  async function capture(workspace, includeBooks) {
    const data = new Map();
    for (const filename of files.keys()) data.set(filename, await read(filepath(workspace, filename)));
    const books = new Map();
    for (const name of includeBooks ? await fs.readdir(path.join(workspace, "workbooks")) : []) {
      if (!workbookName.test(name)) continue;
      const file = path.join(workspace, "workbooks", name);
      books.set("workbooks/" + name, await fs.readFile(file));
    }
    return { data, books };
  }

  async function captureChanges(workspace, before, includeBooks) {
    const after = await capture(workspace, includeBooks);
    const patches = [];
    for (const filename of files.keys()) {
      const prior = before.data.get(filename);
      for (const patch of compareRows(prior, after.data.get(filename), filename)) {
        if (patch.field !== null) patch.rowBefore = rows(prior, filename).get(patch.key);
        patches.push(patch);
      }
    }
    for (const filename of new Set([...before.books.keys(), ...after.books.keys()])) {
      const left = before.books.get(filename);
      const right = after.books.get(filename);
      if (equal(left, right)) continue;
      patches.push({ filename, key: filename, field: null, binary: true,
        before: left ? present(left.toString("base64")) : blank,
        after: right ? present(right.toString("base64")) : blank });
    }
    return removeTimestampOnlyPatches(patches);
  }

  async function conflictsFor(change) {
    const seen = new Map();
    const conflicts = new Map();
    for (const [index, patch] of change.patches.entries()) {
      if (!seen.has(patch.filename)) {
        const buffer = await read(filepath(directory, patch.filename));
        seen.set(patch.filename, patch.binary ? (buffer ? present(buffer.toString("base64")) : blank) : rows(buffer, patch.filename));
      }
      const value = seen.get(patch.filename);
      const current = patch.binary ? value : readValue(value, patch);
      const rowMissing = patch.field !== null && !value.has(patch.key);
      if (patch.field === "updatedAt" && !rowMissing) continue;
      if ((!equal(current, patch.before) && !equal(current, patch.after)) || rowMissing) {
        const report = reportKey(patch);
        const group = report ? "report:" + report : "patch:" + index;
        const previous = conflicts.get(group);
        if (previous) {
          previous.version = version([previous.version, version(current)]);
          continue;
        }
        conflicts.set(group, {
          index, report, label: label(patch), shared: publicValue(patch, current),
          owner: publicValue(patch, patch.after), version: version(current),
        });
      }
    }
    return [...conflicts.values()];
  }

  async function reviewChange(id, choices) {
    await recovery();
    const queue = await pending();
    const index = queue.findIndex((entry) => entry.id === id);
    if (index < 0) return { status: 404, error: "This change is no longer awaiting review." };
    const change = queue[index];
    if (queue.slice(0, index).some((prior) => prior.patches.some((patch) =>
      change.patches.some((other) => sameTarget(patch, other))))) {
      return { status: 409, error: "Review the earlier change to this record first." };
    }
    const conflicts = await conflictsFor(change);
    if (conflicts.some(({ index, version }) =>
      choices?.[index]?.version !== version || !["owner", "hr"].includes(choices[index].value))) {
      return { status: 409, error: "Review the current HR and private values before sharing.", conflicts };
    }
    const filesToWrite = new Map();
    for (const [number, patch] of change.patches.entries()) {
      const conflict = conflicts.find(({ index, report }) => index === number || (report && report === reportKey(patch)));
      if (conflict && choices[conflict.index].value === "hr") continue;
      if (patch.binary) {
        filesToWrite.set(patch.filename, patch.after[0] ? patch.after[1] : null);
        continue;
      }
      const file = filesToWrite.get(patch.filename) ?? rows(await read(filepath(directory, patch.filename)), patch.filename);
      if (patch.field === "updatedAt" && !file.has(patch.key)) continue;
      if (patch.field !== null && !file.has(patch.key) && patch.rowBefore) file.set(patch.key, patch.rowBefore);
      updateValue(file, patch);
      filesToWrite.set(patch.filename, file);
    }
    const remaining = queue.filter((entry) => entry.id !== id);
    await write(transactionFile, json({
      files: [...filesToWrite].map(([filename, value]) => [
        filename, value instanceof Map ? Buffer.from(encode(value, filename)).toString("base64") : value,
      ]),
      queue: remaining,
    }));
    await recovery();
    return { status: 200, shared: true };
  }

  function label(patch) {
    const category = patch.binary ? "Report" : files.get(patch.filename)[1];
    if (patch.binary) return category + " file";
    return [category, patch.key, patch.field].filter(Boolean).join(" · ");
  }

  async function list() {
    await recovery();
    const queue = await pending();
    return Promise.all(queue.map(async (change) => ({
      id: change.id, at: change.at, labels: [...new Set(change.patches.map(label))],
      conflicts: await conflictsFor(change),
    })));
  }

  function stage(operation, { includeBooks = false } = {}) {
    return lock(async () => {
      await recovery();
      const { workspace, queue } = await materialize();
      try {
        const before = await capture(workspace, includeBooks);
        const result = await reviewWorkspace.run(workspace, operation);
        const patches = await captureChanges(workspace, before, includeBooks);
        if (patches.length) await write(queueFile, json([...queue, { id: randomUUID(), at: new Date().toISOString(), patches }]));
        return result;
      } finally {
        await fs.rm(workspace, { recursive: true, force: true });
      }
    });
  }

  const readHrActivity = async () => JSON.parse((await read(hrActivityFile)) ?? "[]");
  async function hrActivity() {
    const roster = rows(await read(filepath(directory, "employee-mapping.json")), "employee-mapping.json");
    return (await readHrActivity()).map(({ undo, targets, ...entry }) => {
      const employees = new Map();
      if (entry.attendanceEmployee) employees.set(entry.attendanceEmployee.personId, entry.attendanceEmployee);
      for (const change of entry.employeeTypeChanges ?? []) {
        employees.set(change.personId, { personId: change.personId, name: change.name });
      }
      for (const { filename, key } of targets ?? undo ?? []) {
        const id = filename === "wfh-attendance.json" ? key.split(" / ")[0] :
          ["employee-mapping.json", "employee-schedules.json", "paid-leave-probation.json"].includes(filename) ? key : null;
        if (id && !employees.has(id)) employees.set(id, { personId: id, name: roster.get(id)?.employeeName ?? "" });
      }
      for (const label of entry.labels) {
        const id = /^Person ID (.+)$/.exec(label)?.[1];
        if (id && !employees.has(id)) employees.set(id, { personId: id, name: roster.get(id)?.employeeName ?? "" });
      }
      return { ...entry, employees: [...employees.values()], canUndo: Boolean(undo?.length && !entry.undoneAt) };
    });
  }

  async function markHrActivityReviewed(id) {
    await recovery();
    const entries = await readHrActivity();
    const entry = entries.find((item) => item.id === id);
    if (!entry) return { status: 404, error: "This activity is no longer available." };
    if (entry.undoneAt) return { status: 409, error: "This change has already been undone." };
    if (!entry.reviewedAt) {
      entry.reviewedAt = new Date().toISOString();
      await write(hrActivityFile, json(entries));
    }
    return { status: 200, reviewedAt: entry.reviewedAt };
  }

  async function undoHrActivity(id) {
    await recovery();
    const entries = await readHrActivity();
    const index = entries.findIndex((entry) => entry.id === id);
    const entry = entries[index];
    if (!entry?.undo?.length || entry.undoneAt) {
      return { status: 409, error: "This activity is no longer available to undo." };
    }
    const queue = await pending();
    const conflict = () => ({ status: 409, error: "A newer change affects this record. Nothing was undone." });
    if ([...queue.flatMap((change) => change.patches), ...entries.slice(0, index)
      .filter((change) => !change.undoneAt).flatMap((change) => change.targets ?? change.undo ?? [])]
      .some((later) => entry.undo.some((patch) => sameTarget(patch, later)))) return conflict();

    const filesToWrite = new Map();
    for (const patch of entry.undo) {
      if (patch.binary) {
        const buffer = await read(filepath(directory, patch.filename));
        const current = buffer ? present(buffer.toString("base64")) : blank;
        if (!equal(current, patch.after)) return conflict();
        filesToWrite.set(patch.filename, patch.before[0] ? patch.before[1] : null);
        continue;
      }
      if (!filesToWrite.has(patch.filename)) {
        filesToWrite.set(patch.filename, rows(await read(filepath(directory, patch.filename)), patch.filename));
      }
      const file = filesToWrite.get(patch.filename);
      if (!equal(readValue(file, patch), patch.after) ||
          (patch.field !== null && !file.has(patch.key))) return conflict();
      updateValue(file, { ...patch, after: patch.before });
    }
    entry.undoneAt = new Date().toISOString();
    await write(transactionFile, json({
      files: [
        ...Array.from(filesToWrite, ([filename, value]) => [
          filename, value instanceof Map ? Buffer.from(encode(value, filename)).toString("base64") : value,
        ]),
        ["hr-activity.json", Buffer.from(json(entries)).toString("base64")],
      ],
      queue,
    }));
    await recovery();
    return { status: 200, undone: true };
  }

  async function recordHrActivity(req, res, next, username) {
    const pathname = req.originalUrl.split("?")[0];
    const includeBooks = pathname === "/api/workbooks" || pathname.startsWith("/api/hr/workbooks/");
    const before = await capture(directory, includeBooks);
    await waitForResponse(res, next);
    if (!res.writableFinished || res.statusCode >= 300) return;
    try {
      const patches = await captureChanges(directory, before, includeBooks);
      if (!patches.length) return;
      const action = pathname.endsWith("/employee-edits") ? "Edited report employee"
        : pathname.startsWith("/api/hr/paid-leave-probation/") ? "Updated paid leave eligibility"
        : pathname.endsWith("/meet-approve") ? "Saved Google Meet attendance"
        : pathname.endsWith("/sync-wfh") ? "Synced WFH attendance"
        : pathname.endsWith("/simplified") ? "Created simplified report"
        : pathname.endsWith("/publish") ? "Published report"
        : pathname === "/api/workbooks" ? "Saved workbook"
        : req.method === "DELETE" ? "Deleted report"
        : "Updated employee details";
      const labels = [...new Set(patches.map(label))];
      if (pathname.endsWith("/employee-edits") && typeof req.body?.personId === "string") {
        labels.unshift("Person ID " + req.body.personId);
      }
      const entries = await readHrActivity();
      entries.unshift({
        id: randomUUID(), at: new Date().toISOString(), username, action,
        labels: labels.slice(0, 20), additionalChanges: Math.max(0, labels.length - 20),
        employeeTypeChanges: patches
          .filter((patch) => patch.filename === "employee-mapping.json" && patch.field === "employeeType")
          .map(({ key, before, after, rowBefore }) => ({
            personId: key, name: rowBefore?.employeeName ?? key,
            before: before[1] ?? null, after: after[1] ?? null,
          })),
        ...(res.locals?.hrAttendanceActivity && {
          attendanceEmployee: res.locals.hrAttendanceActivity.employee,
          dailyAttendanceChanges: res.locals.hrAttendanceActivity.changes,
        }),
        undo: patches,
        targets: patches.map(({ filename, key, field, binary }) => ({ filename, key, field, binary })),
      });
      const recent = entries.slice(0, 200);
      let remaining = 32 * 1024 * 1024;
      for (const entry of recent) {
        if (!entry.undo) continue;
        const size = Buffer.byteLength(JSON.stringify(entry.undo));
        if (size > remaining) {
          delete entry.undo;
          continue;
        }
        remaining -= size;
      }
      await write(hrActivityFile, json(recent));
    } catch (error) {
      console.error("Could not record HR activity:", error.message);
    }
  }

  function route(req, res, next, session) {
    return lock(async () => {
      await recovery();
      if (session?.role !== "owner") {
        if (session?.role === "hr" && ["POST", "PUT", "PATCH", "DELETE"].includes(req.method) &&
            (req.originalUrl.startsWith("/api/hr/") || req.originalUrl === "/api/workbooks")) {
          return recordHrActivity(req, res, next, session.username);
        }
        return waitForResponse(res, next);
      }
      const { workspace, queue } = await materialize();
      try {
        const includeBooks = req.method !== "GET" && (
          req.originalUrl === "/api/workbooks" || req.originalUrl.startsWith("/api/hr/workbooks/"));
        const before = await capture(workspace, includeBooks);
        const send = res.json.bind(res);
        let saving;
        res.json = function (body) {
          if (res.statusCode >= 400) return send(body);
          res.json = send;
          saving = captureChanges(workspace, before, includeBooks).then(async (patches) => {
            if (patches.length) {
              await write(queueFile, json([...queue, { id: randomUUID(), at: new Date().toISOString(), patches }]));
              res.setHeader("X-Daymark-Private-Change", "1");
            }
            send(body);
          }).catch(next);
          return res;
        };
        await reviewWorkspace.run(workspace, () => waitForResponse(res, next));
        await saving;
      } finally {
        await fs.rm(workspace, { recursive: true, force: true });
      }
    });
  }

  return { lock, list, reviewChange, route, stage, hrActivity, markHrActivityReviewed, undoHrActivity };
}

function waitForResponse(res, next) {
  return new Promise((resolve) => {
    function finish() {
      res.off("finish", finish);
      res.off("close", finish);
      resolve();
    }
    res.once("finish", finish);
    res.once("close", finish);
    next();
  });
}

