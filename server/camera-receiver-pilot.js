import { readFile } from "node:fs/promises";
import { dirname, join } from "node:path";

export async function addPilotCameraStatus(legacy, now = Date.now()) {
  const keyFile = process.env.DAYMARK_PILOT_KEY_FILE;
  if (!process.env.DAYMARK_PILOT_KEY || !keyFile) return legacy;
  const data = await readFile(join(dirname(keyFile), "camera.json"), "utf8").catch((error) => {
    if (error.code === "ENOENT") return "[]";
    throw error;
  });
  const statusByPerson = new Map(legacy.map((entry) => [entry.personId, entry]));
  for (const { personId, tokenHash, invite, last } of JSON.parse(data)) {
    if (!tokenHash && !(invite?.expiresAt > now)) continue;
    statusByPerson.set(personId, {
      personId,
      enrolled: Boolean(tokenHash),
      lastUpdateAt: Number.isFinite(last?.at) ? new Date(last.at).toISOString() : null,
      connected: Boolean(tokenHash && last && now - last.at >= 0 &&
        now - last.at <= 15_000 && last.state !== "DISCONNECTED"),
    });
  }
  return [...statusByPerson.values()];
}

export async function pilotReceiverRequest(path, body) {
  const response = await fetch("http://127.0.0.1:10000" + path, {
    method: body ? "POST" : "GET",
    headers: {
      Authorization: "Bearer " + process.env.DAYMARK_PILOT_KEY,
      ...(body && { "Content-Type": "application/json" }),
    },
    body: body ? JSON.stringify(body) : undefined,
    signal: AbortSignal.timeout(3000),
  });
  if (!response.ok) throw new Error("The camera pilot receiver could not complete the request.");
  return response.status === 204 ? undefined : response.json();
}

export async function addPilotCameraTotals(rows) {
  if (!process.env.DAYMARK_PILOT_KEY) return rows;
  const months = new Set(rows.map((row) => row.attendanceDate.slice(0, 7)));
  const records = (await Promise.all([...months].map((month) =>
    pilotReceiverRequest("/admin/totals?month=" + encodeURIComponent(month)),
  ))).flat();
  const totals = new Map(records.map((row) => [row.personId + ":" + row.attendanceDate, row.cameraOffSeconds]));
  return rows.map((row) => {
    const seconds = totals.get(row.personId + ":" + row.attendanceDate);
    return seconds === undefined ? row : { ...row, cameraOffSeconds: seconds };
  });
}
