import { randomBytes, createHash } from "node:crypto";
import { promises as fs } from "node:fs";
import path from "node:path";

const codeLifetimeMs = 10 * 60_000;
const secret = () => randomBytes(32).toString("base64url");
const digest = (value) => createHash("sha256").update(value).digest("hex");
const validSecret = (value) => typeof value === "string" && /^[A-Za-z0-9_-]{43}$/.test(value);

export function createViewerPairing(directory) {
  const grantsFile = path.join(directory, "viewer-grants.json");
  const clientFile = path.join(directory, "viewer-connection.json");
  let invite;
  let queue = Promise.resolve();
  async function read(file, fallback) {
    try { return JSON.parse(await fs.readFile(file, "utf8")); }
    catch (error) { if (error.code === "ENOENT") return fallback; throw error; }
  }
  async function write(file, value) {
    const temporary = file + "." + secret() + ".tmp";
    try {
      await fs.writeFile(temporary, JSON.stringify(value), { flag: "wx", mode: 0o600 });
      await fs.rename(temporary, file);
    } finally { await fs.rm(temporary, { force: true }); }
  }
  function serialize(operation) {
    const result = queue.then(operation);
    queue = result.catch(() => {});
    return result;
  }
  return {
    issue(username) {
      const code = secret();
      invite = { hash: digest(code), username, expiresAt: Date.now() + codeLifetimeMs };
      return code;
    },
    redeem(code) {
      return serialize(async () => {
        if (!validSecret(code) || !invite || invite.expiresAt <= Date.now() || invite.hash !== digest(code)) return null;
        const { username } = invite;
        invite = undefined;
        const grants = await read(grantsFile, []);
        const token = secret();
        await write(grantsFile, [...grants, { hash: digest(token), username }]);
        return token;
      });
    },
    revokeAll() {
      invite = undefined;
      return serialize(() => write(grantsFile, []));
    },
    async ownerFor(authorization) {
      const token = authorization?.match(/^Bearer ([A-Za-z0-9_-]{43})$/)?.[1];
      if (!token) return null;
      return (await read(grantsFile, [])).find((grant) => grant.hash === digest(token))?.username ?? null;
    },
    async connect(base, code) {
      if (!validSecret(code)) throw new TypeError("Enter the complete pairing code.");
      const response = await fetch(base + "/pair", {
        method: "POST", body: JSON.stringify({ code }), headers: { "Content-Type": "application/json" },
        redirect: "error", signal: AbortSignal.timeout(8000),
      });
      if (!response.ok) throw new TypeError("The pairing code was rejected. Check Tailscale access and use a fresh code.");
      const { token } = await response.json();
      if (!validSecret(token)) throw new Error("The shared server returned an invalid pairing response.");
      await serialize(() => write(clientFile, { token }));
    },
    async connected() {
      return validSecret((await read(clientFile, {})).token);
    },
    async request(base, resource, options = {}) {
      const { token } = await read(clientFile, {});
      if (!validSecret(token)) return null;
      const response = await fetch(base + resource, {
        ...options,
        headers: { ...options.headers, Authorization: "Bearer " + token },
        redirect: "error", signal: AbortSignal.timeout(75000),
      });
      if (response.status === 401) {
        await serialize(async () => {
          if ((await read(clientFile, {})).token === token) await fs.rm(clientFile, { force: true });
        });
      }
      return response;
    },
  };
}
