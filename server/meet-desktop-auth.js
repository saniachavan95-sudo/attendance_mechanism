import { execFile } from "node:child_process";
import { createHash, randomBytes } from "node:crypto";
import { once } from "node:events";
import { createServer } from "node:http";

const scope = "https://www.googleapis.com/auth/meetings.space.readonly";
const flows = new Map();
const savedAccess = new Map();
export const supportsPersistentMeet = process.platform === "win32";

function windowsProtect(value, unprotect = false) {
  const operation = unprotect ? "Unprotect" : "Protect";
  const input = unprotect ? value : Buffer.from(value, "utf8").toString("base64");
  const command = [
    "$ErrorActionPreference='Stop'",
    "Add-Type -AssemblyName System.Security",
    "$bytes=[Convert]::FromBase64String([Console]::In.ReadToEnd())",
    "$result=[System.Security.Cryptography.ProtectedData]::" + operation + "($bytes, $null, 'CurrentUser')",
    "[Console]::Write([Convert]::ToBase64String($result))",
  ].join("; ");
  return new Promise((resolve, reject) => {
    const child = execFile("powershell.exe", ["-NoProfile", "-NonInteractive", "-Command", command], {
      windowsHide: true, timeout: 10000, maxBuffer: 32768,
    }, (error, stdout) => {
      if (error || !/^[A-Za-z0-9+/=]+$/.test(stdout)) {
        reject(new Error("Windows could not access the saved Google Meet authorization."));
      } else {
        resolve(unprotect ? Buffer.from(stdout, "base64").toString("utf8") : stdout);
      }
    });
    child.stdin.on("error", () => {});
    child.stdin.end(input);
  });
}

export function hasSavedMeetAuthorization(setup) {
  return supportsPersistentMeet && Boolean(setup?.protectedRefreshToken);
}

export async function refreshSavedMeetAccess(setup, updateAuthorization, fetcher = fetch) {
  if (!hasSavedMeetAuthorization(setup)) return undefined;
  const key = setup.protectedRefreshToken;
  const cached = savedAccess.get(key);
  if (cached?.expiresAt > Date.now()) return cached.token;
  if (cached?.pending) return cached.pending;
  const pending = (async () => {
    let refreshToken;
    try {
      refreshToken = await windowsProtect(key, true);
    } catch {
      await updateAuthorization(setup, undefined);
      return undefined;
    }
    const response = await fetcher("https://oauth2.googleapis.com/token", {
      method: "POST",
      body: new URLSearchParams({
        client_id: setup.clientId, client_secret: setup.clientSecret,
        grant_type: "refresh_token", refresh_token: refreshToken,
      }),
      signal: AbortSignal.timeout(15000), redirect: "error",
    });
    if (!response.ok) {
      const details = await response.json().catch(() => null);
      if (details?.error === "invalid_grant" || details?.error === "invalid_client") {
        await updateAuthorization(setup, undefined);
        return undefined;
      }
      throw new Error("Google Meet authorization could not be renewed. Try the preview again.");
    }
    const token = await response.json();
    if (!usableMeetToken(token)) throw new Error("Google did not renew Meet access. Reconnect Google Meet.");
    let cacheKey = key;
    if (typeof token.refresh_token === "string" && token.refresh_token && token.refresh_token !== refreshToken) {
      cacheKey = await windowsProtect(token.refresh_token);
      if (!(await updateAuthorization(setup, cacheKey))) return undefined;
    }
    const access = { token: token.access_token, expiresAt: Date.now() + Math.max(0, Math.min(token.expires_in, 3600) - 30) * 1000 };
    savedAccess.clear();
    savedAccess.set(cacheKey, access);
    return access.token;
  })();
  savedAccess.set(key, { pending });
  try {
    return await pending;
  } finally {
    if (savedAccess.get(key)?.pending === pending) savedAccess.delete(key);
  }
}

function usableMeetToken(token) {
  return typeof token?.access_token === "string" && Boolean(token.access_token)
    && Number.isFinite(token.expires_in) && token.expires_in > 0
    && (!token.scope || (typeof token.scope === "string" && token.scope.split(" ").includes(scope)));
}

export function closeMeetConnection(sessionKey) {
  const flow = flows.get(sessionKey);
  if (!flow) return;
  flows.delete(sessionKey);
  clearTimeout(flow.timeout);
  flow.server.close();
}

export function meetAccessToken(sessionKey) {
  const flow = flows.get(sessionKey);
  return flow?.expiresAt > Date.now() ? flow.accessToken : undefined;
}

function reply(res, status, message) {
  res.writeHead(status, {
    "Content-Type": "text/plain; charset=utf-8",
    "Cache-Control": "no-store",
    "Referrer-Policy": "no-referrer",
    "X-Content-Type-Options": "nosniff",
    Connection: "close",
  });
  res.end(message);
}

export function validateMeetDesktopClient(clientId, clientSecret) {
  if (typeof clientId !== "string" || clientId.length > 256 ||
      !/^[a-z0-9-]+\.apps\.googleusercontent\.com$/i.test(clientId) ||
      typeof clientSecret !== "string" || !/^[\w-]{1,256}$/.test(clientSecret)) {
    throw new TypeError("Choose the credentials JSON downloaded from your Google Desktop client.");
  }
}

export async function connectMeetDesktop({
  sessionKey, clientId, clientSecret, isSessionActive, saveAuthorization, fetcher = fetch,
}) {
  validateMeetDesktopClient(clientId, clientSecret);
  const state = randomBytes(32).toString("base64url");
  const verifier = randomBytes(32).toString("base64url");
  const server = createServer({ requestTimeout: 10_000, headersTimeout: 5_000 });
  server.listen(0, "127.0.0.1");
  await once(server, "listening");
  server.on("error", () => {
    if (flows.get(sessionKey) === flow) closeMeetConnection(sessionKey);
  });
  closeMeetConnection(sessionKey);

  const redirectUri = "http://127.0.0.1:" + server.address().port;
  const flow = {
    server,
    timeout: setTimeout(() => closeMeetConnection(sessionKey), 5 * 60_000),
  };
  flow.timeout.unref();
  flows.set(sessionKey, flow);
  let used = false;

  server.on("request", async (req, res) => {
    if (req.method !== "GET" || req.headers.host !== redirectUri.slice("http://".length) ||
        !req.url?.startsWith("/?")) {
      return reply(res, 404, "This address is reserved for Google Meet sign-in.");
    }
    const params = new URLSearchParams(req.url.slice(2));
    if (used || params.get("state") !== state || flows.get(sessionKey) !== flow || !isSessionActive()) {
      return reply(res, 400, "This Google Meet sign-in request is invalid or expired.");
    }
    used = true;
    const code = params.get("code");
    if (params.has("error") || !code) {
      closeMeetConnection(sessionKey);
      return reply(res, 400, "Google sign-in was not completed. Return to Daymark to try again.");
    }

    try {
      const response = await fetcher("https://oauth2.googleapis.com/token", {
        method: "POST",
        body: new URLSearchParams({
          code,
          client_id: clientId,
          client_secret: clientSecret,
          redirect_uri: redirectUri,
          grant_type: "authorization_code",
          code_verifier: verifier,
        }),
        signal: AbortSignal.timeout(15_000),
        redirect: "error",
      });
      if (!response.ok) throw new Error("Google declined the token exchange.");
      const token = await response.json();
      if (!usableMeetToken(token) || flows.get(sessionKey) !== flow || !isSessionActive()) {
        throw new Error("Google did not provide a usable Meet token.");
      }
      let saved = false;
      if (supportsPersistentMeet && saveAuthorization && typeof token.refresh_token === "string" && token.refresh_token) {
        const protectedToken = await windowsProtect(token.refresh_token);
        if (flows.get(sessionKey) !== flow || !isSessionActive()) throw new Error("The session expired.");
        saved = await saveAuthorization(protectedToken);
        if (!saved) throw new Error("Google Meet setup changed. Connect again.");
      }
      clearTimeout(flow.timeout);
      const lifetime = Math.min(token.expires_in, 3600) * 1000;
      flow.accessToken = token.access_token;
      flow.expiresAt = Date.now() + lifetime;
      flow.timeout = setTimeout(() => closeMeetConnection(sessionKey), lifetime);
      flow.timeout.unref();
      server.close();
      return reply(res, 200, saved
        ? "Google Meet is linked. Close this tab and choose Preview Google Meet in Daymark."
        : "Google Meet is connected for this session. Close this tab and choose Preview Google Meet in Daymark.");
    } catch {
      if (flows.get(sessionKey) === flow) closeMeetConnection(sessionKey);
      return reply(res, 502, "Daymark could not complete the Google sign-in. Return to Daymark to try again.");
    }
  });

  const authorizationUrl = new URL("https://accounts.google.com/o/oauth2/v2/auth");
  authorizationUrl.search = new URLSearchParams({
    client_id: clientId,
    redirect_uri: redirectUri,
    response_type: "code",
    scope,
    state,
    code_challenge: createHash("sha256").update(verifier).digest("base64url"),
    code_challenge_method: "S256",
    ...(supportsPersistentMeet && saveAuthorization ? { access_type: "offline", prompt: "consent" } : {}),
  });
  return authorizationUrl.href;
}
