import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { test } from "node:test";
import {
  closeMeetConnection,
  connectMeetDesktop,
  meetAccessToken,
} from "../server/meet-desktop-auth.js";

const clientId = "test-client.apps.googleusercontent.com";
const clientSecret = "test-secret";

test("Desktop sign-in binds Google consent to a loopback callback and one Daymark session", async (t) => {
  const sessionKey = "test-hr-session";
  t.after(() => closeMeetConnection(sessionKey));
  let exchange;
  const authorization = new URL(await connectMeetDesktop({
    sessionKey, clientId, clientSecret, isSessionActive: () => true,
    fetcher: async (url, options) => {
      assert.equal(url, "https://oauth2.googleapis.com/token");
      exchange = options.body;
      return Response.json({ access_token: "local-test-token", expires_in: 300 });
    },
  }));
  assert.equal(authorization.origin, "https://accounts.google.com");
  assert.equal(authorization.searchParams.get("scope"), "https://www.googleapis.com/auth/meetings.space.readonly");
  assert.equal(authorization.searchParams.get("code_challenge_method"), "S256");
  assert.equal(authorization.searchParams.has("client_secret"), false);
  const callback = new URL(authorization.searchParams.get("redirect_uri"));
  assert.equal(callback.hostname, "127.0.0.1");
  callback.search = "state=forged&code=test-code";
  assert.equal((await fetch(callback)).status, 400);
  assert.equal(exchange, undefined);
  callback.searchParams.set("state", authorization.searchParams.get("state"));
  const result = await fetch(callback);
  assert.equal(result.status, 200);
  assert.doesNotMatch(await result.text(), /local-test-token|test-secret/);
  assert.equal(exchange.get("code"), "test-code");
  assert.equal(exchange.get("redirect_uri"), authorization.searchParams.get("redirect_uri"));
  const challenge = createHash("sha256").update(exchange.get("code_verifier")).digest("base64url");
  assert.equal(challenge, authorization.searchParams.get("code_challenge"));
  assert.equal(meetAccessToken(sessionKey), "local-test-token");
  assert.equal(meetAccessToken("another-session"), undefined);
  closeMeetConnection(sessionKey);
  assert.equal(meetAccessToken(sessionKey), undefined);
});

test("a cancelled Desktop sign-in never exchanges a code or stores a token", async (t) => {
  const sessionKey = "cancelled-hr-session";
  t.after(() => closeMeetConnection(sessionKey));
  const authorization = new URL(await connectMeetDesktop({
    sessionKey, clientId, clientSecret, isSessionActive: () => true,
    fetcher: () => assert.fail("The denied request reached Google"),
  }));
  const callback = new URL(authorization.searchParams.get("redirect_uri"));
  callback.searchParams.set("state", authorization.searchParams.get("state"));
  callback.searchParams.set("error", "access_denied");
  assert.equal((await fetch(callback)).status, 400);
  assert.equal(meetAccessToken(sessionKey), undefined);
});
