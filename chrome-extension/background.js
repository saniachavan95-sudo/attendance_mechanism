chrome.runtime.onMessage.addListener((message, sender, respond) => {
  if (message?.type !== "daymark-camera" || sender.frameId !== 0 || !sender.url) return;
  (async () => {
    const { pairing } = await chrome.storage.local.get("pairing");
    const url = new URL(sender.url);
    if (!pairing || (pairing.expiresAt && Date.parse(pairing.expiresAt) <= Date.now())) {
      return { status: 403, reason: "No active pairing in this Chrome profile." };
    }
    const meetingPath = url.pathname.replace(/^\/meet\//, "/").replace(/\/$/, "");
    if (url.origin !== "https://meet.google.com" || meetingPath !== "/" + pairing.meetingCode) {
      return { status: 403, reason: "This Meet does not match the paired meeting." };
    }
    const response = await fetch("https://care-primary-voters-peterson.trycloudflare.com/api/local/" + (pairing.team ? "camera-team" : "camera-test") + "/heartbeat", {
      method: "POST", headers: { Authorization: "Bearer " + pairing.token, "Content-Type": "application/json" },
      body: JSON.stringify({ meetingCode: pairing.meetingCode, sessionId: message.sessionId, state: message.state }),
      credentials: "omit", cache: "no-store",
    });
    return { status: response.status };
  })().then(respond, () => respond({ status: 503 }));
  return true;
});
