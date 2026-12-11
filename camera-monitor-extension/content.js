const sessionId = crypto.randomUUID();
let joined = false;
let lastState;
let lastSent = 0;
let busy = false;

async function monitor() {
  if (busy || !/^\/[a-z]{3}-[a-z]{4}-[a-z]{3}$/.test(location.pathname)) return;
  const labels = Array.from(document.querySelectorAll('button[aria-label], [role="button"][aria-label]'))
    .filter((button) => button.getClientRects().length)
    .map((button) => button.getAttribute("aria-label").toLowerCase());
  const inCall = labels.some((label) => /^(leave call|hang up|end call)\b/.test(label));
  if (!inCall && !joined) return;
  const state = !inCall ? "DISCONNECTED" : labels.some((label) => label.includes("turn on camera")) ? "OFF"
    : labels.some((label) => label.includes("turn off camera")) ? "ON" : "UNKNOWN";
  if (state === lastState && Date.now() - lastSent < 5000) return;
  busy = true;
  try {
    const result = await chrome.runtime.sendMessage({ type: "daymark-camera", sessionId, state });
    if (result?.status === 204) {
      if (state !== lastState) console.info("[Daymark] Camera", state);
      joined = inCall;
      lastState = state;
      lastSent = Date.now();
    }
  } catch {
    // A reloaded extension requires reloading this Meet tab.
  } finally {
    busy = false;
  }
}
setInterval(monitor, 1000);
