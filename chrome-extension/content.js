const sessionId = crypto.randomUUID();
let joined = false;
let lastState;
let lastSent = 0;
let lastDiagnostic = "";
let busy = false;

console.info("[Daymark] Meet camera monitor loaded.");

function reportDiagnostic(message) {
  if (message !== lastDiagnostic) {
    console.info("[Daymark]", message);
    lastDiagnostic = message;
  }
}

async function monitor() {
  if (busy || !/^\/(?:meet\/)?[a-z]{3}-[a-z]{4}-[a-z]{3}\/?$/.test(location.pathname)) return;
  const labels = [...document.querySelectorAll('button, [role="button"]')]
    .filter((button) => button.getClientRects().length)
    .flatMap((button) => ["aria-label", "title", "data-tooltip", "data-tooltip-text"].map((attribute) =>
      button.getAttribute(attribute)?.trim().toLowerCase(),
    ).filter(Boolean));
  const inCall = labels.some((label) => /^(leave call|hang up|end call)\b/.test(label));
  if (!inCall && !joined) {
    reportDiagnostic("Waiting for the Meet leave-call control.");
    return;
  }
  const state = !inCall ? "DISCONNECTED" : labels.some((label) => label.includes("turn on camera")) ? "OFF"
    : labels.some((label) => label.includes("turn off camera")) ? "ON" : "UNKNOWN";
  if (state === lastState && Date.now() - lastSent < 5000) return;
  busy = true;
  try {
    const result = await chrome.runtime.sendMessage({ type: "daymark-camera", sessionId, state });
    if (result?.status === 204) {
      reportDiagnostic("Camera state received: " + state);
      lastState = state;
      lastSent = Date.now();
    } else {
      reportDiagnostic(result?.reason ?? ("Camera update failed (HTTP " + (result?.status ?? "unknown") + ")."));
    }
    joined = inCall;
  } catch {
    reportDiagnostic("Extension connection interrupted. Reload this Meet tab.");
  } finally {
    busy = false;
  }
}
setInterval(monitor, 1000);
