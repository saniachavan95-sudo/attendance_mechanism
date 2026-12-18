const field = document.getElementById("pairing");
const status = document.getElementById("status");
document.getElementById("connect").onclick = async () => {
  try {
    const pairing = JSON.parse(field.value);
    if (!/^[a-f0-9]{64}$/.test(pairing.code ?? pairing.token) || !/^[a-z]{3}-[a-z]{4}-[a-z]{3}$/.test(pairing.meetingCode)
      || !(Date.parse(pairing.expiresAt) > Date.now())) throw Error("Invalid or expired pairing code.");
    if (pairing.code) {
      const response = await fetch("https://care-primary-voters-peterson.trycloudflare.com/api/local/camera-team/enroll", {
        method: "POST", headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ code: pairing.code }), credentials: "omit",
      });
      if (!response.ok) throw Error("Daymark rejected the code. Ask HR to issue a fresh one.");
      const { token } = await response.json();
      await chrome.storage.local.set({ pairing: { token, meetingCode: pairing.meetingCode, team: true } });
    } else {
      await chrome.storage.local.set({ pairing });
    }
    field.value = "";
    status.textContent = "Pairing saved. Join the recurring WFH Meet in this Chrome profile.";
  } catch (error) {
    status.textContent = error.message === "Failed to fetch" ? "Check that the HTTPS pilot receiver is online and try again." : "Could not connect. Check that you copied the full, unexpired code from Daymark.";
  }
};
document.getElementById("clear").onclick = async () => {
  await chrome.storage.local.remove("pairing");
  status.textContent = "Pairing cleared.";
};
