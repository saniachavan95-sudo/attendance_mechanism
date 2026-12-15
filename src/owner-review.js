export function createOwnerReview(requestJson, getCsrf, refreshSharedViews) {
  const open = document.querySelector("#owner-review-open");
  const dialog = document.querySelector("#owner-review-dialog");
  const body = document.querySelector("#owner-review-changes");
  const status = document.querySelector("#owner-review-status");
  const keep = document.querySelector("#owner-review-keep");
  const feedback = document.querySelector("#owner-review-feedback");
  let feedbackTimer;
  let enabled = false;
  let promptTimer;
  let active = false;

  function format(value) {
    return typeof value === "string" ? value : JSON.stringify(value, null, 2);
  }

  async function load() {
    body.replaceChildren();
    keep.hidden = true;
    status.textContent = "Loading private changes…";
    try {
      const changes = await requestJson("/api/owner/review");
      status.textContent = changes.length
        ? "These changes are saved on your PC. Choose Share with HR for any change you want HR to see."
        : "No private changes to review.";
      keep.hidden = changes.length === 0;
      for (const change of changes) {
        const entry = document.createElement("article");
        entry.className = "wfh-sync-proposal";
        const heading = document.createElement("h3");
        heading.textContent = new Date(change.at).toLocaleString();
        const fields = document.createElement("p");
        fields.textContent = change.labels.join(", ");
        const form = document.createElement("form");
        const choices = new Map();
        for (const conflict of change.conflicts) {
          const group = document.createElement("fieldset");
          const legend = document.createElement("legend");
          legend.textContent = conflict.label;
          const values = document.createElement("div");
          values.className = "owner-review-values";
          for (const [value, label, detail] of [
            ["hr", "Keep HR’s value", conflict.shared],
            ["owner", "Share my value", conflict.owner],
          ]) {
            const option = document.createElement("label");
            const radio = document.createElement("input");
            radio.name = "conflict-" + conflict.index;
            radio.type = "radio";
            radio.required = true;
            const wording = document.createElement("strong");
            wording.textContent = label;
            const content = document.createElement("pre");
            content.textContent = format(detail);
            radio.addEventListener("change", () => choices.set(conflict.index, { value, version: conflict.version }));
            option.append(radio, wording, content);
            values.append(option);
          }
          group.append(legend, values);
          form.append(group);
        }
        const share = document.createElement("button");
        share.type = "submit";
        share.className = "secondary-button";
        share.textContent = "Share with HR";
        form.append(share);
        form.addEventListener("submit", async (event) => {
          event.preventDefault();
          if (active) return;
          active = true;
          share.disabled = true;
          try {
            await requestJson("/api/owner/review/" + encodeURIComponent(change.id), {
              method: "POST",
              headers: { "Content-Type": "application/json", "X-CSRF-Token": getCsrf() },
              body: JSON.stringify({ choices: Object.fromEntries(choices) }),
            });
            const remaining = await load();
            if (remaining === 0 && dialog.open) dialog.close();
            feedback.textContent = "Change shared with HR.";
            feedback.hidden = false;
            clearTimeout(feedbackTimer);
            feedbackTimer = setTimeout(() => { feedback.hidden = true; }, 4500);
            await refreshSharedViews();
          } catch (error) {
            await load();
            status.textContent = error.message;
          } finally {
            active = false;
            share.disabled = false;
          }
        });
        entry.append(heading, fields, form);
        body.append(entry);
      }
      return changes.length;
    } catch (error) {
      status.textContent = error.message;
      return null;
    }
  }

  async function show() {
    clearTimeout(promptTimer);
    if (!enabled || dialog.open) return;
    dialog.showModal();
    await load();
  }

  open.addEventListener("click", show);
  window.addEventListener("daymark-private-change", () => {
    if (!enabled || dialog.open) return;
    clearTimeout(promptTimer);
    promptTimer = setTimeout(show, 500);
  });

  return {
    setEnabled(value) {
      enabled = value;
      open.hidden = !value;
      if (!value) {
        clearTimeout(promptTimer);
        clearTimeout(feedbackTimer);
        feedback.hidden = true;
        if (dialog.open) dialog.close();
        body.replaceChildren();
      }
    },
  };
}

