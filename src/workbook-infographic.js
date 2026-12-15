const formatNumber = new Intl.NumberFormat("en-IN", { maximumFractionDigits: 2 });

export function showWorkbookInfographic(record, employees) {
  const dialog = document.querySelector("#workbook-infographic");
  const sortButtons = [...dialog.querySelectorAll("[data-direction]")];
  const container = document.querySelector("#workbook-infographic-metrics");
  const template = document.querySelector("#workbook-infographic-section");
  const source = document.querySelector("#workbook-infographic-source");
  source.textContent = record.filename;
  const data = employees.map((employee, index) => ({
    color: "hsl(" + (index * 137.508 % 360) + " 65% " + (index % 2 ? 48 : 38) + "%)",
    ...employee,
  }));

  const sections = [
    ["late", "Late marks"],
    ["working", "Working days"],
    ["afterLate", "Working days after late marks"],
    ["paidLeaves", "Total paid leave allowance"],
    ["leave", "Paid leave remaining"],
  ].map(([key, label]) => {
    const section = template.content.firstElementChild.cloneNode(true);
    const heading = section.querySelector("[data-metric-heading]");
    heading.id = "workbook-infographic-" + key;
    heading.textContent = label + " by employee";
    section.setAttribute("aria-labelledby", heading.id);
    section.querySelector("table").setAttribute("aria-labelledby", heading.id);
    section.querySelector("[data-value-heading]").textContent = label;
    section.querySelector("[data-metric-center]").textContent = label;
    return { key, section };
  });
  container.replaceChildren(...sections.map(({ section }) => section));
  let direction = -1;

  function renderDonut(ordered, key, section) {
    const ring = section.querySelector(".workbook-donut-ring");
    const detail = section.querySelector("tbody");
    const recorded = ordered.filter((row) => row[key] != null);
    const total = recorded.reduce((sum, row) => sum + row[key], 0);
    const segments = [];
    let runningTotal = 0;
    for (const employee of ordered) {
      const value = employee[key];
      if (!(value > 0)) continue;
      const start = runningTotal / total * 100;
      runningTotal += value;
      const end = runningTotal / total * 100;
      segments.push(employee.color + " " + start + "% " + end + "%");
    }
    ring.style.background = segments.length > 1 ? "conic-gradient(" + segments.join(", ") + ")"
      : ordered.find((employee) => employee[key] > 0)?.color ?? "var(--border)";

    detail.replaceChildren(...ordered.map((employee) => {
      const line = document.createElement("tr");
      const name = document.createElement("th");
      name.scope = "row";
      const marker = document.createElement("span");
      marker.className = "workbook-donut-marker";
      marker.style.backgroundColor = employee.color;
      marker.setAttribute("aria-hidden", "true");
      const label = document.createElement("span");
      label.textContent = employee.name;
      const count = document.createElement("td");
      count.textContent = employee[key] == null ? "No value" : formatNumber.format(employee[key]);
      name.append(marker, label);
      line.append(name, count);
      return line;
    }));
  }

  function renderChart({ key, section }) {
    const ordered = data.toSorted((left, right) => {
      const a = left[key];
      const b = right[key];
      if (a == null || b == null) {
        return Number(a == null) - Number(b == null) || left.name.localeCompare(right.name);
      }
      return direction * (a - b) || left.name.localeCompare(right.name);
    });
    renderDonut(ordered, key, section);

  }

  function applySort(order) {
    direction = order === "asc" ? 1 : -1;
    for (const button of sortButtons) {
      button.setAttribute("aria-pressed", String(button.dataset.direction === order));
    }
    sections.forEach(renderChart);
  }

  for (const button of sortButtons) button.onclick = () => applySort(button.dataset.direction);
  applySort("desc");
  if (!dialog.open) dialog.showModal();
}

