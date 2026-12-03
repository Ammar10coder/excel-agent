const get = (id) => document.getElementById(id);
const node = (tag, text) => Object.assign(document.createElement(tag), {textContent: text});
let workbook;
let preview;
let busy = false;

function sync() {
  get("file").disabled = busy;
  get("new").disabled = busy;
  get("instruction").disabled = busy;
  get("ai").disabled = busy;
  get("preview").disabled = busy || !workbook;
  get("export").disabled = busy || !preview || (preview.confirmation_required && !get("confirm").checked);
}

async function withStatus(task) {
  if (busy) return;
  busy = true;
  sync();
  get("status").textContent = "Working…";
  try {
    await task();
    get("status").textContent = "";
  } catch (error) {
    get("status").textContent = error.message;
  } finally {
    busy = false;
    sync();
  }
}

async function request(path, fields) {
  const body = new FormData();
  body.set("file", workbook);
  Object.entries(fields ?? {}).forEach(([key, value]) => body.set(key, value));
  const response = await fetch(path, {method: "POST", body});
  if (!response.ok) {
    const result = await response.json().catch(() => ({}));
    throw new Error(typeof result.detail === "string" ? result.detail : "The request could not be processed.");
  }
  return response;
}

function invalidate() {
  preview = undefined;
  get("review").hidden = true;
  get("confirm").checked = false;
  sync();
}

async function inspect(file) {
  invalidate();
  get("inspection").replaceChildren();
  get("filename").textContent = file.name;
  workbook = file;
  try {
    const response = await request("/api/inspect");
    const {sheets} = await response.json();
    for (const sheet of sheets) {
      const details = document.createElement("details");
      details.append(node("summary", `${sheet.sheet} · ${sheet.rows} rows × ${sheet.columns} columns · ${sheet.formula_count} formulas`));
      const wrap = node("div", "");
      wrap.className = "table-wrap";
      const table = document.createElement("table");
      for (const [index, values] of [sheet.headers, ...sheet.sample_rows].entries()) {
        const row = document.createElement("tr");
        values.forEach((value) => row.append(node(index === 0 ? "th" : "td", value ?? "")));
        table.append(row);
      }
      wrap.append(table);
      details.append(wrap);
      if (sheet.formulas.length) details.append(node("p", sheet.formulas.map(({cell, formula}) => `${cell}: ${formula}`).join(" · ")));
      get("inspection").append(details);
    }
    if (get("inspection").firstElementChild) get("inspection").firstElementChild.open = true;
  } catch (error) {
    workbook = undefined;
    throw error;
  }
}

get("file").addEventListener("change", () => {
  const file = get("file").files[0];
  if (file) withStatus(() => inspect(file));
});
get("new").addEventListener("click", () => withStatus(async () => {
  const result = await fetch("/api/new");
  if (!result.ok) throw new Error("Could not create a workbook.");
  await inspect(new File([await result.blob()], "new-workbook.xlsx"));
}));
get("instruction").addEventListener("input", invalidate);
get("ai").addEventListener("change", invalidate);
get("confirm").addEventListener("change", sync);
get("preview").addEventListener("click", () => withStatus(async () => {
  const response = await request("/api/preview", {instruction: get("instruction").value, ai: get("ai").checked});
  preview = await response.json();
  get("changes").replaceChildren();
  for (const change of preview.changes) {
    const entry = document.createElement("div");
    entry.append(node("strong", `${change.action} · ${change.sheet} ${change.range} · ${change.changed} changed`));
    if (change.output) entry.append(node("p", `New sheet: ${change.output}`));
    if (change.examples.length) {
      const list = document.createElement("ul");
      change.examples.forEach((example) => list.append(node("li", `${example.cell}: ${example.before ?? "(empty)"} → ${example.after ?? "(empty)"}`)));
      entry.append(list);
    }
    get("changes").append(entry);
  }
  get("confirmation").hidden = !preview.confirmation_required;
  get("confirm").checked = false;
  get("review").hidden = false;
}));
get("export").addEventListener("click", () => withStatus(async () => {
  const format = get("format").value;
  const response = await request("/api/export", {format, token: preview.token,
    tool_plan: JSON.stringify(preview.plan), confirmed: get("confirm").checked});
  const url = URL.createObjectURL(await response.blob());
  const link = document.createElement("a");
  link.href = url;
  link.download = `excel-agent-updated.${format}`;
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}));
