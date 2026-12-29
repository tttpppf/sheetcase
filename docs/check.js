"use strict";

const byId = id => document.getElementById(id);
const text = (id, value) => { byId(id).textContent = value; };
const example = byId("example");
const report = byId("report");
const file = byId("file");
let model;
let revision = 0;

function status(state, badge, title, description) {
  report.dataset.state = state;
  text("badge", badge);
  text("title", title);
  text("description", description);
  byId("edits").replaceChildren();
  byId("detail").hidden = true;
  for (const id of ["formula", "address", "base", "hint"]) text(id, "");
}

function format(value) {
  return Number.isInteger(value) ? value.toLocaleString("en-US") : String(value);
}

function render() {
  if (!model) return;
  let result;
  try {
    result = Sheetcase.check(model, byId("inputs").value, byId("output").value,
      byId("step").valueAsNumber, byId("expected").valueAsNumber);
  } catch (error) {
    status("error", "Inconclusive", "Check your selection", error.message);
    return;
  }
  const { output, base, cell, tests, wanted } = result;
  const failed = tests.filter(t => !t.ok);
  const fixed = typeof cell === "number";
  const first = failed[0];
  const label = tests.length === 1 ? "edit" : "edits";
  const title = first ? (fixed ? output + " is a fixed number" :
    first.key + (first.actual === base ? " didn’t move the total" : " changed the total unexpectedly"))
    : "All changes matched";
  const description = first
    ? "Changing " + first.key + " from " + format(first.value) + " to " + format(first.next) +
      " gave " + format(first.actual) + ". You expected " + format(wanted) + "."
    : "The total responded as expected to each separate input edit.";
  status(first ? "fail" : "pass", first ? failed.length + " of " + tests.length + " " + label + " failed" :
    tests.length + " " + label + " passed", title, description);
  text("address", output);
  text("formula", fixed ? "Fixed number" : cell);
  text("base", format(base));
  const body = byId("edits");
  for (const t of tests) {
    const row = body.insertRow();
    row.className = t.ok ? "good" : "bad";
    for (const v of [t.key, format(t.value) + " → " + format(t.next), format(wanted), format(t.actual), t.ok ? "Pass" : "Fail"]) {
      row.insertCell().textContent = v;
    }
  }
  text("hint", model.example === "miss" && output === "B9" && first?.key === "B7" && first.actual === base
    ? "B7 is the late additions row. Switch to Correct formula to include it."
    : "Expected and actual are the recalculated totals. Each edit starts from the original values.");
  byId("detail").hidden = false;
}

function useExample() {
  revision++;
  file.value = "";
  const choice = example.value;
  model = { example: choice, cells: new Map([
    ["B3", 230], ["B4", 80], ["B5", 100], ["B6", 10], ["B7", 0],
    ["B9", { miss: "=SUM(B3:B6)", ok: "=SUM(B3:B7)", fixed: 420 }[choice]]
  ]) };
  text("source", "Workshop quote · Example");
  byId("run").disabled = false;
  for (const id of ["inputs", "output", "step", "expected"]) byId(id).value = byId(id).defaultValue;
  render();
}

file.addEventListener("change", async () => {
  const selected = file.files[0];
  if (!selected) return;
  const current = ++revision;
  model = null;
  example.selectedIndex = -1;
  byId("run").disabled = true;
  text("source", selected.name);
  status("busy", "Reading", "Opening workbook…", "Processing locally.");
  try {
    const loaded = await Sheetcase.load(selected);
    if (current !== revision) return;
    model = loaded;
    text("source", model.name + " · " + model.sheet);
    byId("run").disabled = false;
    render();
    byId("inputs").focus();
    byId("inputs").select();
  } catch (error) {
    if (current !== revision) return;
    file.value = "";
    status("error", "Inconclusive", "Cannot check this file", error.message);
    report.focus();
  }
});

example.addEventListener("change", useExample);
for (const id of ["inputs", "output", "step", "expected"]) byId(id).addEventListener("input", render);
byId("settings").addEventListener("submit", event => {
  event.preventDefault();
  render();
  report.focus();
});
const requested = new URLSearchParams(location.search).get("example");
if (["miss", "fixed", "ok"].includes(requested)) example.value = requested;
useExample();
