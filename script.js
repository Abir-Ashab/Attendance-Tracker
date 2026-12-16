import { API_URL } from "./config.js";

const EXCEL_LIBRARY = "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js";
const $ = (id) => document.getElementById(id);

let pin = localStorage.getItem("attendancePin") || "";
let entries = [];

function showMessage(text, isError = false) {
  $("message").textContent = text;
  $("message").className = isError ? "error" : "";
  $("message").hidden = !text;
}

function today() {
  const now = new Date();
  const pad = (n) => String(n).padStart(2, "0");
  return `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}`;
}

// Sent as plain text because Apps Script cannot answer a CORS preflight request.
async function callApi(data) {
  let result;
  try {
    const response = await fetch(API_URL, {
      method: "POST",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: JSON.stringify({ ...data, pin }),
    });
    result = await response.json();
  } catch {
    throw new Error("Could not reach the Google Sheet. Check your connection and try again.");
  }
  if (result.error) throw new Error(result.error);
  entries = result.entries.sort(
    (a, b) => b.date.localeCompare(a.date) || a.name.localeCompare(b.name));
}

function visibleEntries() {
  const month = $("month").value;
  return entries.filter((entry) => !month || entry.date.startsWith(month));
}

function renderRows() {
  const rows = visibleEntries().map((entry) => {
    const row = document.createElement("tr");
    for (const value of [entry.date, entry.name, entry.start, entry.end || "—", entry.hours || "—"]) {
      row.insertCell().textContent = value;
    }
    return row;
  });
  if (!rows.length) {
    const row = document.createElement("tr");
    const cell = row.insertCell();
    cell.colSpan = 5;
    cell.textContent = "No entries yet.";
    rows.push(row);
  }
  $("rows").replaceChildren(...rows);
  $("download").disabled = !visibleEntries().length;
}

function render() {
  const selected = $("month").value;
  const months = [...new Set(entries.map((entry) => entry.date.slice(0, 7)))];
  $("month").replaceChildren(new Option("All", ""), ...months.map((m) => new Option(m, m)));
  $("month").value = months.includes(selected) ? selected : "";

  const names = [...new Set(entries.map((entry) => entry.name))].sort();
  $("names").replaceChildren(...names.map((name) => new Option(name, name)));
  renderRows();
}

// Show the saved times when this person already has an entry for this date.
function fillTimes() {
  const name = $("name").value.trim().toLowerCase();
  const entry = entries.find((e) => e.date === $("date").value && e.name.toLowerCase() === name);
  $("start").value = entry?.start || "";
  $("end").value = entry?.end || "";
}

async function open() {
  showMessage("Loading…");
  try {
    await callApi({ action: "list" });
  } catch (error) {
    $("pinForm").hidden = false;
    showMessage(error.message, true);
    return;
  }
  localStorage.setItem("attendancePin", pin);
  $("pinForm").hidden = true;
  $("app").hidden = false;
  $("name").value = localStorage.getItem("attendanceName") || "";
  $("date").value = today();
  render();
  fillTimes();
  showMessage("");
}

async function save() {
  const entry = {
    name: $("name").value.trim(),
    date: $("date").value,
    start: $("start").value,
    end: $("end").value,
  };
  if (entry.end && entry.end <= entry.start) {
    showMessage("End time must be after start time.", true);
    return;
  }
  const button = $("entryForm").querySelector("button");
  button.disabled = true;
  showMessage("Saving…");
  try {
    await callApi({ action: "save", ...entry });
    localStorage.setItem("attendanceName", entry.name);
    render();
    showMessage(`Saved ${entry.name}, ${entry.date}.`);
  } catch (error) {
    showMessage(error.message, true);
  } finally {
    button.disabled = false;
  }
}

function loadExcelLibrary() {
  if (window.XLSX) return Promise.resolve();
  return new Promise((resolve, reject) => {
    const script = document.createElement("script");
    script.src = EXCEL_LIBRARY;
    script.onload = resolve;
    script.onerror = () => reject(new Error("Could not load the Excel download. Try again."));
    document.head.append(script);
  });
}

async function downloadExcel() {
  try {
    await loadExcelLibrary();
    const rows = visibleEntries().map((e) => [
      e.date, e.name, e.start, e.end, e.hours ? Number(e.hours) : "",
    ]);
    const sheet = XLSX.utils.aoa_to_sheet([["Date", "Name", "Start", "End", "Hours"], ...rows]);
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, sheet, "Attendance");
    XLSX.writeFile(book, `attendance-${$("month").value || "all"}.xlsx`);
  } catch (error) {
    showMessage(error.message, true);
  }
}

$("pinForm").addEventListener("submit", (event) => {
  event.preventDefault();
  pin = $("pin").value;
  open();
});
$("entryForm").addEventListener("submit", (event) => {
  event.preventDefault();
  save();
});
$("name").addEventListener("change", fillTimes);
$("date").addEventListener("change", fillTimes);
$("month").addEventListener("change", renderRows);
$("download").addEventListener("click", downloadExcel);

if (!API_URL) showMessage("Setup needed: add your Apps Script URL to config.js (see SETUP.md).", true);
else if (pin) open();
else $("pinForm").hidden = false;
