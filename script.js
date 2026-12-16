import { API_URL } from "./config.js";

const EXCEL_LIBRARY = "https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js";
const $ = (id) => document.getElementById(id);

const RETRY_MS = 15000;

function load(key, fallback) {
  try {
    return JSON.parse(localStorage.getItem(key)) || fallback;
  } catch {
    return fallback;
  }
}

let pin = localStorage.getItem("attendancePin") || "";
let entries = load("attendanceEntries", []); // last known copy of the Google Sheet
let pending = load("attendancePending", []); // saved here, not uploaded yet
let syncing = false;
let retryTimer;
let timesEdited = false;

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
// keepalive lets an upload finish even if the page is closed.
async function callApi(request) {
  let result;
  try {
    const response = await fetch(API_URL, {
      method: "POST",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: JSON.stringify({ ...request, pin }),
      keepalive: true,
      signal: AbortSignal.timeout(30000),
    });
    result = await response.json();
  } catch {
    throw new Error("Could not reach the Google Sheet. Check your connection and try again.");
  }
  if (result.error) throw new Error(result.error);
  entries = result.entries;
  localStorage.setItem("attendanceEntries", JSON.stringify(entries));
}

function storePending() {
  localStorage.setItem("attendancePending", JSON.stringify(pending));
}

const entryKey = (entry) => `${entry.date}|${entry.name.toLowerCase()}`;

// The sheet's entries, with entries still waiting to upload on top.
function allEntries() {
  const merged = new Map(entries.map((entry) => [entryKey(entry), entry]));
  for (const entry of pending) merged.set(entryKey(entry), { ...entry, waiting: true });
  return [...merged.values()];
}

function allPeople() {
  return [...new Set(allEntries().map((entry) => entry.name))];
}

// One item per day, from the first entry to the last, including days without entries.
function buildDays() {
  const month = $("month").value;
  const byKey = new Map(allEntries().map((entry) => [entryKey(entry), entry]));
  const dates = allEntries().map((entry) => entry.date).sort();
  const people = allPeople();
  const days = [];
  if (!dates.length) return days;
  const day = new Date(`${dates[0]}T00:00:00Z`);
  const last = dates[dates.length - 1];
  for (;;) {
    const date = day.toISOString().slice(0, 10);
    if (date > last) break;
    if (!month || date.startsWith(month)) {
      const cells = people.map((name) => byKey.get(entryKey({ date, name })));
      const isWeekend = [0, 6].includes(day.getUTCDay());
      days.push({ date, cells, label: isWeekend && !cells.some(Boolean) ? "Weekends" : "" });
    }
    day.setUTCDate(day.getUTCDate() + 1);
  }
  return days;
}

function shortDate(date) {
  const month = new Date(`${date}T00:00:00Z`)
    .toLocaleString("en-US", { month: "short", timeZone: "UTC" });
  return `${Number(date.slice(8))}-${month}`;
}

// "17:30" becomes "5:30 PM".
function displayTime(time) {
  if (!time) return "";
  const hour = Number(time.slice(0, 2));
  return `${hour % 12 || 12}:${time.slice(3)} ${hour < 12 ? "AM" : "PM"}`;
}

function addCell(row, text, { tag = "td", span = 1, rows = 1, className = "" } = {}) {
  const cell = document.createElement(tag);
  cell.textContent = text;
  cell.colSpan = span;
  cell.rowSpan = rows;
  cell.className = className;
  row.append(cell);
}

function renderTable() {
  const people = allPeople();
  const names = document.createElement("tr");
  const checks = document.createElement("tr");
  addCell(names, "Date", { tag: "th", rows: 2 });
  for (const name of people) {
    addCell(names, name, { tag: "th", span: 2 });
    addCell(checks, "Check-in", { tag: "th" });
    addCell(checks, "Check-out", { tag: "th" });
  }
  $("head").replaceChildren(names, checks);

  const days = buildDays().reverse(); // newest first
  const rows = days.map((day) => {
    const row = document.createElement("tr");
    addCell(row, shortDate(day.date));
    if (day.label) {
      row.className = "block";
      addCell(row, day.label, { span: people.length * 2 });
    } else {
      for (const entry of day.cells) {
        const className = entry?.waiting ? "waiting" : "";
        addCell(row, displayTime(entry?.start), { className });
        addCell(row, displayTime(entry?.end), { className });
      }
    }
    return row;
  });
  if (!rows.length) {
    const row = document.createElement("tr");
    addCell(row, "No entries yet.", { span: people.length * 2 + 1 });
    rows.push(row);
  }
  $("rows").replaceChildren(...rows);
  $("download").disabled = !days.length;
}

function render() {
  const thisMonth = today().slice(0, 7);
  const selected = $("month").options.length ? $("month").value : thisMonth;
  const months = [...new Set([thisMonth, ...allEntries().map((entry) => entry.date.slice(0, 7))])]
    .sort().reverse();
  $("month").replaceChildren(new Option("All", ""), ...months.map((m) => new Option(m, m)));
  $("month").value = selected;
  $("names").replaceChildren(...allPeople().map((name) => new Option(name, name)));
  renderTable();
}

// Reads "9", "930" or "9:30" plus AM/PM as 24-hour "09:30". Returns null if it is not a time.
function readTime(id) {
  const text = $(id).value.trim();
  if (!text) return "";
  const match = text.match(/^(\d{1,2})(?::?([0-5]\d))?$/);
  let hour = match ? Number(match[1]) : 0;
  if (hour < 1 || hour > 23) return null;
  if (hour <= 12) hour = (hour % 12) + ($(`${id}Period`).value === "PM" ? 12 : 0);
  return `${String(hour).padStart(2, "0")}:${match[2] || "00"}`;
}

function showTime(id, time, defaultPeriod) {
  const hour = Number(time.slice(0, 2));
  $(id).value = time ? `${hour % 12 || 12}:${time.slice(3)}` : "";
  $(`${id}Period`).value = time ? (hour < 12 ? "AM" : "PM") : defaultPeriod;
}

// Show the saved times when this person already has an entry for this date.
function fillTimes() {
  const key = entryKey({ date: $("date").value, name: $("name").value.trim() });
  const entry = allEntries().find((e) => entryKey(e) === key);
  showTime("start", entry?.start || "", "AM");
  showTime("end", entry?.end || "", "PM");
  timesEdited = false;
}

function showPinForm(message) {
  $("app").hidden = true;
  $("pinForm").hidden = false;
  showMessage(message, true);
}

function showApp() {
  $("pinForm").hidden = true;
  $("app").hidden = false;
  $("name").value = localStorage.getItem("attendanceName") || "";
  $("date").value = today();
  render();
  fillTimes();
}

// Runs in the background: uploads waiting entries in order, or just refreshes the table.
async function sync() {
  if (syncing) return;
  syncing = true;
  clearTimeout(retryTimer);
  const uploading = pending.length > 0;
  let rejected = "";
  try {
    do {
      const entry = pending[0];
      if (entry) showMessage("Saved on this device. Uploading…");
      try {
        await callApi(entry ? { action: "save", ...entry } : { action: "list" });
      } catch (error) {
        // Only drop an entry the script says is invalid. Keep it for any other error.
        if (!entry || !/^(Choose|Enter|End time)/.test(error.message)) throw error;
        rejected = `Not saved (${entry.name}, ${entry.date}): ${error.message}`;
      }
      if (entry) {
        pending.shift();
        storePending();
      }
      render();
      if (!timesEdited) fillTimes();
    } while (pending.length);
    if (rejected) showMessage(rejected, true);
    else showMessage(uploading ? "Uploaded to the Google Sheet." : "");
  } catch (error) {
    if (error.message === "Wrong PIN.") {
      localStorage.removeItem("attendancePin");
      localStorage.removeItem("attendanceEntries");
      entries = [];
      showPinForm(error.message);
    } else {
      showMessage(pending.length
        ? "Not uploaded yet. Your entry is kept on this device and will retry automatically."
        : "Could not refresh the table. Retrying automatically.", true);
      retryTimer = setTimeout(sync, RETRY_MS);
    }
  } finally {
    syncing = false;
  }
}

// The PIN has to be checked online once. After that the page opens straight away.
async function checkPin() {
  const button = $("pinForm").querySelector("button");
  button.disabled = true;
  showMessage("Checking PIN…");
  try {
    await callApi({ action: "list" });
    localStorage.setItem("attendancePin", pin);
    showMessage("");
    showApp();
    if (pending.length) sync();
  } catch (error) {
    showMessage(error.message, true);
  } finally {
    button.disabled = false;
  }
}

function save() {
  const typedName = $("name").value.trim().replace(/\s+/g, " ");
  const known = allPeople().find((name) => name.toLowerCase() === typedName.toLowerCase());
  const entry = {
    name: known || typedName,
    date: $("date").value,
    start: readTime("start"),
    end: readTime("end"),
  };
  // Same rule as the Apps Script, so mistakes show immediately.
  if (!/^\p{L}[\p{L}\p{M} .'’-]{0,49}$/u.test(entry.name)) {
    showMessage("Enter a valid name (letters only).", true);
    return;
  }
  if (!entry.start || entry.end === null) {
    showMessage("Enter times like 9:00 or 9:30.", true);
    return;
  }
  if (entry.end && entry.end <= entry.start) {
    showMessage("End time must be after start time.", true);
    return;
  }
  // Replace an older waiting version, unless it is the one being uploaded right now.
  pending = pending.filter(
    (other, i) => (syncing && i === 0) || entryKey(other) !== entryKey(entry));
  pending.push(entry);
  storePending();
  localStorage.setItem("attendanceName", entry.name);
  render();
  fillTimes();
  showMessage("Saved on this device. Uploading…");
  sync();
}

function loadExcelLibrary() {
  if (window.ExcelJS) return Promise.resolve();
  return new Promise((resolve, reject) => {
    const script = document.createElement("script");
    script.src = EXCEL_LIBRARY;
    script.onload = resolve;
    script.onerror = () => reject(new Error("Could not load the Excel download. Try again."));
    document.head.append(script);
  });
}

// Same layout as the table: two columns per person, with weekends as coloured blocks.
async function downloadExcel() {
  try {
    await loadExcelLibrary();
    const people = allPeople();
    const days = buildDays();
    const lastCol = people.length * 2 + 1;
    const book = new ExcelJS.Workbook();
    const sheet = book.addWorksheet("Attendance", { views: [{ state: "frozen", ySplit: 2 }] });
    const fill = (color) => ({ type: "pattern", pattern: "solid", fgColor: { argb: color } });
    const centered = { horizontal: "center", vertical: "middle" };
    const line = { style: "thin" };

    sheet.addRow(["Date", ...people.flatMap((name) => [name, ""])]);
    sheet.addRow(["", ...people.flatMap(() => ["Check-in", "Check-out"])]);
    for (let col = 1; col <= lastCol; col++) {
      sheet.getColumn(col).width = 12;
      for (const row of [1, 2]) {
        const cell = sheet.getCell(row, col);
        cell.fill = fill("FFDAEEF3");
        cell.alignment = centered;
        cell.border = { top: line, bottom: line, left: line, right: line };
      }
    }
    sheet.mergeCells(1, 1, 2, 1);
    people.forEach((_, i) => sheet.mergeCells(1, 2 + i * 2, 1, 3 + i * 2));

    // Excel stores a time as a fraction of a day.
    const excelTime = (time) =>
      (time ? (Number(time.slice(0, 2)) * 60 + Number(time.slice(3))) / 1440 : null);
    for (const day of days) {
      const times = day.cells.flatMap((entry) => [excelTime(entry?.start), excelTime(entry?.end)]);
      const row = sheet.addRow([new Date(`${day.date}T00:00:00Z`), ...times]);
      row.getCell(1).numFmt = "d-mmm";
      row.getCell(1).alignment = { horizontal: "left" };
      for (let col = 2; col <= lastCol; col++) {
        row.getCell(col).numFmt = "h:mm AM/PM";
        row.getCell(col).alignment = centered;
      }
    }
    // Merge neighbouring days that share a label, such as Saturday and Sunday.
    for (let i = 0; i < days.length; i++) {
      const { label } = days[i];
      if (!label) continue;
      const first = i;
      while (days[i + 1]?.label === label) i++;
      for (let row = first + 3; row <= i + 3; row++) {
        for (let col = 1; col <= lastCol; col++) sheet.getCell(row, col).fill = fill("FFE6B8B7");
      }
      sheet.mergeCells(first + 3, 2, i + 3, lastCol);
      sheet.getCell(first + 3, 2).value = label;
    }

    const link = document.createElement("a");
    link.href = URL.createObjectURL(new Blob([await book.xlsx.writeBuffer()]));
    link.download = `attendance-${$("month").value || "all"}.xlsx`;
    link.click();
    setTimeout(() => URL.revokeObjectURL(link.href), 10000);
  } catch (error) {
    showMessage(error.message, true);
  }
}

$("pinForm").addEventListener("submit", (event) => {
  event.preventDefault();
  pin = $("pin").value;
  checkPin();
});
$("entryForm").addEventListener("submit", (event) => {
  event.preventDefault();
  save();
});
$("name").addEventListener("change", fillTimes);
$("date").addEventListener("change", fillTimes);
for (const id of ["start", "startPeriod", "end", "endPeriod"]) {
  $(id).addEventListener("input", () => { timesEdited = true; });
}
$("month").addEventListener("change", renderTable);
$("download").addEventListener("click", downloadExcel);

window.addEventListener("online", () => {
  if (!$("app").hidden) sync();
});
// Warn before closing only when an upload has failed and is waiting to retry.
window.addEventListener("beforeunload", (event) => {
  if (pending.length && !syncing) event.preventDefault();
});

if (!API_URL) {
  showMessage("Setup needed: add your Apps Script URL to config.js (see SETUP.md).", true);
} else if (pin) {
  showApp();
  sync();
} else {
  $("pinForm").hidden = false;
}
