import { quotes } from './quotes.js';

const fileInput = document.getElementById('fileInput');
const sheetSelectorContainer = document.getElementById('sheetSelectorContainer');
const sheetSelector = document.getElementById('sheetSelector');
const tableContainer = document.getElementById('tableContainer');
const quoteContainer = document.getElementById('quoteContainer');
const srCheckbox = document.getElementById('srCheckbox'); // <-- NEW

let workbook, currentSheetName, fileName;

document.getElementById('year').textContent = new Date().getFullYear();

fileInput.addEventListener('change', handleFile);
sheetSelector.addEventListener('change', () => renderSheet(sheetSelector.value));

function handleFile(e) {
  const file = e.target.files[0];
  if (!file) return;
  fileName = file.name.replace(/\.xlsx$/i, '');
  const reader = new FileReader();
  reader.onload = (evt) => {
    const data = new Uint8Array(evt.target.result);
    workbook = XLSX.read(data, { type: 'array' });
    const sheetNames = workbook.SheetNames;
    if (sheetNames.length > 1) {
      sheetSelectorContainer.classList.remove('hidden');
      sheetSelector.innerHTML = sheetNames.map(n => `<option value="${n}">${n}</option>`).join('');
    } else {
      sheetSelectorContainer.classList.add('hidden');
    }
    renderSheet(sheetNames[0]);
  };
  reader.readAsArrayBuffer(file);
}

function renderSheet(name) {
  currentSheetName = name;
  const sheet = workbook.Sheets[name];
  let json = XLSX.utils.sheet_to_json(sheet, { defval: "" });
  if (json.length === 0) return;

  // Add Done column if not exists
  if (!Object.keys(json[0]).includes("Done")) {
    json.forEach(r => r["Done"] = false);
  }

  // Merge with existing stored CSV
  const csvData = localStorage.getItem("tasks_csv");
  let allRows = [];
  if (csvData) {
    allRows = parseCSV(csvData);
  }

  allRows = [...allRows, ...json];
  storeCSV(allRows);

  buildTable(allRows);
}

function buildTable(json) {
  if (!json.length) return;

  // Separate unfinished and finished
  const unchecked = json.filter(r => !r.Done);
  const checked = json.filter(r => r.Done);
  const ordered = [...unchecked, ...checked];

  // Decide headers dynamically
  let headers = Object.keys(ordered[0]);

  // Ensure Done is at the end
  headers = headers.filter(h => h !== "Done");
  headers.push("Done");

  // Add Sr. No. if checkbox selected
  if (srCheckbox.checked && !headers.includes("Sr. No.")) {
    headers = ["Sr. No.", ...headers];
  }

  const table = document.createElement("table");

  // Header
  const thead = document.createElement("thead");
  const tr = document.createElement("tr");
  headers.forEach(h => {
    const th = document.createElement("th");
    th.textContent = h;
    tr.appendChild(th);
  });
  thead.appendChild(tr);
  table.appendChild(thead);

  // Body
  const tbody = document.createElement("tbody");
  ordered.forEach((row, idx) => {
    const tr = document.createElement("tr");
    tr.classList.add("sequential");

    headers.forEach(h => {
      const td = document.createElement("td");
      if (h === "Sr. No.") {
        td.textContent = idx + 1;
      } else if (h === "Done") {
        const cb = document.createElement("input");
        cb.type = "checkbox";
        cb.checked = row[h] === true;
        cb.addEventListener("change", () => {
          const prev = row[h];
          row[h] = cb.checked;
          storeCSV(ordered);
          buildTable(ordered);
          if (!prev && row[h]) celebrate();
        });
        td.appendChild(cb);
      } else {
        td.textContent = row[h] ?? "";
      }
      tr.appendChild(td);
    });

    tbody.appendChild(tr);
  });
  table.appendChild(tbody);

  tableContainer.innerHTML = "";
  tableContainer.appendChild(table);

  storeCSV(ordered);
}

// --- CSV Handling ---
function storeCSV(json) {
  if (!json.length) return;
  let headers = Object.keys(json[0]);

  // Ensure Done last
  headers = headers.filter(h => h !== "Done");
  headers.push("Done");

  const rows = json.map(r => headers.map(h => r[h]).join(","));
  const csv = [headers.join(","), ...rows].join("\n");

  localStorage.setItem("tasks_csv", csv);
}

function parseCSV(csv) {
  const lines = csv.split("\n").filter(Boolean);
  const headers = lines[0].split(",");
  return lines.slice(1).map(line => {
    const values = line.split(",");
    const row = {};
    headers.forEach((h, i) => {
      if (h === "Done") {
        row[h] = values[i] === "true";
      } else {
        row[h] = values[i];
      }
    });
    return row;
  });
}

// --- Celebration ---
function celebrate() {
  const colorPalette = [
    '#1E90FF', '#FFD700', '#FF4500', '#32CD32', '#FF69B4',
    '#7B68EE', '#00CED1', '#FF1493', '#ADFF2F', '#FFA500',
    '#00FF7F', '#FF6347', '#BA55D3', '#40E0D0', '#FF00FF', '#00BFFF'
  ];

  // Central burst
  confetti({
    particleCount: 200,
    spread: 120,
    origin: { x: 0.5, y: 0.5 },
    colors: colorPalette,
    scalar: 1.2
  });

  // Side fireworks
  setTimeout(() => {
    confetti({ particleCount: 100, angle: 60, spread: 70, origin: { x: 0, y: 0.7 }, colors: colorPalette });
    confetti({ particleCount: 100, angle: 120, spread: 70, origin: { x: 1, y: 0.7 }, colors: colorPalette });
  }, 250);

  // Gentle rain
  let duration = 1.5 * 1000;
  let animationEnd = Date.now() + duration;
  (function frame() {
    let timeLeft = animationEnd - Date.now();
    if (timeLeft <= 0) return;
    confetti({
      particleCount: 6,
      startVelocity: 25,
      origin: { x: Math.random(), y: 0 },
      colors: colorPalette,
      gravity: 1.2,
      scalar: 0.9,
      drift: Math.random() - 0.5
    });
    requestAnimationFrame(frame);
  })();

  // Motivational quote popup
  const q = quotes[Math.floor(Math.random() * quotes.length)];
  quoteContainer.textContent = q;
  quoteContainer.style.display = "block";
  quoteContainer.style.animation = "fadeInScale 0.5s ease";
  setTimeout(() => {
    quoteContainer.style.display = "none";
  }, 5000);
}

// --- On page load: restore from localStorage if CSV exists ---
window.addEventListener("DOMContentLoaded", () => {
  const csvData = localStorage.getItem("tasks_csv");
  if (csvData) {
    const json = parseCSV(csvData);
    buildTable(json);
  }
});

// --- Optional Reset Button ---
const resetBtn = document.getElementById("resetBtn");
if (resetBtn) {
  resetBtn.addEventListener("click", () => {
    localStorage.removeItem("tasks_csv");
    tableContainer.innerHTML = "";
    alert("Progress cleared! Reload to start fresh.");
  });
}
