/* ==========================================================
   SMART IV INFUSION MANAGEMENT PORTAL  -  script.js
   This file is the "brain" of the website.
   It: 1) connects to Firebase  2) loads patient records
       3) searches records      4) draws graphs
       5) creates CSV files for Excel.
   Read the comments (lines starting with //) to understand each part.
   ========================================================== */


/* ==========================================================
   PART 1: FIREBASE SETTINGS  (YOU PASTE YOUR OWN HERE)
   Replace everything from "const firebaseConfig = {" down to the
   closing "};" with the code copied from the Firebase website.
   While the words PASTE_YOUR... are still here, the portal runs in
   "sample data" mode using the built-in records in PART 2.
   ========================================================== */
const firebaseConfig = {
  apiKey: "AIzaSyB5Gt3vJzLp3pciWVPt1_H0zLCC8WD-iU0",
  authDomain: "smart-iv-portal.firebaseapp.com",
  databaseURL: "https://smart-iv-portal-default-rtdb.asia-southeast1.firebasedatabase.app",
  projectId: "smart-iv-portal",
  storageBucket: "smart-iv-portal.firebasestorage.app",
  messagingSenderId: "709792798280",
  appId: "1:709792798280:web:39ba992ccc763514a22a7d"
};


/* ==========================================================
   PART 2: BUILT-IN SAMPLE RECORDS (fictional)
   Used only when Firebase is not set up yet or cannot be reached.
   The same data is in sample-data.json, which you import into Firebase.
   ========================================================== */
const SAMPLE_PATIENTS = {
  "P001": {
    "name": "Ayesha Khan",
    "sessions": {
      "S1001": {
        "initialVolume": 500,
        "totalDelivered": 492.6,
        "averageFlowRate": 82.1,
        "date": "2026-11-03 09:15",
        "status": "Completed",
        "readings": [
          { "t": 0, "flow": 81.8 },
          { "t": 30, "flow": 83.5 },
          { "t": 60, "flow": 89.6 },
          { "t": 90, "flow": 82.0 },
          { "t": 120, "flow": 82.7 },
          { "t": 150, "flow": 84.0 },
          { "t": 180, "flow": 77.4 },
          { "t": 210, "flow": 82.8 },
          { "t": 240, "flow": 84.7 },
          { "t": 270, "flow": 87.4 },
          { "t": 300, "flow": 75.9 },
          { "t": 330, "flow": 79.3 },
          { "t": 360, "flow": 75.8 }
        ]
      },
      "S1002": {
        "initialVolume": 250,
        "totalDelivered": 246.2,
        "averageFlowRate": 70.7,
        "date": "2026-11-17 14:40",
        "status": "Completed",
        "readings": [
          { "t": 0, "flow": 73.4 },
          { "t": 30, "flow": 71.8 },
          { "t": 60, "flow": 62.8 },
          { "t": 90, "flow": 75.8 },
          { "t": 120, "flow": 75.6 },
          { "t": 150, "flow": 71.3 },
          { "t": 180, "flow": 70.8 },
          { "t": 210, "flow": 64.4 }
        ]
      }
    }
  },
  "P002": {
    "name": "Bilal Ahmed",
    "sessions": {
      "S1003": {
        "initialVolume": 500,
        "totalDelivered": 176.9,
        "averageFlowRate": 59.5,
        "date": "2026-11-05 11:00",
        "status": "Stopped early",
        "readings": [
          { "t": 0, "flow": 62.6 },
          { "t": 30, "flow": 56.7 },
          { "t": 60, "flow": 58.4 },
          { "t": 90, "flow": 59.0 },
          { "t": 120, "flow": 56.4 },
          { "t": 150, "flow": 61.8 },
          { "t": 180, "flow": 61.5 }
        ]
      },
      "S1004": {
        "initialVolume": 500,
        "totalDelivered": 492.6,
        "averageFlowRate": 82.4,
        "date": "2026-11-19 10:20",
        "status": "Completed",
        "readings": [
          { "t": 0, "flow": 86.1 },
          { "t": 30, "flow": 80.9 },
          { "t": 60, "flow": 82.8 },
          { "t": 90, "flow": 80.5 },
          { "t": 120, "flow": 83.2 },
          { "t": 150, "flow": 79.9 },
          { "t": 180, "flow": 77.0 },
          { "t": 210, "flow": 88.6 },
          { "t": 240, "flow": 88.5 },
          { "t": 270, "flow": 86.0 },
          { "t": 300, "flow": 83.9 },
          { "t": 330, "flow": 77.6 },
          { "t": 360, "flow": 76.2 }
        ]
      },
      "S1005": {
        "initialVolume": 250,
        "totalDelivered": 188.0,
        "averageFlowRate": 63.5,
        "date": "2026-12-02 16:05",
        "status": "Alert raised",
        "readings": [
          { "t": 0, "flow": 68.7 },
          { "t": 30, "flow": 79.2 },
          { "t": 60, "flow": 0.0 },
          { "t": 90, "flow": 0.0 },
          { "t": 120, "flow": 73.5 },
          { "t": 150, "flow": 142.9 },
          { "t": 180, "flow": 80.4 }
        ]
      }
    }
  },
  "P003": {
    "name": "Sana Malik",
    "sessions": {
      "S1006": {
        "initialVolume": 100,
        "totalDelivered": 98.5,
        "averageFlowRate": 32.6,
        "date": "2026-11-10 08:30",
        "status": "Completed",
        "readings": [
          { "t": 0, "flow": 30.9 },
          { "t": 30, "flow": 35.6 },
          { "t": 60, "flow": 29.8 },
          { "t": 90, "flow": 32.0 },
          { "t": 120, "flow": 34.1 },
          { "t": 150, "flow": 32.3 },
          { "t": 180, "flow": 33.2 }
        ]
      },
      "S1007": {
        "initialVolume": 500,
        "totalDelivered": 367.8,
        "averageFlowRate": 107.9,
        "date": "2026-11-24 13:10",
        "status": "Alert raised",
        "readings": [
          { "t": 0, "flow": 127.4 },
          { "t": 30, "flow": 119.1 },
          { "t": 60, "flow": 0.0 },
          { "t": 90, "flow": 0.0 },
          { "t": 120, "flow": 120.9 },
          { "t": 150, "flow": 133.5 },
          { "t": 180, "flow": 233.9 },
          { "t": 210, "flow": 128.2 }
        ]
      }
    }
  },
  "P004": {
    "name": "Hamza Tariq",
    "sessions": {
      "S1008": {
        "initialVolume": 250,
        "totalDelivered": 246.2,
        "averageFlowRate": 81.1,
        "date": "2026-11-12 15:45",
        "status": "Completed",
        "readings": [
          { "t": 0, "flow": 75.1 },
          { "t": 30, "flow": 87.2 },
          { "t": 60, "flow": 77.0 },
          { "t": 90, "flow": 83.3 },
          { "t": 120, "flow": 81.5 },
          { "t": 150, "flow": 77.3 },
          { "t": 180, "flow": 86.2 }
        ]
      },
      "S1009": {
        "initialVolume": 500,
        "totalDelivered": 191.3,
        "averageFlowRate": 64.1,
        "date": "2026-12-05 09:50",
        "status": "Stopped early",
        "readings": [
          { "t": 0, "flow": 66.1 },
          { "t": 30, "flow": 59.3 },
          { "t": 60, "flow": 63.2 },
          { "t": 90, "flow": 60.5 },
          { "t": 120, "flow": 61.3 },
          { "t": 150, "flow": 70.3 },
          { "t": 180, "flow": 68.1 }
        ]
      }
    }
  },
  "P005": {
    "name": "Fatima Zahra",
    "sessions": {
      "S1010": {
        "initialVolume": 500,
        "totalDelivered": 492.4,
        "averageFlowRate": 89.2,
        "date": "2026-11-28 12:25",
        "status": "Completed",
        "readings": [
          { "t": 0, "flow": 85.8 },
          { "t": 30, "flow": 96.2 },
          { "t": 60, "flow": 84.1 },
          { "t": 90, "flow": 87.4 },
          { "t": 120, "flow": 95.6 },
          { "t": 150, "flow": 91.8 },
          { "t": 180, "flow": 82.2 },
          { "t": 210, "flow": 98.0 },
          { "t": 240, "flow": 84.2 },
          { "t": 270, "flow": 85.0 },
          { "t": 300, "flow": 94.2 },
          { "t": 330, "flow": 86.2 }
        ]
      },
      "S1011": {
        "initialVolume": 250,
        "totalDelivered": 246.2,
        "averageFlowRate": 61.4,
        "date": "2026-12-08 17:35",
        "status": "Completed",
        "readings": [
          { "t": 0, "flow": 60.0 },
          { "t": 30, "flow": 57.2 },
          { "t": 60, "flow": 57.4 },
          { "t": 90, "flow": 63.6 },
          { "t": 120, "flow": 59.3 },
          { "t": 150, "flow": 63.8 },
          { "t": 180, "flow": 60.9 },
          { "t": 210, "flow": 62.0 },
          { "t": 240, "flow": 68.3 }
        ]
      },
      "S1012": {
        "initialVolume": 100,
        "totalDelivered": 47.0,
        "averageFlowRate": 15.7,
        "date": "2026-12-12 10:05",
        "status": "Stopped early",
        "readings": [
          { "t": 0, "flow": 15.8 },
          { "t": 30, "flow": 16.7 },
          { "t": 60, "flow": 14.6 },
          { "t": 90, "flow": 14.5 },
          { "t": 120, "flow": 16.9 },
          { "t": 150, "flow": 16.6 },
          { "t": 180, "flow": 14.8 }
        ]
      }
    }
  }
};


/* ==========================================================
   PART 3: VARIABLES THE WHOLE PROGRAM SHARES
   ========================================================== */
let patients = [];          // the list of patients (each has a list of sessions)
let dataSource = "sample";  // "firebase" or "sample"
let flowChart = null;       // the three Chart.js graphs (kept so we can redraw them)
let compareChart = null;
let detailChart = null;

const TEAL = "#0f8b8d";
const TEAL_FILL = "rgba(15, 139, 141, 0.15)";
const CHARCOAL = "#2b3035";


/* ==========================================================
   PART 4: SMALL HELPER FUNCTIONS
   ========================================================== */

// Shortcut: $("name") means document.getElementById("name")
function $(id) { return document.getElementById(id); }

// Makes text safe before putting it inside HTML (stops "<script>" tricks in database data)
function esc(value) {
  return String(value === undefined || value === null ? "" : value).replace(/[&<>"']/g, function (c) {
    return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
  });
}

// Number with fixed decimals, e.g. fmt(82.123) -> "82.1"
function fmt(n, decimals) {
  if (decimals === undefined) decimals = 1;
  return Number(n).toFixed(decimals);
}

// Coloured label for a session status
function statusBadge(status) {
  let css = "badge-neutral";
  if (status === "Completed") css = "badge-ok";
  else if (status === "Stopped early") css = "badge-warn";
  else if (status === "Alert raised") css = "badge-alert";
  return '<span class="badge ' + css + '">' + esc(status) + "</span>";
}

// Returns every session of every patient as one flat list
function allSessions() {
  let list = [];
  patients.forEach(function (p) { list = list.concat(p.sessions); });
  return list;
}

// Works out cumulative volume (mL) after each reading:
// volume added = flow (mL/min) x time gap (s) / 60
function cumulativeVolumes(readings) {
  let total = 0;
  return readings.map(function (r, i) {
    if (i > 0) total += r.flow * (r.t - readings[i - 1].t) / 60;
    return total;
  });
}


/* ==========================================================
   PART 5: TURNING FIREBASE DATA INTO A TIDY LIST
   Firebase gives us nested objects. We convert them to simple lists.
   ========================================================== */

function normalizeReadings(raw) {
  if (!raw) return [];
  // Firebase may give an array OR an object with keys 0,1,2... so handle both
  const list = Array.isArray(raw) ? raw : Object.values(raw);
  return list
    .filter(function (r) { return r; })
    .map(function (r) { return { t: Number(r.t) || 0, flow: Number(r.flow) || 0 }; })
    .sort(function (a, b) { return a.t - b.t; });
}

function normalizePatients(raw) {
  const result = [];
  Object.keys(raw).forEach(function (patientId) {
    const p = raw[patientId] || {};
    const sessionsRaw = p.sessions || {};
    const sessions = Object.keys(sessionsRaw).map(function (sessionId) {
      const s = sessionsRaw[sessionId] || {};
      return {
        id: sessionId,
        patientId: patientId,
        patientName: p.name || "(no name)",
        initialVolume: Number(s.initialVolume) || 0,
        totalDelivered: Number(s.totalDelivered) || 0,
        averageFlowRate: Number(s.averageFlowRate) || 0,
        date: String(s.date || ""),
        status: s.status || "Unknown",
        readings: normalizeReadings(s.readings)
      };
    });
    sessions.sort(function (a, b) { return a.date.localeCompare(b.date); }); // oldest first
    result.push({ id: patientId, name: p.name || "(no name)", sessions: sessions });
  });
  result.sort(function (a, b) { return a.id.localeCompare(b.id); });
  return result;
}


/* ==========================================================
   PART 6: LOADING DATA (Firebase first, sample data as backup)
   ========================================================== */

// Has the user pasted real Firebase settings yet?
function isFirebaseConfigured() {
  return String(firebaseConfig.apiKey).indexOf("PASTE") !== 0 &&
         String(firebaseConfig.databaseURL).indexOf("PASTE") !== 0;
}

// Updates the coloured pill (top right) and the message on the dashboard
function setStatus(kind, pillText, message) {
  const pill = $("source-pill");
  pill.className = "status-pill status-" + kind;
  pill.textContent = pillText;
  $("data-message").textContent = message;
}

// Switch to built-in sample records
function useSampleData(kind, message) {
  patients = normalizePatients(SAMPLE_PATIENTS);
  dataSource = "sample";
  setStatus(kind, "Sample data", message);
  refreshAllViews();
}

// Main loading function. Returns a "promise" (a result that arrives a moment later).
function loadData() {
  setStatus("loading", "Loading...", "Loading records...");

  if (!isFirebaseConfigured()) {
    useSampleData("sample", "Firebase is not set up yet, so built-in sample records are shown. " +
      "Paste your Firebase settings into script.js (PART 1) to use the real database.");
    return Promise.resolve();
  }
  if (typeof firebase === "undefined") {
    useSampleData("error", "The Firebase library did not load (check your internet connection). Showing sample records.");
    return Promise.resolve();
  }

  try {
    if (!firebase.apps.length) firebase.initializeApp(firebaseConfig);
  } catch (err) {
    useSampleData("error", "Firebase settings problem: " + err.message + ". Showing sample records.");
    return Promise.resolve();
  }

  const started = Date.now();
  // Read everything under "patients" once
  const readRequest = firebase.database().ref("patients").once("value");
  // If nothing comes back in 10 seconds, give up and tell the user
  const timeout = new Promise(function (resolve, reject) {
    setTimeout(function () { reject(new Error("no answer after 10 seconds - check databaseURL")); }, 10000);
  });

  return Promise.race([readRequest, timeout]).then(function (snapshot) {
    const raw = snapshot.val();
    if (!raw) {
      useSampleData("sample", "Connected to Firebase, but the database is empty. Import sample-data.json " +
        "(see the tutorial). Showing built-in samples meanwhile.");
      return;
    }
    patients = normalizePatients(raw);
    dataSource = "firebase";
    const count = allSessions().length;
    setStatus("ok", "Firebase connected",
      "Read OK: " + patients.length + " patients and " + count + " sessions loaded from Firebase in " +
      (Date.now() - started) + " ms.");
    refreshAllViews();
  }).catch(function (err) {
    useSampleData("error", "Could not read Firebase: " + err.message + ". Showing sample records.");
  });
}


/* ==========================================================
   PART 7: PAGE NAVIGATION (Dashboard / Records / Reports / About)
   The address bar ends with #home, #records, #reports or #about.
   ========================================================== */

function showPage(name) {
  document.querySelectorAll(".page").forEach(function (p) {
    p.classList.toggle("active", p.id === "page-" + name);
  });
  document.querySelectorAll(".nav-link").forEach(function (a) {
    a.classList.toggle("active", a.dataset.page === name);
  });
  window.scrollTo(0, 0);
  if (name === "reports") renderReports();   // graphs must be drawn while the page is visible
}

function showPageFromHash() {
  const name = location.hash.replace("#", "") || "home";
  const valid = ["home", "records", "reports", "about"];
  showPage(valid.indexOf(name) >= 0 ? name : "home");
}


/* ==========================================================
   PART 8: DASHBOARD (Page 1)
   ========================================================== */

function updateDashboard() {
  const sessions = allSessions();
  let total = 0;
  let flowSum = 0;
  sessions.forEach(function (s) { total += s.totalDelivered; flowSum += s.averageFlowRate; });

  $("stat-patients").textContent = patients.length;
  $("stat-sessions").textContent = sessions.length;
  $("stat-delivered").textContent = fmt(total, 1) + " mL";
  $("stat-avgflow").textContent = fmt(sessions.length ? flowSum / sessions.length : 0, 1) + " mL/min";

  // Table of the 5 newest sessions
  const newest = sessions.slice().sort(function (a, b) { return b.date.localeCompare(a.date); }).slice(0, 5);
  $("recent-body").innerHTML = newest.map(function (s) {
    return "<tr><td>" + esc(s.date) + "</td><td>" + esc(s.patientId) + "</td><td>" + esc(s.patientName) +
           "</td><td>" + esc(s.id) + "</td><td>" + fmt(s.totalDelivered) + " mL</td><td>" +
           statusBadge(s.status) + "</td></tr>";
  }).join("");
}


/* ==========================================================
   PART 9: PATIENT RECORDS SEARCH (Page 2)
   ========================================================== */

// Runs when the user presses Search
function handleSearch(event) {
  event.preventDefault();  // stop the page from reloading

  const idText = $("search-id").value.trim().toUpperCase();
  // lower-case and squeeze extra spaces so "ayesha   KHAN" still matches
  const nameText = $("search-name").value.trim().replace(/\s+/g, " ").toLowerCase();
  const msg = $("search-message");

  $("result-area").classList.add("hidden");

  if (idText === "" || nameText === "") {
    msg.className = "message error";
    msg.textContent = "Please enter BOTH the Patient ID and the patient name.";
    return;
  }

  // The ID and the name must BOTH match the same patient
  const found = patients.find(function (p) {
    return p.id.toUpperCase() === idText && p.name.toLowerCase() === nameText;
  });

  if (!found) {
    msg.className = "message error";
    msg.textContent = "No record found. The Patient ID and name must both match exactly.";
    return;
  }

  msg.className = "message good";
  msg.textContent = "Record found.";
  showPatientResult(found);
}

function showPatientResult(p) {
  $("result-title").textContent = p.name + " (" + p.id + ")";
  $("result-sub").textContent = p.sessions.length + " infusion session(s) on record. Newest first.";

  const rows = p.sessions.slice().sort(function (a, b) { return b.date.localeCompare(a.date); });
  $("sessions-body").innerHTML = rows.map(function (s) {
    return "<tr><td>" + esc(s.id) + "</td><td>" + esc(s.date) + "</td><td>" + fmt(s.initialVolume, 0) +
           " mL</td><td>" + fmt(s.totalDelivered) + " mL</td><td>" + fmt(s.averageFlowRate) +
           " mL/min</td><td>" + statusBadge(s.status) + '</td><td><button type="button" ' +
           'class="btn btn-light btn-small view-btn" data-pid="' + esc(s.patientId) + '" data-sid="' +
           esc(s.id) + '">View details</button></td></tr>';
  }).join("");

  $("result-area").classList.remove("hidden");
}

function clearSearch() {
  $("search-id").value = "";
  $("search-name").value = "";
  $("search-message").textContent = "";
  $("search-message").className = "message";
  $("result-area").classList.add("hidden");
}


/* ==========================================================
   PART 10: SESSION DETAILS POP-UP
   ========================================================== */

function findSession(patientId, sessionId) {
  const p = patients.find(function (x) { return x.id === patientId; });
  if (!p) return null;
  return p.sessions.find(function (s) { return s.id === sessionId; }) || null;
}

function openSessionDetails(patientId, sessionId) {
  const s = findSession(patientId, sessionId);
  if (!s) return;

  const flows = s.readings.map(function (r) { return r.flow; });
  const duration = s.readings.length ? s.readings[s.readings.length - 1].t : 0;
  const maxFlow = flows.length ? Math.max.apply(null, flows) : 0;
  const minFlow = flows.length ? Math.min.apply(null, flows) : 0;

  const items = [
    ["Patient", s.patientName + " (" + s.patientId + ")"],
    ["Session ID", s.id],
    ["Date & time", s.date],
    ["Starting volume", fmt(s.initialVolume, 0) + " mL"],
    ["Total delivered", fmt(s.totalDelivered) + " mL"],
    ["Remaining in bag", fmt(Math.max(0, s.initialVolume - s.totalDelivered)) + " mL"],
    ["Average flow rate", fmt(s.averageFlowRate) + " mL/min"],
    ["Highest / lowest flow", fmt(maxFlow) + " / " + fmt(minFlow) + " mL/min"],
    ["Duration", duration + " s (" + s.readings.length + " readings)"]
  ];
  $("modal-title").textContent = "Session " + s.id + " - details";
  $("modal-grid").innerHTML = items.map(function (it) {
    return '<div class="detail-item"><span>' + esc(it[0]) + "</span><strong>" + esc(it[1]) + "</strong></div>";
  }).join("");
  $("modal-readings").innerHTML = readingsRows(s.readings);

  $("modal").classList.remove("hidden");   // show the pop-up first, then draw the graph in it
  detailChart = drawFlowChart("detailChart", detailChart, s.readings);
}

function closeModal() { $("modal").classList.add("hidden"); }

// Builds the <tr> rows for a readings table
function readingsRows(readings) {
  if (!readings.length) return '<tr><td colspan="3">No readings stored for this session.</td></tr>';
  const cum = cumulativeVolumes(readings);
  return readings.map(function (r, i) {
    return "<tr><td>" + r.t + "</td><td>" + fmt(r.flow) + "</td><td>" + fmt(cum[i]) + "</td></tr>";
  }).join("");
}


/* ==========================================================
   PART 11: GRAPHS (Chart.js)
   ========================================================== */

// Draws a "flow rate vs time" line graph. Returns the new chart object.
function drawFlowChart(canvasId, oldChart, readings) {
  if (oldChart) oldChart.destroy();                 // remove the previous graph first
  if (typeof Chart === "undefined") return null;    // graph library failed to load
  return new Chart($(canvasId), {
    type: "line",
    data: {
      labels: readings.map(function (r) { return r.t; }),
      datasets: [{
        label: "Flow rate (mL/min)",
        data: readings.map(function (r) { return r.flow; }),
        borderColor: TEAL,
        backgroundColor: TEAL_FILL,
        fill: true,
        tension: 0.25,
        pointRadius: 3
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: { legend: { display: false } },
      scales: {
        x: { title: { display: true, text: "Time (seconds)" } },
        y: { beginAtZero: true, title: { display: true, text: "Flow rate (mL/min)" } }
      }
    }
  });
}

// Bar graph: total delivered per session + line: average flow rate
function drawCompareChart(sessions) {
  if (compareChart) compareChart.destroy();
  if (typeof Chart === "undefined") return;
  compareChart = new Chart($("compareChart"), {
    data: {
      labels: sessions.map(function (s) { return s.id; }),
      datasets: [
        {
          type: "bar",
          label: "Total delivered (mL)",
          data: sessions.map(function (s) { return s.totalDelivered; }),
          backgroundColor: TEAL,
          yAxisID: "y"
        },
        {
          type: "line",
          label: "Average flow rate (mL/min)",
          data: sessions.map(function (s) { return s.averageFlowRate; }),
          borderColor: CHARCOAL,
          backgroundColor: CHARCOAL,
          tension: 0.2,
          yAxisID: "y1"
        }
      ]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: { legend: { position: "bottom" } },
      scales: {
        x: { title: { display: true, text: "Session ID" } },
        y: { beginAtZero: true, position: "left", title: { display: true, text: "Delivered (mL)" } },
        y1: { beginAtZero: true, position: "right", grid: { drawOnChartArea: false },
              title: { display: true, text: "Avg flow (mL/min)" } }
      }
    }
  });
}


/* ==========================================================
   PART 12: REPORTS AND ANALYTICS (Page 3)
   ========================================================== */

// Fill the "Patient" drop-down
function populateReportPatients() {
  const sel = $("report-patient");
  const previous = sel.value;
  sel.innerHTML = '<option value="ALL">All patients</option>' + patients.map(function (p) {
    return '<option value="' + esc(p.id) + '">' + esc(p.id) + " - " + esc(p.name) + "</option>";
  }).join("");
  const stillValid = previous === "ALL" || patients.some(function (p) { return p.id === previous; });
  sel.value = stillValid ? previous : (patients.length ? patients[0].id : "ALL");
  populateReportSessions();
}

// Sessions that belong to the chosen patient (or everyone)
function scopeSessions() {
  const pid = $("report-patient").value;
  const list = pid === "ALL" ? allSessions() :
    (patients.find(function (p) { return p.id === pid; }) || { sessions: [] }).sessions;
  return list.slice().sort(function (a, b) { return a.date.localeCompare(b.date); });
}

// Fill the "Session" drop-down
function populateReportSessions() {
  const showName = $("report-patient").value === "ALL";
  const sessions = scopeSessions();
  $("report-session").innerHTML = sessions.map(function (s) {
    const label = s.id + " - " + s.date + (showName ? " - " + s.patientName : "");
    return '<option value="' + esc(s.patientId + "|" + s.id) + '">' + esc(label) + "</option>";
  }).join("");
}

// The session picked in the Session drop-down (or null)
function selectedSession() {
  const value = $("report-session").value;
  if (!value) return null;
  const parts = value.split("|");
  return findSession(parts[0], parts[1]);
}

function renderReports() {
  const sessions = scopeSessions();
  const msg = $("report-message");

  if (!sessions.length) {
    msg.className = "message error";
    msg.textContent = "No sessions available for this selection.";
  } else {
    msg.className = "message";
    msg.textContent = "";
  }

  // Summary numbers for the selection
  let total = 0;
  let flowSum = 0;
  sessions.forEach(function (s) { total += s.totalDelivered; flowSum += s.averageFlowRate; });
  $("rep-sessions").textContent = sessions.length;
  $("rep-total").textContent = fmt(total, 1) + " mL";
  $("rep-avg").textContent = fmt(sessions.length ? flowSum / sessions.length : 0, 1) + " mL/min";

  // Session summaries table
  $("summary-body").innerHTML = sessions.map(function (s) {
    return "<tr><td>" + esc(s.patientName) + " (" + esc(s.patientId) + ")</td><td>" + esc(s.id) + "</td><td>" +
           esc(s.date) + "</td><td>" + fmt(s.initialVolume, 0) + "</td><td>" + fmt(s.totalDelivered) +
           "</td><td>" + fmt(s.averageFlowRate) + "</td><td>" + statusBadge(s.status) + "</td></tr>";
  }).join("");

  // Graphs and readings
  const chosen = selectedSession();
  const readings = chosen ? chosen.readings : [];
  flowChart = drawFlowChart("flowChart", flowChart, readings);
  drawCompareChart(sessions);
  $("readings-body").innerHTML = readingsRows(readings);
}


/* ==========================================================
   PART 13: EXPORT TO EXCEL (CSV files)
   A CSV file is plain text with commas between columns.
   Excel opens it as a normal spreadsheet.
   ========================================================== */

// Wraps a value in quotes if it contains a comma, quote or new line
function csvCell(value) {
  const text = String(value === undefined || value === null ? "" : value);
  return /[",\r\n]/.test(text) ? '"' + text.replace(/"/g, '""') + '"' : text;
}

// Builds the CSV text and makes the browser download it
function downloadCSV(filename, headers, rows) {
  const lines = [headers].concat(rows).map(function (row) {
    return row.map(csvCell).join(",");
  });
  // "\uFEFF" at the start helps Excel read the file correctly
  const csvText = "\uFEFF" + lines.join("\r\n");
  const blob = new Blob([csvText], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(function () { URL.revokeObjectURL(url); }, 1000);
}

function todayStamp() { return new Date().toISOString().slice(0, 10); }

// Export 1: one row per session (for the chosen patient or all patients)
function exportSummary() {
  const sessions = scopeSessions();
  if (!sessions.length) { alert("There are no sessions to export."); return; }
  const headers = ["Patient ID", "Patient Name", "Session ID", "Date and Time", "Starting Volume (mL)",
                   "Total Delivered (mL)", "Remaining Volume (mL)", "Average Flow Rate (mL/min)", "Status"];
  const rows = sessions.map(function (s) {
    return [s.patientId, s.patientName, s.id, s.date, fmt(s.initialVolume, 1), fmt(s.totalDelivered),
            fmt(Math.max(0, s.initialVolume - s.totalDelivered)), fmt(s.averageFlowRate), s.status];
  });
  downloadCSV("session_summaries_" + todayStamp() + ".csv", headers, rows);
}

// Rows for readings export
function readingRowsFor(sessionList) {
  const rows = [];
  sessionList.forEach(function (s) {
    const cum = cumulativeVolumes(s.readings);
    s.readings.forEach(function (r, i) {
      rows.push([s.patientId, s.patientName, s.id, s.date, r.t, fmt(r.flow), fmt(cum[i])]);
    });
  });
  return rows;
}
const READING_HEADERS = ["Patient ID", "Patient Name", "Session ID", "Session Date and Time",
                         "Time (s)", "Flow Rate (mL/min)", "Cumulative Delivered (mL)"];

// Export 2: readings of the session chosen in the drop-down
function exportSelectedReadings() {
  const s = selectedSession();
  if (!s || !s.readings.length) { alert("Please choose a session that has readings."); return; }
  downloadCSV("readings_" + s.patientId + "_" + s.id + ".csv", READING_HEADERS, readingRowsFor([s]));
}

// Export 3: every reading of every session
function exportAllReadings() {
  const rows = readingRowsFor(allSessions());
  if (!rows.length) { alert("There are no readings to export."); return; }
  downloadCSV("all_readings_" + todayStamp() + ".csv", READING_HEADERS, rows);
}


/* ==========================================================
   PART 14: START-UP
   Runs once when the page has finished loading:
   it connects each button to its function, then loads the data.
   ========================================================== */

function refreshAllViews() {
  updateDashboard();
  populateReportPatients();
  if ($("page-reports").classList.contains("active")) renderReports();
  // If a search result was on screen, hide it (the data may have changed)
  $("result-area").classList.add("hidden");
  $("search-message").textContent = "";
}

function startUp() {
  // Navigation
  window.addEventListener("hashchange", showPageFromHash);
  showPageFromHash();

  // Patient search
  $("search-form").addEventListener("submit", handleSearch);
  $("btn-clear").addEventListener("click", clearSearch);
  // One listener for all "View details" buttons (they are created later by the search)
  $("sessions-body").addEventListener("click", function (e) {
    const btn = e.target.closest(".view-btn");
    if (btn) openSessionDetails(btn.dataset.pid, btn.dataset.sid);
  });

  // Pop-up
  $("modal-close").addEventListener("click", closeModal);
  $("modal").addEventListener("click", function (e) { if (e.target === $("modal")) closeModal(); });
  document.addEventListener("keydown", function (e) { if (e.key === "Escape") closeModal(); });

  // Reports
  $("report-patient").addEventListener("change", function () { populateReportSessions(); renderReports(); });
  $("report-session").addEventListener("change", renderReports);
  $("btn-export-summary").addEventListener("click", exportSummary);
  $("btn-export-readings").addEventListener("click", exportSelectedReadings);
  $("btn-export-all").addEventListener("click", exportAllReadings);

  // Dashboard connection test
  $("btn-test").addEventListener("click", function () { loadData(); });

  loadData();
}

document.addEventListener("DOMContentLoaded", startUp);
