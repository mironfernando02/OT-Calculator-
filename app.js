import { initializeApp } from "https://www.gstatic.com/firebasejs/10.12.2/firebase-app.js";
import {
  getAuth,
  signInWithEmailAndPassword,
  onAuthStateChanged,
  signOut
} from "https://www.gstatic.com/firebasejs/10.12.2/firebase-auth.js";
import {
  getFirestore,
  collection,
  doc,
  setDoc,
  getDocs,
  deleteDoc,
  query,
  where,
  orderBy
} from "https://www.gstatic.com/firebasejs/10.12.2/firebase-firestore.js";

// =========================================================================
// 1. CONFIGURATION (Firebase & Google Apps Script)
// =========================================================================
const firebaseConfig = {
  apiKey: "AIzaSyCOTvIgKb2VoY-_VfEcviV5f0n_ZWI52T8",
  authDomain: "ot-calculator-d7ead.firebaseapp.com",
  projectId: "ot-calculator-d7ead",
  storageBucket: "ot-calculator-d7ead.firebasestorage.app",
  messagingSenderId: "824386168625",
  appId: "1:824386168625:web:fe68a2ccb76752f6ebf210"
};

const GOOGLE_DRIVE_WEBAPP_URL = "https://script.google.com/macros/s/AKfycby09IQvtJvtmSdOAh0q4EeziUQRtABs2v2GWJ8cmK1_G-g330Z-Zat3-c6sCGDbf02hPw/exec";

const app = initializeApp(firebaseConfig);
const auth = getAuth(app);
const db = getFirestore(app);

// =========================================================================
// 2. SHIFT & OT CALCULATION CONSTANTS & LOGIC
// =========================================================================
const SHIFTS = [
  { label: "07:00", mins: 7 * 60 },
  { label: "07:30", mins: 7 * 60 + 30 },
  { label: "08:00", mins: 8 * 60 },
  { label: "08:30", mins: 8 * 60 + 30 },
  { label: "10:00", mins: 10 * 60 },
  { label: "15:00", mins: 15 * 60 },
  { label: "16:00", mins: 16 * 60 },
  { label: "17:00", mins: 17 * 60 },
  { label: "18:00", mins: 18 * 60 },
  { label: "19:00", mins: 19 * 60 },
  { label: "20:00", mins: 20 * 60 },
  { label: "21:00", mins: 21 * 60 }
];

const GRACE_MINS = 10;
const EARLY_OT_CUTOFF = 5 * 60 + 30; // 05:30 hrs
const SHIFT_0700 = 7 * 60;           // 07:00 hrs
const WORKING_HOURS_MINS = 10 * 60;  // 10 hours
const MIN_POST_OT_MINS = 50;         // 1 hr minus 10 mins

function timeStrToMins(str) {
  if (str === null || str === undefined) return null;
  if (typeof str === "number") {
    // Excel fractional day
    return Math.round(str * 24 * 60) % 1440;
  }
  const s = String(str).trim();
  if (!s || s === "00:00" || s === "0:00" || s === "00:00:00") return null;
  const parts = s.split(":");
  if (parts.length < 2) return null;
  const h = parseInt(parts[0], 10);
  const m = parseInt(parts[1], 10);
  if (isNaN(h) || isNaN(m)) return null;
  return h * 60 + m;
}

function minsToTimeStr(mins) {
  if (mins === null || mins === undefined) return "--:--";
  const normalized = ((mins % 1440) + 1440) % 1440;
  const h = Math.floor(normalized / 60);
  const m = normalized % 60;
  return `${String(h).padStart(2, "0")}:${String(m).padStart(2, "0")}`;
}

function formatDateISO(rawDate) {
  if (!rawDate) return "";
  if (typeof rawDate === "number") {
    const d = XLSX.SSF.parse_date_code(rawDate);
    return `${d.y}-${String(d.m).padStart(2, "0")}-${String(d.d).padStart(2, "0")}`;
  }
  const s = String(rawDate).trim();
  // Match MM/DD/YYYY
  const m1 = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m1) {
    return `${m1[3]}-${m1[1].padStart(2, "0")}-${m1[2].padStart(2, "0")}`;
  }
  // Match YYYY-MM-DD
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const d = new Date(s);
  if (!isNaN(d)) {
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  }
  return s;
}

// Auto-detect shift or return null if Pop-up confirmation is needed
function detectShiftAuto(inMins) {
  if (inMins === null) return { auto: false, suggested: "07:00" };

  // Early arrivals for 07:00 shift (03:00 to 07:10)
  if (inMins >= 180 && inMins <= SHIFT_0700 + GRACE_MINS) {
    return { auto: true, shift: "07:00" };
  }

  // Exact shift start to +10 min grace period
  for (const sh of SHIFTS) {
    if (inMins >= sh.mins && inMins <= sh.mins + GRACE_MINS) {
      return { auto: true, shift: sh.label };
    }
  }

  // Beyond 10-min grace -> Needs pop-up! Default to next upcoming shift
  const nextShift = SHIFTS.find(sh => sh.mins > inMins) || SHIFTS[SHIFTS.length - 1];
  return { auto: false, suggested: nextShift.label };
}

// Calculate Early OT & Post-Shift OT for a single punch
function calculateSinglePunchOT(inMins, outMins, shiftLabel) {
  if (inMins === null || outMins === null) {
    return { earlyOT: 0, normalOT: 0, totalOT: 0 };
  }

  const shiftObj = SHIFTS.find(s => s.label === shiftLabel);
  const shiftStart = shiftObj ? shiftObj.mins : SHIFT_0700;

  // 1. Early OT: ONLY for 07:00 shift if arrived at or before 05:30
  let earlyOT = 0;
  if (shiftStart === SHIFT_0700 && inMins <= EARLY_OT_CUTOFF) {
    const earlyMins = SHIFT_0700 - inMins; // from arrival to 07:00
    earlyOT = Math.floor((earlyMins + 10) / 30) * 0.5;
  }

  // 2. Post-Shift OT: after 10 hrs from shift start
  let adjOut = outMins;
  // Handle overnight shift (e.g. 18:00 -> 09:27 next day)
  if (adjOut < inMins || adjOut < shiftStart) {
    adjOut += 1440;
  }

  const normalEnd = shiftStart + WORKING_HOURS_MINS;
  const extraMins = adjOut - normalEnd;

  let normalOT = 0;
  if (extraMins >= MIN_POST_OT_MINS) {
    normalOT = Math.floor((extraMins + 10) / 30) * 0.5;
  }

  return {
    earlyOT,
    normalOT,
    totalOT: Number((earlyOT + normalOT).toFixed(2))
  };
}

// Calculate 100% of punch duration as Full OT (no 10-hour shift deduction)
function calculateFullDurationOT(inMins, outMins) {
  if (inMins === null || outMins === null) return 0;
  let adjOut = outMins;
  if (adjOut < inMins) {
    adjOut += 1440; // Overnight crossing midnight
  }
  const durationMins = adjOut - inMins;
  if (durationMins < 20) return 0; // Less than 20 mins -> 0
  return Math.floor((durationMins + 10) / 30) * 0.5;
}

// =========================================================================
// 3. STATE MANAGEMENT
// =========================================================================
let currentDailyDate = "";
let currentDailyRecords = [];
let pendingModalQueue = [];
let modalIndex = 0;
let cachedAllRecords = []; // Combined Firebase + optional Drive Archive records

// =========================================================================
// 4. AUTHENTICATION & NAVIGATION
// =========================================================================
const loginScreen = document.getElementById("login-screen");
const appContainer = document.getElementById("app-container");
const loginForm = document.getElementById("login-form");
const loginError = document.getElementById("login-error");

onAuthStateChanged(auth, async (user) => {
  if (user) {
    loginScreen.classList.add("hidden");
    appContainer.classList.remove("hidden");
    document.getElementById("user-email-display").textContent = user.email;
    initDefaultDates();
    await loadRecordsFromFirebase();
    renderMonthlySummary();
    renderEmployeeCards();
  } else {
    loginScreen.classList.remove("hidden");
    appContainer.classList.add("hidden");
  }
});

loginForm.addEventListener("submit", async (e) => {
  e.preventDefault();
  loginError.textContent = "";
  const email = document.getElementById("login-email").value.trim();
  const password = document.getElementById("login-password").value;
  try {
    await signInWithEmailAndPassword(auth, email, password);
  } catch (err) {
    loginError.textContent = "Login failed: " + err.message;
  }
});

document.getElementById("logout-btn").addEventListener("click", () => signOut(auth));

// Tab switching
document.querySelectorAll(".tab-btn").forEach(btn => {
  btn.addEventListener("click", () => {
    document.querySelectorAll(".tab-btn").forEach(b => b.classList.remove("active"));
    document.querySelectorAll(".tab-content").forEach(c => c.classList.remove("active"));
    btn.classList.add("active");
    document.getElementById(btn.dataset.tab).classList.add("active");
  });
});

// Default Monthly Cycle: 24th to 23rd
function initDefaultDates() {
  const today = new Date();
  let start, end;
  if (today.getDate() >= 24) {
    start = new Date(today.getFullYear(), today.getMonth(), 24);
    end = new Date(today.getFullYear(), today.getMonth() + 1, 23);
  } else {
    start = new Date(today.getFullYear(), today.getMonth() - 1, 24);
    end = new Date(today.getFullYear(), today.getMonth(), 23);
  }
  const fmt = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  document.getElementById("cycle-start").value = fmt(start);
  document.getElementById("cycle-end").value = fmt(end);
  document.getElementById("profile-start").value = fmt(start);
  document.getElementById("profile-end").value = fmt(end);
}

// =========================================================================
// 5. FILE PARSING (Attendance Report.xlsx / .csv)
// =========================================================================
document.getElementById("process-file-btn").addEventListener("click", () => {
  const fileInput = document.getElementById("file-input");
  const statusEl = document.getElementById("upload-status");
  if (!fileInput.files.length) {
    statusEl.textContent = "Please select an Excel (.xlsx) or CSV file first.";
    return;
  }

  const file = fileInput.files[0];
  const reader = new FileReader();
  reader.onload = (e) => {
    try {
      const data = new Uint8Array(e.target.result);
      const wb = XLSX.read(data, { type: "array" });
      const sheet = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });
      parseAttendanceRows(rows);
    } catch (err) {
      statusEl.textContent = "Error reading file: " + err.message;
    }
  };
  reader.readAsArrayBuffer(file);
});

function parseAttendanceRows(rows) {
  const statusEl = document.getElementById("upload-status");
  // Find header row containing "Number" and "In Time"
  let headerIdx = rows.findIndex(r =>
    r.some(c => String(c).trim().toLowerCase() === "number") &&
    r.some(c => String(c).trim().toLowerCase() === "in time")
  );

  if (headerIdx === -1) {
    statusEl.textContent = "Could not find required columns ('Number', 'In Time', 'Out Time').";
    return;
  }

  const headers = rows[headerIdx].map(h => String(h).trim().toLowerCase());
  const col = name => headers.indexOf(name);

  const idxNum = col("number");
  const idxFull = col("full name");
  const idxKnown = col("known name");
  const idxDate = col("first date");
  const idxIn1 = col("in time");
  const idxOut1 = col("out time");
  const idxIn2 = col("in time2");
  const idxOut2 = col("out time2");
  const idxDiv = col("division");

  currentDailyRecords = [];
  pendingModalQueue = [];
  currentDailyDate = "";

  for (let i = headerIdx + 1; i < rows.length; i++) {
    const r = rows[i];
    const empNo = String(r[idxNum] || "").trim();
    const fullName = String(r[idxFull] || "").trim();

    // Skip section titles, empty rows, or "Total Employee Present Count"
    if (!empNo || !fullName || fullName.toLowerCase().includes("total employee")) continue;

    const dateISO = formatDateISO(r[idxDate]);
    if (!currentDailyDate && dateISO) currentDailyDate = dateISO;

    const in1 = timeStrToMins(r[idxIn1]);
    const out1 = timeStrToMins(r[idxOut1]);
    const in2 = idxIn2 !== -1 ? timeStrToMins(r[idxIn2]) : null;
    const out2 = idxOut2 !== -1 ? timeStrToMins(r[idxOut2]) : null;
    const hasSecondPunch = in2 !== null && out2 !== null;

    const rec = {
      date: dateISO || currentDailyDate,
      empNo,
      fullName,
      knownName: String(r[idxKnown] || "").trim() || fullName.split(" ")[0],
      division: idxDiv !== -1 ? String(r[idxDiv] || "").trim() : "",
      in1, out1, in2, out2,
      hasSecondPunch,
      shift: "",
      earlyOT: 0,
      normalOT: 0,
      totalOT: 0,
      inDisplay: minsToTimeStr(in1),
      outDisplay: minsToTimeStr(out1),
      notes: ""
    };

    const autoCheck = detectShiftAuto(in1);

    if (hasSecondPunch || !autoCheck.auto) {
      rec.suggestedShift1 = autoCheck.auto ? autoCheck.shift : autoCheck.suggested;
      if (hasSecondPunch) {
        const auto2 = detectShiftAuto(in2);
        rec.suggestedShift2 = auto2.auto ? auto2.shift : auto2.suggested;
      }
      pendingModalQueue.push(rec);
    } else {
      rec.shift = autoCheck.shift;
      const ot = calculateSinglePunchOT(in1, out1, rec.shift);
      rec.earlyOT = ot.earlyOT;
      rec.normalOT = ot.normalOT;
      rec.totalOT = ot.totalOT;
    }

    currentDailyRecords.push(rec);
  }

  if (currentDailyRecords.length === 0) {
    statusEl.textContent = "No valid employee records found in the file.";
    return;
  }

  if (pendingModalQueue.length > 0) {
    modalIndex = 0;
    showShiftModal();
  } else {
    finalizeDailyPreview();
  }
}

// =========================================================================
// 6. POP-UP MODAL (Shift Selection & Double-Punch Logic)
// =========================================================================
const shiftModal = document.getElementById("shift-modal");
const modalBody = document.getElementById("modal-body-content");
const modalProgress = document.getElementById("modal-progress");

function buildShiftOptionsHTML(selectedShift) {
  return SHIFTS.map(s =>
    `<option value="${s.label}" ${s.label === selectedShift ? "selected" : ""}>${s.label} hrs</option>`
  ).join("");
}

function updateDoublePunchUI() {
  const modeEl = document.getElementById("modal-double-mode");
  if (!modeEl) return;

  const mode = modeEl.value;
  const p1ShiftWrap = document.getElementById("p1-shift-wrap");
  const p2ShiftWrap = document.getElementById("p2-shift-wrap");
  const p1Tag = document.getElementById("p1-role-tag");
  const p2Tag = document.getElementById("p2-role-tag");

  if (mode === "main1_ot2") {
    p1ShiftWrap.classList.remove("hidden");
    p2ShiftWrap.classList.add("hidden");
    p1Tag.textContent = "Main Shift (10h + OT)";
    p2Tag.textContent = "100% Full OT";
  } else if (mode === "main2_ot1") {
    p1ShiftWrap.classList.add("hidden");
    p2ShiftWrap.classList.remove("hidden");
    p1Tag.textContent = "100% Full OT";
    p2Tag.textContent = "Main Shift (10h + OT)";
  } else {
    p1ShiftWrap.classList.remove("hidden");
    p2ShiftWrap.classList.remove("hidden");
    p1Tag.textContent = "Shift 1 (10h + OT)";
    p2Tag.textContent = "Shift 2 (10h + OT)";
  }
}

function showShiftModal() {
  const rec = pendingModalQueue[modalIndex];
  modalProgress.textContent = `${modalIndex + 1} of ${pendingModalQueue.length}`;

  let html = `
    <div class="info-box">
      <strong>${rec.empNo} — ${rec.knownName}</strong><br/>
      <small>${rec.fullName}</small><br/>
      <span>Date: <strong>${rec.date}</strong></span>
    </div>
  `;

  if (rec.hasSecondPunch) {
    html += `
      <p style="margin-bottom:0.75rem;color:#b45309;font-weight:600;">
        එකම දවසේ වෙලාවල් 2ක් (Double Punch) හමුවිය. ගණනය කරන ආකාරය තෝරන්න:
      </p>
      <div class="form-group">
        <label>ගණනය කරන ආකාරය (Calculation Mode)</label>
        <select id="modal-double-mode">
          <option value="main2_ot1">එක Shift 1ක්: Punch 2 ප්‍රධාන Shift එක + Punch 1 සම්පූර්ණ OT</option>
          <option value="main1_ot2">එක Shift 1ක්: Punch 1 ප්‍රධාන Shift එක + Punch 2 සම්පූර්ණ OT</option>
          <option value="separate">වෙන වෙනම Shift 2ක් ලෙස ගෙන දෙකේම OT එකතු කරන්න</option>
        </select>
      </div>

      <div class="punch-option">
        <div style="display:flex;justify-content:space-between;align-items:center;">
          <strong>Punch 1: ${minsToTimeStr(rec.in1)} → ${minsToTimeStr(rec.out1)}</strong>
          <span id="p1-role-tag" class="badge"></span>
        </div>
        <div class="form-group" id="p1-shift-wrap" style="margin-top:0.5rem;">
          <label>Shift for Punch 1</label>
          <select id="modal-shift-1">${buildShiftOptionsHTML(rec.suggestedShift1)}</select>
        </div>
      </div>

      <div class="punch-option">
        <div style="display:flex;justify-content:space-between;align-items:center;">
          <strong>Punch 2: ${minsToTimeStr(rec.in2)} → ${minsToTimeStr(rec.out2)}</strong>
          <span id="p2-role-tag" class="badge"></span>
        </div>
        <div class="form-group" id="p2-shift-wrap" style="margin-top:0.5rem;">
          <label>Shift for Punch 2</label>
          <select id="modal-shift-2">${buildShiftOptionsHTML(rec.suggestedShift2)}</select>
        </div>
      </div>
    `;
  } else {
    html += `
      <p style="margin-bottom:0.75rem;">
        Arrived at <strong>${minsToTimeStr(rec.in1)}</strong> (විනාඩි 10 සහන කාලය ඉක්මවා ඇත).<br/>
        Out Time: <strong>${minsToTimeStr(rec.out1)}</strong>
      </p>
      <div class="form-group">
        <label>Assign Shift</label>
        <select id="modal-shift-1">${buildShiftOptionsHTML(rec.suggestedShift1)}</select>
      </div>
    `;
  }

  modalBody.innerHTML = html;

  if (rec.hasSecondPunch) {
    document.getElementById("modal-double-mode").addEventListener("change", updateDoublePunchUI);
    updateDoublePunchUI();
  }

  shiftModal.classList.remove("hidden");
}

document.getElementById("modal-confirm-btn").addEventListener("click", () => {
  const rec = pendingModalQueue[modalIndex];
  const shift1 = document.getElementById("modal-shift-1").value;

  if (rec.hasSecondPunch) {
    const mode = document.getElementById("modal-double-mode").value;
    const shift2 = document.getElementById("modal-shift-2").value;

    rec.inDisplay = `${minsToTimeStr(rec.in1)} / ${minsToTimeStr(rec.in2)}`;
    rec.outDisplay = `${minsToTimeStr(rec.out1)} / ${minsToTimeStr(rec.out2)}`;

    if (mode === "main1_ot2") {
      // Punch 1 = Main Shift, Punch 2 = 100% Full OT
      const otMain = calculateSinglePunchOT(rec.in1, rec.out1, shift1);
      const otExtraFull = calculateFullDurationOT(rec.in2, rec.out2);
      rec.shift = `${shift1} (+Full OT)`;
      rec.earlyOT = otMain.earlyOT;
      rec.normalOT = Number((otMain.normalOT + otExtraFull).toFixed(2));
      rec.totalOT = Number((rec.earlyOT + rec.normalOT).toFixed(2));
      rec.notes = `Main: P1 (${shift1}) | Full OT P2: ${otExtraFull}h`;
    } else if (mode === "main2_ot1") {
      // Punch 2 = Main Shift, Punch 1 = 100% Full OT
      const otMain = calculateSinglePunchOT(rec.in2, rec.out2, shift2);
      const otExtraFull = calculateFullDurationOT(rec.in1, rec.out1);
      rec.shift = `${shift2} (+Full OT)`;
      rec.earlyOT = otMain.earlyOT;
      rec.normalOT = Number((otMain.normalOT + otExtraFull).toFixed(2));
      rec.totalOT = Number((rec.earlyOT + rec.normalOT).toFixed(2));
      rec.notes = `Main: P2 (${shift2}) | Full OT P1: ${otExtraFull}h`;
    } else {
      // Separate 2 Shifts
      const ot1 = calculateSinglePunchOT(rec.in1, rec.out1, shift1);
      const ot2 = calculateSinglePunchOT(rec.in2, rec.out2, shift2);
      rec.shift = `${shift1} + ${shift2}`;
      rec.earlyOT = Number((ot1.earlyOT + ot2.earlyOT).toFixed(2));
      rec.normalOT = Number((ot1.normalOT + ot2.normalOT).toFixed(2));
      rec.totalOT = Number((ot1.totalOT + ot2.totalOT).toFixed(2));
      rec.notes = `2 Shifts (${shift1} & ${shift2})`;
    }
  } else {
    rec.shift = shift1;
    const ot = calculateSinglePunchOT(rec.in1, rec.out1, shift1);
    Object.assign(rec, ot);
    rec.notes = "Manual Shift";
  }

  modalIndex++;
  if (modalIndex < pendingModalQueue.length) {
    showShiftModal();
  } else {
    shiftModal.classList.add("hidden");
    finalizeDailyPreview();
  }
});

function finalizeDailyPreview() {
  const tbody = document.getElementById("daily-table-body");
  tbody.innerHTML = "";
  let sumOT = 0;

  currentDailyRecords.forEach(r => {
    sumOT += r.totalOT;
    tbody.innerHTML += `
      <tr>
        <td><strong>${r.empNo}</strong></td>
        <td>${r.knownName}</td>
        <td>${r.inDisplay}</td>
        <td>${r.outDisplay}</td>
        <td>${r.shift}</td>
        <td>${r.earlyOT.toFixed(1)}</td>
        <td>${r.normalOT.toFixed(1)}</td>
        <td><strong>${r.totalOT.toFixed(1)}</strong></td>
        <td>${r.notes}</td>
      </tr>
    `;
  });

  document.getElementById("daily-date-title").textContent = `Daily OT Results — ${currentDailyDate}`;
  document.getElementById("daily-summary-badge").textContent =
    `${currentDailyRecords.length} Staff | Total OT: ${sumOT.toFixed(1)} hrs`;
  document.getElementById("daily-results-card").classList.remove("hidden");
  document.getElementById("save-daily-btn").classList.remove("hidden");
  document.getElementById("export-daily-btn").classList.remove("hidden");
  document.getElementById("upload-status").textContent =
    "Calculation complete! Review below and click 'Save to Firebase & Sync'.";
}

// =========================================================================
// 7. FIREBASE FIRESTORE (120 DAYS) & GOOGLE DRIVE JSON SYNC (5 YEARS)
// =========================================================================
document.getElementById("save-daily-btn").addEventListener("click", async () => {
  const statusEl = document.getElementById("upload-status");
  if (!currentDailyDate || !currentDailyRecords.length) return;

  statusEl.textContent = "Saving to Firebase Firestore...";
  try {
    const cleanRecords = currentDailyRecords.map(r => ({
      date: r.date,
      empNo: r.empNo,
      fullName: r.fullName,
      knownName: r.knownName,
      division: r.division,
      inDisplay: r.inDisplay,
      outDisplay: r.outDisplay,
      shift: r.shift,
      earlyOT: r.earlyOT,
      normalOT: r.normalOT,
      totalOT: r.totalOT,
      notes: r.notes
    }));

    // Save document keyed by date (YYYY-MM-DD)
    await setDoc(doc(db, "daily_ot", currentDailyDate), {
      date: currentDailyDate,
      updatedAt: new Date().toISOString(),
      records: cleanRecords
    });

    statusEl.textContent = "Saved to Firebase! Syncing to Google Drive JSON...";
    await syncToGoogleDrive([{ date: currentDailyDate, records: cleanRecords }]);

    await loadRecordsFromFirebase();
    renderMonthlySummary();
    renderEmployeeCards();
    statusEl.textContent = `✅ Saved ${currentDailyDate} to Firebase & Synced to Google Drive!`;
  } catch (err) {
    statusEl.textContent = "Save failed: " + err.message;
  }
});

async function loadRecordsFromFirebase() {
  const snap = await getDocs(query(collection(db, "daily_ot"), orderBy("date", "desc")));
  const all = [];
  snap.forEach(d => {
    const data = d.data();
    if (Array.isArray(data.records)) {
      data.records.forEach(r => all.push(r));
    }
  });
  cachedAllRecords = all;
}

async function syncToGoogleDrive(daysPayload) {
  if (!GOOGLE_DRIVE_WEBAPP_URL || GOOGLE_DRIVE_WEBAPP_URL.includes("YOUR_GOOGLE")) {
    console.warn("Google Drive Web App URL not configured yet.");
    return;
  }
  await fetch(GOOGLE_DRIVE_WEBAPP_URL, {
    method: "POST",
    mode: "no-cors",
    headers: { "Content-Type": "text/plain" },
    body: JSON.stringify({ action: "sync", days: daysPayload })
  });
}

// Backup all Firebase docs to Drive & prune docs older than 120 days
async function backupAndPrune120Days() {
  const statusEl = document.getElementById("archive-status");
  statusEl.textContent = "Backing up all Firebase records to Google Drive...";

  try {
    const snap = await getDocs(collection(db, "daily_ot"));
    const allDays = [];
    const cutoff = new Date();
    cutoff.setDate(cutoff.getDate() - 120);
    const cutoffISO = cutoff.toISOString().split("T")[0];

    const toDelete = [];
    snap.forEach(d => {
      const data = d.data();
      allDays.push({ date: data.date, records: data.records });
      if (data.date < cutoffISO) {
        toDelete.push(d.id);
      }
    });

    await syncToGoogleDrive(allDays);

    for (const docId of toDelete) {
      await deleteDoc(doc(db, "daily_ot", docId));
    }

    await loadRecordsFromFirebase();
    statusEl.textContent = `✅ Synced ${allDays.length} days to Google Drive. Pruned ${toDelete.length} days older than 120 days from Firebase.`;
  } catch (err) {
    statusEl.textContent = "Error during backup/prune: " + err.message;
  }
}

document.getElementById("btn-backup-and-prune").addEventListener("click", backupAndPrune120Days);
document.getElementById("sync-drive-btn").addEventListener("click", backupAndPrune120Days);

// Load 5-Year Archive from Google Drive into local view
document.getElementById("btn-load-drive-archive").addEventListener("click", async () => {
  const statusEl = document.getElementById("archive-status");
  if (!GOOGLE_DRIVE_WEBAPP_URL || GOOGLE_DRIVE_WEBAPP_URL.includes("YOUR_GOOGLE")) {
    statusEl.textContent = "Please configure GOOGLE_DRIVE_WEBAPP_URL in app.js first.";
    return;
  }
  statusEl.textContent = "Fetching 5-year archive from Google Drive...";
  try {
    const res = await fetch(`${GOOGLE_DRIVE_WEBAPP_URL}?action=getArchive`);
    const data = await res.json();
    const map = new Map();

    // Merge Drive archive + Firebase active records
    (data.days || []).forEach(day => {
      (day.records || []).forEach(r => map.set(`${r.date}_${r.empNo}`, r));
    });
    cachedAllRecords.forEach(r => map.set(`${r.date}_${r.empNo}`, r));

    cachedAllRecords = Array.from(map.values());
    renderMonthlySummary();
    renderEmployeeCards();
    statusEl.textContent = `✅ Loaded ${cachedAllRecords.length} total records (including 5-year Drive archive). You can now filter any date in Monthly Summary & Profiles!`;
  } catch (err) {
    statusEl.textContent = "Failed to load archive: " + err.message;
  }
});

// =========================================================================
// 8. MONTHLY SUMMARY (24th to 23rd) & EMPLOYEE PROFILES
// =========================================================================
function getFilteredRecords(startISO, endISO) {
  return cachedAllRecords.filter(r => r.date >= startISO && r.date <= endISO);
}

function groupByEmployee(records) {
  const map = new Map();
  records.forEach(r => {
    if (!map.has(r.empNo)) {
      map.set(r.empNo, {
        empNo: r.empNo,
        fullName: r.fullName,
        knownName: r.knownName,
        division: r.division,
        days: 0,
        earlyOT: 0,
        normalOT: 0,
        totalOT: 0,
        logs: []
      });
    }
    const emp = map.get(r.empNo);
    emp.days += 1;
    emp.earlyOT = Number((emp.earlyOT + (r.earlyOT || 0)).toFixed(2));
    emp.normalOT = Number((emp.normalOT + (r.normalOT || 0)).toFixed(2));
    emp.totalOT = Number((emp.totalOT + (r.totalOT || 0)).toFixed(2));
    emp.logs.push(r);
  });
  return Array.from(map.values()).sort((a, b) => a.empNo.localeCompare(b.empNo));
}

function renderMonthlySummary() {
  const start = document.getElementById("cycle-start").value;
  const end = document.getElementById("cycle-end").value;
  const filtered = getFilteredRecords(start, end);
  const grouped = groupByEmployee(filtered);
  const tbody = document.getElementById("monthly-table-body");
  tbody.innerHTML = "";

  if (!grouped.length) {
    tbody.innerHTML = `<tr><td colspan="8" style="text-align:center;color:#64748b;">No records found for this date range.</td></tr>`;
    return;
  }

  grouped.forEach(emp => {
    const tr = document.createElement("tr");
    tr.innerHTML = `
      <td><strong>${emp.empNo}</strong></td>
      <td>${emp.knownName}</td>
      <td>${emp.fullName}</td>
      <td>${emp.days}</td>
      <td>${emp.earlyOT.toFixed(1)}</td>
      <td>${emp.normalOT.toFixed(1)}</td>
      <td><strong>${emp.totalOT.toFixed(1)}</strong></td>
      <td><button class="btn btn-primary btn-view-profile" data-emp="${emp.empNo}">Profile</button></td>
    `;
    tbody.appendChild(tr);
  });

  document.querySelectorAll(".btn-view-profile").forEach(btn => {
    btn.addEventListener("click", () => {
      document.getElementById("profile-start").value = start;
      document.getElementById("profile-end").value = end;
      document.querySelector('[data-tab="profiles-tab"]').click();
      openEmployeeProfile(btn.dataset.emp);
    });
  });
}

document.getElementById("load-monthly-btn").addEventListener("click", renderMonthlySummary);

function renderEmployeeCards() {
  const start = document.getElementById("profile-start").value;
  const end = document.getElementById("profile-end").value;
  const search = document.getElementById("profile-search").value.trim().toLowerCase();

  const grouped = groupByEmployee(getFilteredRecords(start, end)).filter(emp =>
    emp.empNo.toLowerCase().includes(search) ||
    emp.knownName.toLowerCase().includes(search) ||
    emp.fullName.toLowerCase().includes(search)
  );

  const grid = document.getElementById("employee-cards-grid");
  grid.innerHTML = "";

  grouped.forEach(emp => {
    const card = document.createElement("div");
    card.className = "emp-card";
    card.innerHTML = `
      <h4>${emp.empNo} — ${emp.knownName}</h4>
      <p>${emp.fullName}</p>
      <div class="emp-ot">Total OT: ${emp.totalOT.toFixed(1)} hrs (${emp.days} days)</div>
    `;
    card.addEventListener("click", () => openEmployeeProfile(emp.empNo));
    grid.appendChild(card);
  });
}

["profile-search", "profile-start", "profile-end"].forEach(id => {
  document.getElementById(id).addEventListener("input", renderEmployeeCards);
});

let activeProfileEmp = null;

function openEmployeeProfile(empNo) {
  const start = document.getElementById("profile-start").value;
  const end = document.getElementById("profile-end").value;
  const grouped = groupByEmployee(getFilteredRecords(start, end));
  const emp = grouped.find(e => e.empNo === empNo);
  if (!emp) return;

  activeProfileEmp = emp;
  document.getElementById("pd-name").textContent = `${emp.empNo} — ${emp.knownName}`;
  document.getElementById("pd-meta").textContent = `${emp.fullName} | ${emp.division} | Period: ${start} to ${end}`;
  document.getElementById("pd-days").textContent = emp.days;
  document.getElementById("pd-early").textContent = `${emp.earlyOT.toFixed(1)} h`;
  document.getElementById("pd-normal").textContent = `${emp.normalOT.toFixed(1)} h`;
  document.getElementById("pd-total").textContent = `${emp.totalOT.toFixed(1)} h`;

  const tbody = document.getElementById("pd-log-body");
  tbody.innerHTML = "";
  emp.logs.sort((a, b) => a.date.localeCompare(b.date)).forEach(r => {
    tbody.innerHTML += `
      <tr>
        <td>${r.date}</td>
        <td>${r.shift}</td>
        <td>${r.inDisplay}</td>
        <td>${r.outDisplay}</td>
        <td>${r.earlyOT.toFixed(1)}</td>
        <td>${r.normalOT.toFixed(1)}</td>
        <td><strong>${r.totalOT.toFixed(1)}</strong></td>
        <td>${r.notes || ""}</td>
      </tr>
    `;
  });

  document.getElementById("profile-detail-card").classList.remove("hidden");
  document.getElementById("profile-detail-card").scrollIntoView({ behavior: "smooth" });
}

document.getElementById("pd-close-btn").addEventListener("click", () => {
  document.getElementById("profile-detail-card").classList.add("hidden");
});
document.getElementById("pd-print-btn").addEventListener("click", () => window.print());

// =========================================================================
// 9. EXCEL EXPORTS (Daily, Monthly, Individual Profile)
// =========================================================================
function exportToExcel(rows, filename) {
  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "OT Report");
  XLSX.writeFile(wb, filename);
}

document.getElementById("export-daily-btn").addEventListener("click", () => {
  const data = currentDailyRecords.map(r => ({
    Date: r.date, "Emp No": r.empNo, "Known Name": r.knownName, "Full Name": r.fullName,
    In: r.inDisplay, Out: r.outDisplay, Shift: r.shift,
    "Early OT (h)": r.earlyOT, "Normal OT (h)": r.normalOT, "Total OT (h)": r.totalOT, Notes: r.notes
  }));
  exportToExcel(data, `Daily_OT_${currentDailyDate}.xlsx`);
});

document.getElementById("export-monthly-btn").addEventListener("click", () => {
  const start = document.getElementById("cycle-start").value;
  const end = document.getElementById("cycle-end").value;
  const grouped = groupByEmployee(getFilteredRecords(start, end));
  const data = grouped.map(e => ({
    "Emp No": e.empNo, "Known Name": e.knownName, "Full Name": e.fullName,
    "Days Worked": e.days, "Early OT (h)": e.earlyOT, "Normal OT (h)": e.normalOT, "Total OT (h)": e.totalOT
  }));
  exportToExcel(data, `Monthly_OT_${start}_to_${end}.xlsx`);
});

document.getElementById("pd-export-btn").addEventListener("click", () => {
  if (!activeProfileEmp) return;
  const data = activeProfileEmp.logs.map(r => ({
    Date: r.date, Shift: r.shift, In: r.inDisplay, Out: r.outDisplay,
    "Early OT (h)": r.earlyOT, "Normal OT (h)": r.normalOT, "Total OT (h)": r.totalOT, Notes: r.notes
  }));
  exportToExcel(data, `Profile_OT_${activeProfileEmp.empNo}.xlsx`);
});
