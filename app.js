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
// 2. SHIFT, SORTING & OT CALCULATION CONSTANTS & LOGIC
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
const EVENING_SL_GRACE_MINS = 10;    // 10-min grace before 10 hrs for Short Leave Evening
const EARLY_OT_CUTOFF = 5 * 60 + 30; // 05:30 hrs
const SHIFT_0700 = 7 * 60;           // 07:00 hrs
const WORKING_HOURS_MINS = 10 * 60;  // 10 hours
const MIN_POST_OT_MINS = 50;         // 1 hr minus 10 mins

// Numeric-aware ascending comparator for Emp No (e.g. M00160 -> M04572)
function compareEmpNo(a, b) {
  return String(a || "").localeCompare(String(b || ""), undefined, {
    numeric: true,
    sensitivity: "base"
  });
}

function timeStrToMins(str) {
  if (str === null || str === undefined) return null;
  if (typeof str === "number") {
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
  const m1 = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m1) {
    return `${m1[3]}-${m1[1].padStart(2, "0")}-${m1[2].padStart(2, "0")}`;
  }
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const d = new Date(s);
  if (!isNaN(d)) {
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  }
  return s;
}

function detectShiftAuto(inMins) {
  if (inMins === null) return { auto: false, suggested: "07:00" };

  if (inMins >= 180 && inMins <= SHIFT_0700 + GRACE_MINS) {
    return { auto: true, shift: "07:00" };
  }

  for (const sh of SHIFTS) {
    if (inMins >= sh.mins && inMins <= sh.mins + GRACE_MINS) {
      return { auto: true, shift: sh.label };
    }
  }

  const nextShift = SHIFTS.find(sh => sh.mins > inMins) || SHIFTS[SHIFTS.length - 1];
  return { auto: false, suggested: nextShift.label };
}

function joinNotes(...parts) {
  return parts.map(p => String(p || "").trim()).filter(Boolean).join(" | ");
}

function calculateSinglePunchOT(inMins, outMins, shiftLabel) {
  if (inMins === null || outMins === null) {
    return { earlyOT: 0, normalOT: 0, totalOT: 0, isShortLeaveEvening: false };
  }

  const shiftObj = SHIFTS.find(s => s.label === shiftLabel);
  const shiftStart = shiftObj ? shiftObj.mins : SHIFT_0700;

  let earlyOT = 0;
  if (shiftStart === SHIFT_0700 && inMins <= EARLY_OT_CUTOFF) {
    const earlyMins = SHIFT_0700 - inMins;
    earlyOT = Math.floor((earlyMins + 10) / 30) * 0.5;
  }

  let adjOut = outMins;
  if (adjOut < inMins || adjOut < shiftStart) {
    adjOut += 1440;
  }

  const normalEnd = shiftStart + WORKING_HOURS_MINS;
  const extraMins = adjOut - normalEnd;

  // Short Leave Evening if left more than 10 mins before completing 10 hrs
  const isShortLeaveEvening = extraMins < -EVENING_SL_GRACE_MINS;

  let normalOT = 0;
  if (extraMins >= MIN_POST_OT_MINS) {
    normalOT = Math.floor((extraMins + 10) / 30) * 0.5;
  }

  return {
    earlyOT,
    normalOT,
    totalOT: Number((earlyOT + normalOT).toFixed(2)),
    isShortLeaveEvening
  };
}

function calculateFullDurationOT(inMins, outMins) {
  if (inMins === null || outMins === null) return 0;
  let adjOut = outMins;
  if (adjOut < inMins) {
    adjOut += 1440;
  }
  const durationMins = adjOut - inMins;
  if (durationMins < 20) return 0;
  return Math.floor((durationMins + 10) / 30) * 0.5;
}

// =========================================================================
// 3. STATE MANAGEMENT & MODALS (Employee & Shift/Notes Edit)
// =========================================================================
let employeesMap = new Map(); // empNo -> { empNo, knownName, fullName, division }
let currentDailyDate = "";
let currentDailyRecords = [];
let currentHistoryDate = "";
let currentHistoryRecords = [];
let pendingNewEmpQueue = [];
let newEmpIndex = 0;
let pendingParsedRows = [];
let pendingModalQueue = [];
let modalIndex = 0;
let cachedAllRecords = [];
let empModalMode = "import"; // "import" | "manual" | "edit"
let editShiftContext = null; // { source: 'upload'|'history', index: number, rec: obj, isDouble: bool }

function injectDynamicUI() {
  // 1. "+ Add Employee" button
  if (!document.getElementById("add-emp-btn")) {
    const profilesFilterBar = document.querySelector("#profiles-tab .filter-bar");
    if (profilesFilterBar) {
      const addBtn = document.createElement("button");
      addBtn.id = "add-emp-btn";
      addBtn.className = "btn btn-success";
      addBtn.textContent = "+ Add Employee";
      addBtn.addEventListener("click", () => openEmpModalManual());
      profilesFilterBar.appendChild(addBtn);
    }
  }

  // 2. "Edit Profile" button
  if (!document.getElementById("pd-edit-btn")) {
    const pdExportBtn = document.getElementById("pd-export-btn");
    if (pdExportBtn && pdExportBtn.parentElement) {
      const editBtn = document.createElement("button");
      editBtn.id = "pd-edit-btn";
      editBtn.className = "btn btn-primary";
      editBtn.style.marginRight = "0.4rem";
      editBtn.textContent = "✏️ Edit Profile";
      editBtn.addEventListener("click", () => {
        if (activeProfileEmp) openEmpModalEdit(activeProfileEmp.empNo);
      });
      pdExportBtn.parentElement.insertBefore(editBtn, pdExportBtn);
    }
  }

  // 3. Employee Profile Modal
  if (!document.getElementById("emp-modal")) {
    const modalDiv = document.createElement("div");
    modalDiv.id = "emp-modal";
    modalDiv.className = "modal hidden";
    modalDiv.innerHTML = `
      <div class="modal-content">
        <div class="modal-header">
          <h3 id="emp-modal-title">👤 New Employee Profile</h3>
          <span id="emp-modal-progress" class="badge"></span>
        </div>
        <div class="modal-body">
          <div id="emp-modal-info" class="info-box hidden"></div>
          <div class="form-group">
            <label for="emp-input-no">Employee Number (EMP.NO)</label>
            <input type="text" id="emp-input-no" placeholder="e.g. M04572" required />
          </div>
          <div class="form-group">
            <label for="emp-input-known">Known Name (පාවිච්චි කරන කෙටි නම)</label>
            <input type="text" id="emp-input-known" placeholder="e.g. Yasiru" required />
          </div>
          <div class="form-group">
            <label for="emp-input-full">Name with Initials / Full Name</label>
            <input type="text" id="emp-input-full" placeholder="e.g. Y.S. Croos" />
          </div>
          <p id="emp-modal-error" class="error-text"></p>
        </div>
        <div class="modal-footer" style="gap:0.5rem;">
          <button id="emp-modal-cancel-btn" class="btn btn-secondary hidden">Cancel</button>
          <button id="emp-modal-save-btn" class="btn btn-success">Save Profile</button>
        </div>
      </div>
    `;
    document.body.appendChild(modalDiv);

    document.getElementById("emp-modal-cancel-btn").addEventListener("click", () => {
      document.getElementById("emp-modal").classList.add("hidden");
    });
    document.getElementById("emp-modal-save-btn").addEventListener("click", handleEmpModalSave);
  }

  // 4. Edit Shift & Notes Modal (All 12 Shifts + Editable Notes)
  if (!document.getElementById("edit-shift-modal")) {
    const esDiv = document.createElement("div");
    esDiv.id = "edit-shift-modal";
    esDiv.className = "modal hidden";
    esDiv.innerHTML = `
      <div class="modal-content">
        <div class="modal-header">
          <h3>✏️ Edit Shift & Notes</h3>
          <span class="badge">Edit Record</span>
        </div>
        <div class="modal-body">
          <div id="es-info-box" class="info-box"></div>
          <p id="es-warning" class="muted-text hidden" style="margin-bottom:0.75rem;"></p>
          <div class="form-group" id="es-select-wrap">
            <label for="es-shift-select">Shift එක තෝරන්න (All Shifts):</label>
            <select id="es-shift-select"></select>
          </div>
          <div class="form-group">
            <label for="es-note-input">Notes (සටහන - අවශ්‍ය පරිදි වෙනස් කළ හැක):</label>
            <input type="text" id="es-note-input" placeholder="e.g. Morning Short Leave" />
          </div>
        </div>
        <div class="modal-footer" style="gap:0.5rem;">
          <button id="es-cancel-btn" class="btn btn-secondary">Cancel</button>
          <button id="es-save-btn" class="btn btn-success">Save Changes</button>
        </div>
      </div>
    `;
    document.body.appendChild(esDiv);

    document.getElementById("es-cancel-btn").addEventListener("click", () => {
      document.getElementById("edit-shift-modal").classList.add("hidden");
    });
    document.getElementById("es-shift-select").addEventListener("change", autoUpdateEditNotePreview);
    document.getElementById("es-save-btn").addEventListener("click", handleEditShiftSave);
  }
}

// Auto-update note box when user changes the Shift dropdown inside Edit Modal
function autoUpdateEditNotePreview() {
  if (!editShiftContext || editShiftContext.isDouble) return;
  const { rec } = editShiftContext;
  const newShift = document.getElementById("es-shift-select").value;
  const shiftObj = SHIFTS.find(s => s.label === newShift);
  const inMins = rec.in1 !== undefined && rec.in1 !== null ? rec.in1 : timeStrToMins(rec.inDisplay);
  const outMins = rec.out1 !== undefined && rec.out1 !== null ? rec.out1 : timeStrToMins(rec.outDisplay);

  if (!shiftObj || inMins === null) return;

  // If chosen shift is earlier than arrival time (beyond 10-min grace) -> Morning Short Leave
  const isMorningSL = inMins > shiftObj.mins + GRACE_MINS;
  const ot = calculateSinglePunchOT(inMins, outMins, newShift);

  document.getElementById("es-note-input").value = joinNotes(
    isMorningSL ? "Morning Short Leave" : "",
    ot.isShortLeaveEvening ? "Short Leave Evening" : ""
  );
}

function openEditShiftModal(source, index) {
  const list = source === "upload" ? currentDailyRecords : currentHistoryRecords;
  const rec = list[index];
  if (!rec) return;

  const isDouble = String(rec.inDisplay || "").includes("/");
  editShiftContext = { source, index, rec, isDouble };

  const infoBox = document.getElementById("es-info-box");
  const warningEl = document.getElementById("es-warning");
  const selectWrap = document.getElementById("es-select-wrap");
  const selectEl = document.getElementById("es-shift-select");
  const noteInput = document.getElementById("es-note-input");

  infoBox.innerHTML = `
    <strong>${rec.empNo} — ${rec.knownName}</strong><br/>
    Date: <strong>${rec.date}</strong> | Current Shift: <strong>${rec.shift}</strong><br/>
    In Time: <strong>${rec.inDisplay}</strong> | Out Time: <strong>${rec.outDisplay}</strong>
  `;

  noteInput.value = rec.notes || "";

  if (isDouble) {
    warningEl.textContent = "Double Punch වාර්තාවක් නිසා Shift එක වෙනස් කළ නොහැක; නමුත් Notes පහළින් Edit කළ හැක.";
    warningEl.classList.remove("hidden");
    selectWrap.classList.add("hidden");
  } else {
    warningEl.classList.add("hidden");
    selectWrap.classList.remove("hidden");
    // Show ALL 12 shifts in the dropdown
    selectEl.innerHTML = SHIFTS
      .map(s => `<option value="${s.label}" ${s.label === rec.shift ? "selected" : ""}>${s.label} hrs</option>`)
      .join("");
  }

  document.getElementById("edit-shift-modal").classList.remove("hidden");
}

async function handleEditShiftSave() {
  if (!editShiftContext) return;
  const { source, rec, isDouble } = editShiftContext;
  const editedNote = document.getElementById("es-note-input").value.trim();

  if (!isDouble) {
    const newShift = document.getElementById("es-shift-select").value;
    const inMins = rec.in1 !== undefined && rec.in1 !== null ? rec.in1 : timeStrToMins(rec.inDisplay);
    const outMins = rec.out1 !== undefined && rec.out1 !== null ? rec.out1 : timeStrToMins(rec.outDisplay);

    const ot = calculateSinglePunchOT(inMins, outMins, newShift);
    rec.shift = newShift;
    rec.earlyOT = ot.earlyOT;
    rec.normalOT = ot.normalOT;
    rec.totalOT = ot.totalOT;
  }

  rec.notes = editedNote;
  document.getElementById("edit-shift-modal").classList.add("hidden");

  if (source === "upload") {
    finalizeDailyPreview();
    document.getElementById("upload-status").textContent =
      `✏️ Updated ${rec.empNo} (${rec.knownName}). Don't forget to click 'Save to Firebase & Sync'.`;
  } else {
    // Source === 'history': Save updated day directly to Firebase & sync to Drive
    const statusEl = document.getElementById("history-status");
    statusEl.textContent = `Updating ${rec.empNo} in Firebase & Google Drive...`;
    try {
      const cleanRecords = [...currentHistoryRecords]
        .sort((a, b) => compareEmpNo(a.empNo, b.empNo))
        .map(r => ({
          date: r.date,
          empNo: r.empNo,
          fullName: r.fullName,
          knownName: r.knownName,
          division: r.division || "",
          inDisplay: r.inDisplay,
          outDisplay: r.outDisplay,
          shift: r.shift,
          earlyOT: r.earlyOT,
          normalOT: r.normalOT,
          totalOT: r.totalOT,
          notes: r.notes || ""
        }));

      await setDoc(doc(db, "daily_ot", currentHistoryDate), {
        date: currentHistoryDate,
        updatedAt: new Date().toISOString(),
        records: cleanRecords
      });

      await syncToGoogleDrive([{ date: currentHistoryDate, records: cleanRecords }]);
      await loadRecordsFromFirebase();
      renderDailyHistory();
      renderMonthlySummary();
      renderEmployeeCards();
      statusEl.textContent = `✅ Updated ${rec.empNo} (${rec.knownName}) & synced to Firebase & Google Drive!`;
    } catch (err) {
      statusEl.textContent = "Update failed: " + err.message;
    }
  }
}

async function loadEmployeesFromFirebase() {
  const snap = await getDocs(collection(db, "employees"));
  employeesMap.clear();
  snap.forEach(d => {
    const data = d.data();
    const key = String(data.empNo || d.id).trim().toUpperCase();
    employeesMap.set(key, {
      empNo: key,
      knownName: data.knownName || key,
      fullName: data.fullName || "",
      division: data.division || "GENERAL SERVICE"
    });
  });
}

async function saveEmployeeProfileToFirebase(empNo, knownName, fullName, division = "GENERAL SERVICE") {
  const key = empNo.trim().toUpperCase();
  const profile = {
    empNo: key,
    knownName: knownName.trim(),
    fullName: fullName.trim(),
    division,
    updatedAt: new Date().toISOString()
  };
  await setDoc(doc(db, "employees", key), profile, { merge: true });
  employeesMap.set(key, profile);
  return profile;
}

function openEmpModalManual() {
  empModalMode = "manual";
  document.getElementById("emp-modal-title").textContent = "➕ Add New Employee Profile";
  document.getElementById("emp-modal-progress").textContent = "New";
  document.getElementById("emp-modal-info").classList.add("hidden");
  document.getElementById("emp-modal-cancel-btn").classList.remove("hidden");
  document.getElementById("emp-modal-save-btn").textContent = "Create Profile";
  document.getElementById("emp-modal-error").textContent = "";

  const noInput = document.getElementById("emp-input-no");
  noInput.value = "";
  noInput.disabled = false;
  document.getElementById("emp-input-known").value = "";
  document.getElementById("emp-input-full").value = "";

  document.getElementById("emp-modal").classList.remove("hidden");
  noInput.focus();
}

function openEmpModalEdit(empNo) {
  const emp = employeesMap.get(empNo.toUpperCase());
  if (!emp) return;
  empModalMode = "edit";
  document.getElementById("emp-modal-title").textContent = `✏️ Edit Profile — ${emp.empNo}`;
  document.getElementById("emp-modal-progress").textContent = "Edit";
  document.getElementById("emp-modal-info").classList.add("hidden");
  document.getElementById("emp-modal-cancel-btn").classList.remove("hidden");
  document.getElementById("emp-modal-save-btn").textContent = "Update Profile";
  document.getElementById("emp-modal-error").textContent = "";

  const noInput = document.getElementById("emp-input-no");
  noInput.value = emp.empNo;
  noInput.disabled = true;
  document.getElementById("emp-input-known").value = emp.knownName;
  document.getElementById("emp-input-full").value = emp.fullName;

  document.getElementById("emp-modal").classList.remove("hidden");
  document.getElementById("emp-input-known").focus();
}

function showNewEmployeeImportModal() {
  empModalMode = "import";
  const item = pendingNewEmpQueue[newEmpIndex];
  document.getElementById("emp-modal-title").textContent = "🆕 අලුත් සේවකයෙක් හමුවිය (New Employee)";
  document.getElementById("emp-modal-progress").textContent = `${newEmpIndex + 1} of ${pendingNewEmpQueue.length}`;
  document.getElementById("emp-modal-cancel-btn").classList.add("hidden");
  document.getElementById("emp-modal-save-btn").textContent = "Save Profile & Next";
  document.getElementById("emp-modal-error").textContent = "";

  const infoBox = document.getElementById("emp-modal-info");
  infoBox.innerHTML = `
    <strong>Excel Report එකේ නම:</strong><br/>
    Number: <strong>${item.empNo}</strong><br/>
    Full Name: <small>${item.excelFullName}</small><br/>
    <span style="color:#1d4ed8;">මෙම සේවකයාගේ Profile එකට දාන්න ඕනේ <strong>Known Name</strong> එක ඇතුළත් කරන්න:</span>
  `;
  infoBox.classList.remove("hidden");

  const noInput = document.getElementById("emp-input-no");
  noInput.value = item.empNo;
  noInput.disabled = true;
  document.getElementById("emp-input-known").value = item.excelKnownName || "";
  document.getElementById("emp-input-full").value = item.excelFullName || "";

  document.getElementById("emp-modal").classList.remove("hidden");
  document.getElementById("emp-input-known").focus();
}

async function handleEmpModalSave() {
  const errEl = document.getElementById("emp-modal-error");
  errEl.textContent = "";

  const empNo = document.getElementById("emp-input-no").value.trim().toUpperCase();
  const knownName = document.getElementById("emp-input-known").value.trim();
  const fullName = document.getElementById("emp-input-full").value.trim();

  if (!empNo || !knownName) {
    errEl.textContent = "Employee Number සහ Known Name අනිවාර්යයෙන්ම ඇතුළත් කරන්න.";
    return;
  }

  try {
    const saveBtn = document.getElementById("emp-modal-save-btn");
    saveBtn.disabled = true;

    const div = empModalMode === "import"
      ? (pendingNewEmpQueue[newEmpIndex].division || "GENERAL SERVICE")
      : (employeesMap.get(empNo)?.division || "GENERAL SERVICE");

    await saveEmployeeProfileToFirebase(empNo, knownName, fullName, div);
    saveBtn.disabled = false;

    if (empModalMode === "import") {
      newEmpIndex++;
      if (newEmpIndex < pendingNewEmpQueue.length) {
        showNewEmployeeImportModal();
      } else {
        document.getElementById("emp-modal").classList.add("hidden");
        continueProcessingParsedRows();
      }
    } else {
      document.getElementById("emp-modal").classList.add("hidden");
      renderDailyHistory();
      renderMonthlySummary();
      renderEmployeeCards();
      if (empModalMode === "edit" && activeProfileEmp && activeProfileEmp.empNo === empNo) {
        openEmployeeProfile(empNo);
      }
    }
  } catch (err) {
    document.getElementById("emp-modal-save-btn").disabled = false;
    errEl.textContent = "Error saving profile: " + err.message;
  }
}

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
    injectDynamicUI();
    initDefaultDates();
    await loadEmployeesFromFirebase();
    await loadRecordsFromFirebase();
    initDefaultHistoryDate();
    renderDailyHistory();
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

document.querySelectorAll(".tab-btn").forEach(btn => {
  btn.addEventListener("click", () => {
    document.querySelectorAll(".tab-btn").forEach(b => b.classList.remove("active"));
    document.querySelectorAll(".tab-content").forEach(c => c.classList.remove("active"));
    btn.classList.add("active");
    document.getElementById(btn.dataset.tab).classList.add("active");
  });
});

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
  document.getElementById("history-date-picker").value = fmt(today);
}

function initDefaultHistoryDate() {
  if (cachedAllRecords.length > 0) {
    const latestDate = cachedAllRecords.reduce((max, r) => (r.date > max ? r.date : max), "");
    if (latestDate) {
      document.getElementById("history-date-picker").value = latestDate;
    }
  }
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

  pendingParsedRows = [];
  pendingNewEmpQueue = [];
  currentDailyDate = "";
  const seenNewEmp = new Set();

  for (let i = headerIdx + 1; i < rows.length; i++) {
    const r = rows[i];
    const empNo = String(r[idxNum] || "").trim().toUpperCase();
    const excelFullName = String(r[idxFull] || "").trim();

    if (!empNo || !excelFullName || excelFullName.toLowerCase().includes("total employee")) continue;

    const dateISO = formatDateISO(r[idxDate]);
    if (!currentDailyDate && dateISO) currentDailyDate = dateISO;

    const excelKnownName = String(r[idxKnown] || "").trim();
    const division = idxDiv !== -1 ? String(r[idxDiv] || "").trim() : "GENERAL SERVICE";

    const in1 = timeStrToMins(r[idxIn1]);
    const out1 = timeStrToMins(r[idxOut1]);
    const in2 = idxIn2 !== -1 ? timeStrToMins(r[idxIn2]) : null;
    const out2 = idxOut2 !== -1 ? timeStrToMins(r[idxOut2]) : null;

    pendingParsedRows.push({
      date: dateISO || currentDailyDate,
      empNo,
      excelFullName,
      excelKnownName,
      division,
      in1, out1, in2, out2
    });

    if (!employeesMap.has(empNo) && !seenNewEmp.has(empNo)) {
      seenNewEmp.add(empNo);
      pendingNewEmpQueue.push({ empNo, excelFullName, excelKnownName, division });
    }
  }

  if (pendingParsedRows.length === 0) {
    statusEl.textContent = "No valid employee records found in the file.";
    return;
  }

  if (pendingNewEmpQueue.length > 0) {
    newEmpIndex = 0;
    showNewEmployeeImportModal();
  } else {
    continueProcessingParsedRows();
  }
}

function continueProcessingParsedRows() {
  currentDailyRecords = [];
  pendingModalQueue = [];

  for (const row of pendingParsedRows) {
    const profile = employeesMap.get(row.empNo);
    const knownName = profile ? profile.knownName : (row.excelKnownName || row.empNo);
    const fullName = profile ? profile.fullName : row.excelFullName;
    const hasSecondPunch = row.in2 !== null && row.out2 !== null;

    const rec = {
      date: row.date || currentDailyDate,
      empNo: row.empNo,
      fullName,
      knownName,
      division: profile?.division || row.division,
      in1: row.in1,
      out1: row.out1,
      in2: row.in2,
      out2: row.out2,
      hasSecondPunch,
      shift: "",
      earlyOT: 0,
      normalOT: 0,
      totalOT: 0,
      inDisplay: minsToTimeStr(row.in1),
      outDisplay: minsToTimeStr(row.out1),
      notes: ""
    };

    const autoCheck = detectShiftAuto(row.in1);

    if (hasSecondPunch || !autoCheck.auto) {
      rec.suggestedShift1 = autoCheck.auto ? autoCheck.shift : autoCheck.suggested;
      if (hasSecondPunch) {
        const auto2 = detectShiftAuto(row.in2);
        rec.suggestedShift2 = auto2.auto ? auto2.shift : auto2.suggested;
      }
      pendingModalQueue.push(rec);
    } else {
      rec.shift = autoCheck.shift;
      const ot = calculateSinglePunchOT(row.in1, row.out1, rec.shift);
      rec.earlyOT = ot.earlyOT;
      rec.normalOT = ot.normalOT;
      rec.totalOT = ot.totalOT;
      rec.notes = ot.isShortLeaveEvening ? "Short Leave Evening" : "";
    }

    currentDailyRecords.push(rec);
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
      const otMain = calculateSinglePunchOT(rec.in1, rec.out1, shift1);
      const otExtraFull = calculateFullDurationOT(rec.in2, rec.out2);
      rec.shift = `${shift1} (+Full OT)`;
      rec.earlyOT = otMain.earlyOT;
      rec.normalOT = Number((otMain.normalOT + otExtraFull).toFixed(2));
      rec.totalOT = Number((rec.earlyOT + rec.normalOT).toFixed(2));
      rec.notes = joinNotes(
        `Main: P1 (${shift1}) | Full OT P2: ${otExtraFull}h`,
        otMain.isShortLeaveEvening ? "Short Leave Evening" : ""
      );
    } else if (mode === "main2_ot1") {
      const otMain = calculateSinglePunchOT(rec.in2, rec.out2, shift2);
      const otExtraFull = calculateFullDurationOT(rec.in1, rec.out1);
      rec.shift = `${shift2} (+Full OT)`;
      rec.earlyOT = otMain.earlyOT;
      rec.normalOT = Number((otMain.normalOT + otExtraFull).toFixed(2));
      rec.totalOT = Number((rec.earlyOT + rec.normalOT).toFixed(2));
      rec.notes = joinNotes(
        `Main: P2 (${shift2}) | Full OT P1: ${otExtraFull}h`,
        otMain.isShortLeaveEvening ? "Short Leave Evening" : ""
      );
    } else {
      const ot1 = calculateSinglePunchOT(rec.in1, rec.out1, shift1);
      const ot2 = calculateSinglePunchOT(rec.in2, rec.out2, shift2);
      rec.shift = `${shift1} + ${shift2}`;
      rec.earlyOT = Number((ot1.earlyOT + ot2.earlyOT).toFixed(2));
      rec.normalOT = Number((ot1.normalOT + ot2.normalOT).toFixed(2));
      rec.totalOT = Number((ot1.totalOT + ot2.totalOT).toFixed(2));
      rec.notes = joinNotes(
        `2 Shifts (${shift1} & ${shift2})`,
        (ot1.isShortLeaveEvening || ot2.isShortLeaveEvening) ? "Short Leave Evening" : ""
      );
    }
  } else {
    rec.shift = shift1;
    const ot = calculateSinglePunchOT(rec.in1, rec.out1, shift1);
    rec.earlyOT = ot.earlyOT;
    rec.normalOT = ot.normalOT;
    rec.totalOT = ot.totalOT;
    rec.notes = ot.isShortLeaveEvening ? "Short Leave Evening" : "";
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
  // Always sort ascending by Emp No
  currentDailyRecords.sort((a, b) => compareEmpNo(a.empNo, b.empNo));

  const tbody = document.getElementById("daily-table-body");
  tbody.innerHTML = "";
  let sumOT = 0;

  currentDailyRecords.forEach((r, idx) => {
    sumOT += r.totalOT;
    const tr = document.createElement("tr");
    tr.innerHTML = `
      <td><strong>${r.empNo}</strong></td>
      <td>${r.knownName}</td>
      <td>${r.inDisplay}</td>
      <td>${r.outDisplay}</td>
      <td>${r.shift}</td>
      <td>${r.earlyOT.toFixed(1)}</td>
      <td>${r.normalOT.toFixed(1)}</td>
      <td><strong>${r.totalOT.toFixed(1)}</strong></td>
      <td>${r.notes || ""}</td>
      <td><button class="btn btn-secondary btn-edit-upload" data-idx="${idx}" style="padding:0.3rem 0.6rem;font-size:0.8rem;">✏️ Edit</button></td>
    `;
    tbody.appendChild(tr);
  });

  document.querySelectorAll(".btn-edit-upload").forEach(btn => {
    btn.addEventListener("click", () => openEditShiftModal("upload", Number(btn.dataset.idx)));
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
// 7. DAILY HISTORY TAB (View by Date, Edit Shift/Notes, Export, Print, Delete)
// =========================================================================
function renderDailyHistory() {
  const selectedDate = document.getElementById("history-date-picker").value;
  const statusEl = document.getElementById("history-status");
  const card = document.getElementById("history-results-card");
  const exportBtn = document.getElementById("export-history-btn");
  const printBtn = document.getElementById("print-history-btn");
  const deleteBtn = document.getElementById("delete-history-btn");

  if (!selectedDate) {
    statusEl.textContent = "Please select a date from the calendar.";
    card.classList.add("hidden");
    exportBtn.classList.add("hidden");
    printBtn.classList.add("hidden");
    deleteBtn.classList.add("hidden");
    return;
  }

  const dayRecords = cachedAllRecords
    .filter(r => r.date === selectedDate)
    .map(r => {
      const key = String(r.empNo || "").trim().toUpperCase();
      const profile = employeesMap.get(key);
      return {
        ...r,
        empNo: key,
        knownName: profile ? profile.knownName : r.knownName,
        fullName: profile ? profile.fullName : r.fullName
      };
    })
    .sort((a, b) => compareEmpNo(a.empNo, b.empNo));

  currentHistoryDate = selectedDate;
  currentHistoryRecords = dayRecords;

  if (!dayRecords.length) {
    statusEl.textContent = `No saved OT records found for ${selectedDate}. (If older than 120 days, load 5-Year Drive Archive first.)`;
    card.classList.add("hidden");
    exportBtn.classList.add("hidden");
    printBtn.classList.add("hidden");
    deleteBtn.classList.add("hidden");
    return;
  }

  const tbody = document.getElementById("history-table-body");
  tbody.innerHTML = "";
  let sumOT = 0;

  dayRecords.forEach((r, idx) => {
    sumOT += Number(r.totalOT || 0);
    const tr = document.createElement("tr");
    tr.innerHTML = `
      <td><strong>${r.empNo}</strong></td>
      <td>${r.knownName}</td>
      <td>${r.inDisplay}</td>
      <td>${r.outDisplay}</td>
      <td>${r.shift}</td>
      <td>${Number(r.earlyOT || 0).toFixed(1)}</td>
      <td>${Number(r.normalOT || 0).toFixed(1)}</td>
      <td><strong>${Number(r.totalOT || 0).toFixed(1)}</strong></td>
      <td>${r.notes || ""}</td>
      <td><button class="btn btn-secondary btn-edit-history" data-idx="${idx}" style="padding:0.3rem 0.6rem;font-size:0.8rem;">✏️ Edit</button></td>
    `;
    tbody.appendChild(tr);
  });

  document.querySelectorAll(".btn-edit-history").forEach(btn => {
    btn.addEventListener("click", () => openEditShiftModal("history", Number(btn.dataset.idx)));
  });

  document.getElementById("history-date-title").textContent = `Daily OT Results — ${selectedDate}`;
  document.getElementById("history-summary-badge").textContent =
    `${dayRecords.length} Staff | Total OT: ${sumOT.toFixed(1)} hrs`;
  statusEl.textContent = "";
  card.classList.remove("hidden");
  exportBtn.classList.remove("hidden");
  printBtn.classList.remove("hidden");
  deleteBtn.classList.remove("hidden");
}

document.getElementById("load-history-btn").addEventListener("click", renderDailyHistory);
document.getElementById("history-date-picker").addEventListener("change", renderDailyHistory);
document.getElementById("print-history-btn").addEventListener("click", () => window.print());

document.getElementById("delete-history-btn").addEventListener("click", async () => {
  if (!currentHistoryDate) return;
  const confirmed = confirm(
    `${currentHistoryDate} දිනට අදාළ සියලුම OT දත්ත Firebase Database එකෙන් Delete කරන්නද?`
  );
  if (!confirmed) return;

  const statusEl = document.getElementById("history-status");
  statusEl.textContent = `Deleting ${currentHistoryDate}...`;
  try {
    await deleteDoc(doc(db, "daily_ot", currentHistoryDate));
    cachedAllRecords = cachedAllRecords.filter(r => r.date !== currentHistoryDate);
    renderDailyHistory();
    renderMonthlySummary();
    renderEmployeeCards();
    statusEl.textContent = `🗑️ Deleted ${currentHistoryDate} from Firebase successfully.`;
  } catch (err) {
    statusEl.textContent = "Delete failed: " + err.message;
  }
});

// =========================================================================
// 8. FIREBASE FIRESTORE (120 DAYS) & GOOGLE DRIVE JSON SYNC (5 YEARS)
// =========================================================================
document.getElementById("save-daily-btn").addEventListener("click", async () => {
  const statusEl = document.getElementById("upload-status");
  if (!currentDailyDate || !currentDailyRecords.length) return;

  statusEl.textContent = "Saving to Firebase Firestore...";
  try {
    const cleanRecords = [...currentDailyRecords]
      .sort((a, b) => compareEmpNo(a.empNo, b.empNo))
      .map(r => ({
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
        notes: r.notes || ""
      }));

    await setDoc(doc(db, "daily_ot", currentDailyDate), {
      date: currentDailyDate,
      updatedAt: new Date().toISOString(),
      records: cleanRecords
    });

    statusEl.textContent = "Saved to Firebase! Syncing to Google Drive JSON...";
    await syncToGoogleDrive([{ date: currentDailyDate, records: cleanRecords }]);

    await loadRecordsFromFirebase();
    document.getElementById("history-date-picker").value = currentDailyDate;
    renderDailyHistory();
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
    renderDailyHistory();
    renderMonthlySummary();
    renderEmployeeCards();
    statusEl.textContent = `✅ Synced ${allDays.length} days to Google Drive. Pruned ${toDelete.length} days older than 120 days from Firebase.`;
  } catch (err) {
    statusEl.textContent = "Error during backup/prune: " + err.message;
  }
}

document.getElementById("btn-backup-and-prune").addEventListener("click", backupAndPrune120Days);
document.getElementById("sync-drive-btn").addEventListener("click", backupAndPrune120Days);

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

    (data.days || []).forEach(day => {
      (day.records || []).forEach(r => map.set(`${r.date}_${r.empNo}`, r));
    });
    cachedAllRecords.forEach(r => map.set(`${r.date}_${r.empNo}`, r));

    cachedAllRecords = Array.from(map.values());
    renderDailyHistory();
    renderMonthlySummary();
    renderEmployeeCards();
    statusEl.textContent = `✅ Loaded ${cachedAllRecords.length} total records (including 5-year Drive archive).`;
  } catch (err) {
    statusEl.textContent = "Failed to load archive: " + err.message;
  }
});

// =========================================================================
// 9. MONTHLY SUMMARY (24th to 23rd) & EMPLOYEE PROFILES (Matched by EMP.NO)
// =========================================================================
function getFilteredRecords(startISO, endISO) {
  return cachedAllRecords.filter(r => r.date >= startISO && r.date <= endISO);
}

function groupByEmployee(records, includeAllRegistered = false) {
  const map = new Map();

  if (includeAllRegistered) {
    employeesMap.forEach((profile, empNo) => {
      map.set(empNo, {
        empNo,
        knownName: profile.knownName,
        fullName: profile.fullName,
        division: profile.division || "GENERAL SERVICE",
        days: 0,
        earlyOT: 0,
        normalOT: 0,
        totalOT: 0,
        logs: []
      });
    });
  }

  records.forEach(r => {
    const key = String(r.empNo || "").trim().toUpperCase();
    const profile = employeesMap.get(key);
    if (!map.has(key)) {
      map.set(key, {
        empNo: key,
        knownName: profile ? profile.knownName : r.knownName,
        fullName: profile ? profile.fullName : r.fullName,
        division: profile?.division || r.division || "",
        days: 0,
        earlyOT: 0,
        normalOT: 0,
        totalOT: 0,
        logs: []
      });
    }
    const emp = map.get(key);
    emp.days += 1;
    emp.earlyOT = Number((emp.earlyOT + (r.earlyOT || 0)).toFixed(2));
    emp.normalOT = Number((emp.normalOT + (r.normalOT || 0)).toFixed(2));
    emp.totalOT = Number((emp.totalOT + (r.totalOT || 0)).toFixed(2));
    emp.logs.push(r);
  });

  return Array.from(map.values()).sort((a, b) => compareEmpNo(a.empNo, b.empNo));
}

function renderMonthlySummary() {
  const start = document.getElementById("cycle-start").value;
  const end = document.getElementById("cycle-end").value;
  const filtered = getFilteredRecords(start, end);
  const grouped = groupByEmployee(filtered, false);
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

  const grouped = groupByEmployee(getFilteredRecords(start, end), true).filter(emp =>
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
  const grouped = groupByEmployee(getFilteredRecords(start, end), true);
  const emp = grouped.find(e => e.empNo === empNo.toUpperCase());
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

  if (!emp.logs.length) {
    tbody.innerHTML = `<tr><td colspan="8" style="text-align:center;color:#64748b;">No attendance logs in this period.</td></tr>`;
  } else {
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
  }

  document.getElementById("profile-detail-card").classList.remove("hidden");
  document.getElementById("profile-detail-card").scrollIntoView({ behavior: "smooth" });
}

document.getElementById("pd-close-btn").addEventListener("click", () => {
  document.getElementById("profile-detail-card").classList.add("hidden");
});
document.getElementById("pd-print-btn").addEventListener("click", () => window.print());

// =========================================================================
// 10. EXCEL EXPORTS (Daily, History, Monthly, Profile) — Sorted by Emp No
// =========================================================================
function exportToExcel(rows, filename) {
  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "OT Report");
  XLSX.writeFile(wb, filename);
}

document.getElementById("export-daily-btn").addEventListener("click", () => {
  const sortedDaily = [...currentDailyRecords].sort((a, b) => compareEmpNo(a.empNo, b.empNo));
  const data = sortedDaily.map(r => ({
    Date: r.date,
    "Emp No": r.empNo,
    "Known Name": r.knownName,
    "Full Name": r.fullName,
    In: r.inDisplay,
    Out: r.outDisplay,
    Shift: r.shift,
    "Early OT (h)": r.earlyOT,
    "Normal OT (h)": r.normalOT,
    "Total OT (h)": r.totalOT,
    Notes: r.notes || ""
  }));
  exportToExcel(data, `Daily_OT_${currentDailyDate}.xlsx`);
});

document.getElementById("export-history-btn").addEventListener("click", () => {
  if (!currentHistoryDate || !currentHistoryRecords.length) return;
  const sortedHistory = [...currentHistoryRecords].sort((a, b) => compareEmpNo(a.empNo, b.empNo));
  const data = sortedHistory.map(r => ({
    Date: r.date,
    "Emp No": r.empNo,
    "Known Name": r.knownName,
    "Full Name": r.fullName,
    In: r.inDisplay,
    Out: r.outDisplay,
    Shift: r.shift,
    "Early OT (h)": r.earlyOT,
    "Normal OT (h)": r.normalOT,
    "Total OT (h)": r.totalOT,
    Notes: r.notes || ""
  }));
  exportToExcel(data, `Daily_OT_${currentHistoryDate}.xlsx`);
});

document.getElementById("export-monthly-btn").addEventListener("click", () => {
  const start = document.getElementById("cycle-start").value;
  const end = document.getElementById("cycle-end").value;
  const grouped = groupByEmployee(getFilteredRecords(start, end), false)
    .sort((a, b) => compareEmpNo(a.empNo, b.empNo));
  const data = grouped.map(e => ({
    "Emp No": e.empNo,
    "Known Name": e.knownName,
    "Full Name": e.fullName,
    "Days Worked": e.days,
    "Early OT (h)": e.earlyOT,
    "Normal OT (h)": e.normalOT,
    "Total OT (h)": e.totalOT
  }));
  exportToExcel(data, `Monthly_OT_${start}_to_${end}.xlsx`);
});

document.getElementById("pd-export-btn").addEventListener("click", () => {
  if (!activeProfileEmp) return;
  const sortedLogs = [...activeProfileEmp.logs].sort((a, b) => a.date.localeCompare(b.date));
  const data = sortedLogs.map(r => ({
    Date: r.date,
    "Emp No": activeProfileEmp.empNo,
    "Known Name": activeProfileEmp.knownName,
    Shift: r.shift,
    In: r.inDisplay,
    Out: r.outDisplay,
    "Early OT (h)": r.earlyOT,
    "Normal OT (h)": r.normalOT,
    "Total OT (h)": r.totalOT,
    Notes: r.notes || ""
  }));
  exportToExcel(data, `Profile_OT_${activeProfileEmp.empNo}_${activeProfileEmp.knownName}.xlsx`);
});
