/**
 * Easy Contact - Web Admin Portal Logic
 * -------------------------------------
 * - Simple session-based login gate using credentials from ../config.js
 * - Full CRUD operations against Google Apps Script (Code.gs)
 * - Drag-and-drop & file-picker Excel/CSV bulk upload via SheetJS (XLSX)
 * - Cascading Zone -> Range -> District filters, copy-to-clipboard, Dark/Light theme
 */

(function () {
  "use strict";

  const CONFIG = window.APP_CONFIG || {};
  const API_URL = (CONFIG.API_URL || "").trim();
  const CREDS = CONFIG.ADMIN_CREDENTIALS || { username: "admin", password: "password123" };
  const SESSION_KEY = "easy_contact_admin_logged_in";
  const THEME_KEY = "easy_contact_admin_theme";
  const DB_DATE_CACHE_KEY = "easy_contact_db_last_updated";

  let allContacts = [];
  let parsedUploadRows = [];
  let isBusy = false;

  // Login Elements
  const loginScreen = document.getElementById("loginScreen");
  const loginForm = document.getElementById("loginForm");
  const loginUsername = document.getElementById("loginUsername");
  const loginPassword = document.getElementById("loginPassword");
  const loginError = document.getElementById("loginError");
  const loginTitle = document.getElementById("loginTitle");

  // Dashboard Elements
  const dashboard = document.getElementById("dashboard");
  const adminTitle = document.getElementById("adminTitle");
  const configWarning = document.getElementById("configWarning");
  const refreshBtn = document.getElementById("refreshBtn");
  const logoutBtn = document.getElementById("logoutBtn");
  const themeToggleBtn = document.getElementById("themeToggleBtn");
  const toastContainer = document.getElementById("toastContainer");

  // Stats
  const statTotal = document.getElementById("statTotal");
  const statZones = document.getElementById("statZones");
  const statRanges = document.getElementById("statRanges");
  const statDistricts = document.getElementById("statDistricts");

  // DB Last Updated Bar
  const dbLastUpdatedDisplay = document.getElementById("dbLastUpdatedDisplay");
  const dbLastUpdatedInput = document.getElementById("dbLastUpdatedInput");
  const markTodayBtn = document.getElementById("markTodayBtn");
  const saveDbDateBtn = document.getElementById("saveDbDateBtn");

  // CRUD Form
  const contactForm = document.getElementById("contactForm");
  const formHeading = document.getElementById("formHeading");
  const editingBadge = document.getElementById("editingBadge");
  const editingIdLabel = document.getElementById("editingIdLabel");
  const contactIdInput = document.getElementById("contactId");
  const inputZone = document.getElementById("inputZone");
  const inputRange = document.getElementById("inputRange");
  const inputDistrict = document.getElementById("inputDistrict");
  const inputName = document.getElementById("inputName");
  const inputMobile = document.getElementById("inputMobile");
  const saveBtn = document.getElementById("saveBtn");
  const cancelEditBtn = document.getElementById("cancelEditBtn");

  // Bulk Upload & Drag-and-Drop
  const dropZone = document.getElementById("dropZone");
  const excelFileInput = document.getElementById("excelFileInput");
  const fileBadge = document.getElementById("fileBadge");
  const uploadPreview = document.getElementById("uploadPreview");
  const clearFileBtn = document.getElementById("clearFileBtn");
  const bulkModeSelect = document.getElementById("bulkModeSelect");
  const bulkUploadBtn = document.getElementById("bulkUploadBtn");
  const downloadTemplateBtn = document.getElementById("downloadTemplateBtn");

  // Filters & Table
  const filterZone = document.getElementById("filterZone");
  const filterRange = document.getElementById("filterRange");
  const filterDistrict = document.getElementById("filterDistrict");
  const filterSearch = document.getElementById("filterSearch");
  const clearFiltersBtn = document.getElementById("clearFiltersBtn");
  const tableCount = document.getElementById("tableCount");
  const contactsTableBody = document.getElementById("contactsTableBody");

  /* --------------------------------------------------------------------------
   * Initialization, Theme & Auth
   * ----------------------------------------------------------------------- */

  function init() {
    if (CONFIG.APP_NAME) {
      loginTitle.textContent = CONFIG.APP_NAME;
      adminTitle.textContent = CONFIG.APP_NAME + " Admin";
      document.title = CONFIG.APP_NAME + " — Web Admin";
    }

    initTheme();
    initDbDateDisplay();
    bindEvents();

    if (sessionStorage.getItem(SESSION_KEY) === "true") {
      showDashboard();
    } else {
      showLogin();
    }
  }

  function initTheme() {
    const saved = localStorage.getItem(THEME_KEY) || "light";
    applyTheme(saved);
  }

  function applyTheme(theme) {
    const isDark = theme === "dark";
    document.documentElement.setAttribute("data-theme", isDark ? "dark" : "light");
    if (themeToggleBtn) {
      themeToggleBtn.querySelector(".icon-moon").classList.toggle("hidden", isDark);
      themeToggleBtn.querySelector(".icon-sun").classList.toggle("hidden", !isDark);
    }
  }

  function toggleTheme() {
    const current = document.documentElement.getAttribute("data-theme") === "dark" ? "dark" : "light";
    const next = current === "dark" ? "light" : "dark";
    localStorage.setItem(THEME_KEY, next);
    applyTheme(next);
  }

  function showLogin() {
    loginScreen.classList.remove("hidden");
    dashboard.classList.add("hidden");
  }

  function showDashboard() {
    loginScreen.classList.add("hidden");
    dashboard.classList.remove("hidden");

    if (!isApiConfigured()) {
      configWarning.classList.remove("hidden");
      contactsTableBody.innerHTML = `<tr><td colspan="7" class="empty-cell">Configure <code>API_URL</code> in <code>config.js</code> to load contacts.</td></tr>`;
      return;
    }

    configWarning.classList.add("hidden");
    fetchContacts();
  }

  function isApiConfigured() {
    return Boolean(API_URL && API_URL.startsWith("http"));
  }

  /* --------------------------------------------------------------------------
   * Event Bindings
   * ----------------------------------------------------------------------- */

  function bindEvents() {
    loginForm.addEventListener("submit", (e) => {
      e.preventDefault();
      const user = loginUsername.value.trim();
      const pass = loginPassword.value;

      if (user === CREDS.username && pass === CREDS.password) {
        loginError.classList.add("hidden");
        sessionStorage.setItem(SESSION_KEY, "true");
        loginForm.reset();
        showDashboard();
      } else {
        loginError.classList.remove("hidden");
      }
    });

    logoutBtn.addEventListener("click", () => {
      sessionStorage.removeItem(SESSION_KEY);
      resetForm();
      showLogin();
    });

    themeToggleBtn.addEventListener("click", toggleTheme);
    refreshBtn.addEventListener("click", () => fetchContacts());
    markTodayBtn.addEventListener("click", () => {
      dbLastUpdatedInput.value = getTodayIsoDate();
    });
    saveDbDateBtn.addEventListener("click", handleSaveDbDate);

    // CRUD Form & Cascading Selects
    contactForm.addEventListener("submit", handleSaveContact);
    cancelEditBtn.addEventListener("click", resetForm);
    inputZone.addEventListener("change", () => {
      populateFormRangeOptions();
      populateFormDistrictOptions();
    });
    inputRange.addEventListener("change", populateFormDistrictOptions);

    // Drag & Drop + File Picker
    dropZone.addEventListener("click", (e) => {
      if (e.target === clearFileBtn) return;
      excelFileInput.click();
    });
    dropZone.addEventListener("keydown", (e) => {
      if (e.key === "Enter" || e.key === " ") {
        e.preventDefault();
        excelFileInput.click();
      }
    });
    dropZone.addEventListener("dragover", (e) => {
      e.preventDefault();
      dropZone.classList.add("drag-over");
    });
    ["dragleave", "dragend"].forEach((evt) => {
      dropZone.addEventListener(evt, () => dropZone.classList.remove("drag-over"));
    });
    dropZone.addEventListener("drop", (e) => {
      e.preventDefault();
      dropZone.classList.remove("drag-over");
      const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      if (file) processSelectedFile(file);
    });

    excelFileInput.addEventListener("change", (e) => {
      processSelectedFile(e.target.files[0]);
    });
    clearFileBtn.addEventListener("click", (e) => {
      e.stopPropagation();
      clearSelectedFile();
    });

    bulkUploadBtn.addEventListener("click", handleBulkUpload);
    downloadTemplateBtn.addEventListener("click", downloadSampleTemplate);

    // Table Filters
    filterZone.addEventListener("change", () => {
      populateRangeFilter();
      populateDistrictFilter();
      renderTable();
    });
    filterRange.addEventListener("change", () => {
      populateDistrictFilter();
      renderTable();
    });
    filterDistrict.addEventListener("change", renderTable);
    filterSearch.addEventListener("input", renderTable);

    clearFiltersBtn.addEventListener("click", () => {
      filterZone.value = "";
      populateRangeFilter();
      populateDistrictFilter();
      filterSearch.value = "";
      renderTable();
    });

    // Navbar active highlight
    const navLinks = document.querySelectorAll('.nav-link[href^="#"]');
    navLinks.forEach((link) => {
      link.addEventListener("click", () => {
        navLinks.forEach((l) => l.classList.toggle("active", l === link));
      });
    });
  }

  /* --------------------------------------------------------------------------
   * API Communication (Google Apps Script)
   * ----------------------------------------------------------------------- */

  async function fetchContacts() {
    if (!isApiConfigured()) return;

    setBusy(true, "Syncing contacts...");
    try {
      const res = await fetch(API_URL + "?action=list", { method: "GET" });
      if (!res.ok) throw new Error("HTTP " + res.status);

      const result = await res.json();
      if (result.status !== "success" || !Array.isArray(result.data)) {
        throw new Error(result.message || "Unexpected response from Google Sheet");
      }

      allContacts = result.data;
      if (result.dbLastUpdated) {
        localStorage.setItem(DB_DATE_CACHE_KEY, result.dbLastUpdated);
        renderDbLastUpdated(result.dbLastUpdated);
      } else {
        initDbDateDisplay();
      }
      updateStats();
      populateFilterDropdowns();
      populateFormDropdowns();
      renderTable();
    } catch (err) {
      showToast("error", "Failed to load contacts: " + err.message);
      contactsTableBody.innerHTML = `<tr><td colspan="7" class="empty-cell">Unable to load contacts from Google Sheet.</td></tr>`;
    } finally {
      setBusy(false);
    }
  }

  /**
   * Sends POST JSON as text/plain to avoid CORS preflight with Google Apps Script.
   */
  async function postToSheet(payload) {
    if (!isApiConfigured()) {
      throw new Error("API_URL is not configured in config.js.");
    }

    const res = await fetch(API_URL, {
      method: "POST",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: JSON.stringify(payload)
    });

    if (!res.ok) {
      throw new Error("HTTP " + res.status);
    }

    const result = await res.json();
    if (result.status !== "success") {
      throw new Error(result.message || "Operation failed");
    }

    return result;
  }

  /* --------------------------------------------------------------------------
   * CRUD Operations (Insert, Update, Delete)
   * ----------------------------------------------------------------------- */

  async function handleSaveContact(e) {
    e.preventDefault();
    if (isBusy) return;

    const id = contactIdInput.value.trim();
    const record = {
      ID: id,
      Zone: inputZone.value.trim(),
      Range: inputRange.value.trim(),
      District: inputDistrict.value.trim(),
      Name: inputName.value.trim(),
      Mobile: inputMobile.value.trim()
    };

    if (!record.Name || !record.Mobile) {
      showToast("error", "Name and Mobile are required.");
      return;
    }

    const action = id ? "update" : "create";
    setBusy(true, id ? "Updating contact..." : "Adding contact...");

    try {
      await postToSheet({ action, data: record });
      resetForm();
      await fetchContacts();
      showToast("success", id ? "Contact updated in Google Sheet." : "New contact added to Google Sheet.");
    } catch (err) {
      showToast("error", "Save failed: " + err.message);
    } finally {
      setBusy(false);
    }
  }

  function startEditContact(contact) {
    contactIdInput.value = contact.ID;

    populateFormDropdowns({
      zone: contact.Zone,
      range: contact.Range,
      district: contact.District
    });

    inputName.value = contact.Name;
    inputMobile.value = contact.Mobile;

    formHeading.textContent = "Update Contact";
    editingIdLabel.textContent = contact.ID;
    editingBadge.classList.remove("hidden");
    saveBtn.textContent = "Save Changes";
    cancelEditBtn.classList.remove("hidden");

    document.getElementById("sectionManage").scrollIntoView({ behavior: "smooth" });
    inputName.focus();
  }

  function resetForm() {
    contactForm.reset();
    contactIdInput.value = "";
    populateFormDropdowns({ zone: "", range: "", district: "" });
    formHeading.textContent = "Add New Contact";
    editingBadge.classList.add("hidden");
    editingIdLabel.textContent = "";
    saveBtn.textContent = "Add Contact";
    cancelEditBtn.classList.add("hidden");
  }

  async function handleDeleteContact(contact) {
    if (isBusy) return;
    const confirmed = window.confirm(`Delete "${contact.Name}" (${contact.Mobile}) from Google Sheet?`);
    if (!confirmed) return;

    setBusy(true, "Deleting contact...");
    try {
      await postToSheet({ action: "delete", id: contact.ID });
      if (contactIdInput.value === contact.ID) {
        resetForm();
      }
      await fetchContacts();
      showToast("success", `Deleted contact #${contact.ID}.`);
    } catch (err) {
      showToast("error", "Delete failed: " + err.message);
    } finally {
      setBusy(false);
    }
  }

  /* --------------------------------------------------------------------------
   * Excel / CSV Bulk Upload (SheetJS)
   * ----------------------------------------------------------------------- */

  function clearSelectedFile() {
    excelFileInput.value = "";
    parsedUploadRows = [];
    bulkUploadBtn.disabled = true;
    uploadPreview.textContent = "No file selected.";
    fileBadge.classList.add("hidden");
  }

  function processSelectedFile(file) {
    parsedUploadRows = [];
    bulkUploadBtn.disabled = true;

    if (!file) {
      clearSelectedFile();
      return;
    }

    if (typeof XLSX === "undefined") {
      showToast("error", "SheetJS library failed to load. Check internet connection.");
      return;
    }

    const reader = new FileReader();
    reader.onload = function (evt) {
      try {
        const data = new Uint8Array(evt.target.result);
        const workbook = XLSX.read(data, { type: "array" });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        const rawRows = XLSX.utils.sheet_to_json(worksheet, { defval: "" });

        parsedUploadRows = rawRows
          .map(normalizeImportedRow)
          .filter((row) => row.Name && row.Mobile);

        fileBadge.classList.remove("hidden");

        if (parsedUploadRows.length === 0) {
          uploadPreview.textContent = `No valid rows in "${file.name}"`;
          showToast("error", "Ensure columns include Name and Mobile.");
          return;
        }

        uploadPreview.textContent = `${file.name} • ${parsedUploadRows.length} rows ready`;
        bulkUploadBtn.disabled = isBusy;
      } catch (err) {
        clearSelectedFile();
        showToast("error", "Failed to parse file: " + err.message);
      }
    };

    reader.readAsArrayBuffer(file);
  }

  /**
   * Maps spreadsheet column headers case-insensitively to canonical fields.
   */
  function normalizeImportedRow(raw) {
    const lookup = {};
    Object.keys(raw).forEach((key) => {
      lookup[String(key).trim().toLowerCase()] = raw[key];
    });

    return {
      ID: String(lookup.id || "").trim(),
      Zone: String(lookup.zone || "").trim(),
      Range: String(lookup.range || "").trim(),
      District: String(lookup.district || "").trim(),
      Name: String(lookup.name || lookup["person name"] || "").trim(),
      Mobile: String(lookup.mobile || lookup["mobile number"] || lookup.phone || "").trim()
    };
  }

  async function handleBulkUpload() {
    if (isBusy || parsedUploadRows.length === 0) return;

    const mode = bulkModeSelect.value;
    if (mode === "replace") {
      const ok = window.confirm(
        `Replace ALL existing rows in Google Sheet with ${parsedUploadRows.length} uploaded rows?`
      );
      if (!ok) return;
    }

    setBusy(true, `Uploading ${parsedUploadRows.length} rows...`);
    try {
      const result = await postToSheet({
        action: "bulk",
        mode: mode,
        rows: parsedUploadRows
      });

      const s = result.summary || {};
      clearSelectedFile();
      await fetchContacts();
      showToast(
        "success",
        `Bulk upload: ${s.inserted || 0} inserted, ${s.updated || 0} updated, ${s.skipped || 0} skipped.`
      );
    } catch (err) {
      showToast("error", "Bulk upload failed: " + err.message);
    } finally {
      setBusy(false);
    }
  }

  function downloadSampleTemplate() {
    if (typeof XLSX === "undefined") {
      showToast("error", "SheetJS library is not loaded.");
      return;
    }

    const sample = [
      { Zone: "North Zone", Range: "Range A", District: "District 1", Name: "Amit Sharma", Mobile: "9876543210" },
      { Zone: "South Zone", Range: "Range B", District: "District 2", Name: "Priya Verma", Mobile: "9123456789" }
    ];

    const ws = XLSX.utils.json_to_sheet(sample);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Contacts");
    XLSX.writeFile(wb, "easy-contact-template.xlsx");
  }

  /* --------------------------------------------------------------------------
   * Stats, Cascading Selects & Table Rendering
   * ----------------------------------------------------------------------- */

  function uniqueSorted(values) {
    return Array.from(new Set(values.map((v) => String(v || "").trim()).filter(Boolean)))
      .sort((a, b) => a.localeCompare(b));
  }

  function updateStats() {
    statTotal.textContent = allContacts.length;
    statZones.textContent = uniqueSorted(allContacts.map((c) => c.Zone)).length;
    statRanges.textContent = uniqueSorted(allContacts.map((c) => c.Range)).length;
    statDistricts.textContent = uniqueSorted(allContacts.map((c) => c.District)).length;
  }

  function setSelectOptions(selectEl, defaultLabel, items, prevValue, ensureValue) {
    const list = items.slice();
    const extra = String(ensureValue || "").trim();
    if (extra && !list.includes(extra)) {
      list.push(extra);
      list.sort((a, b) => a.localeCompare(b));
    }

    selectEl.innerHTML = `<option value="">${escapeHtml(defaultLabel)}</option>`;
    list.forEach((item) => {
      const opt = document.createElement("option");
      opt.value = item;
      opt.textContent = item;
      selectEl.appendChild(opt);
    });
    selectEl.value = list.includes(prevValue) ? prevValue : "";
  }

  /**
   * Populates a Zone -> Range -> District cascading <select> group.
   */
  function syncCascadeSelects(group, level, preset) {
    const { zoneEl, rangeEl, districtEl, labels, ensurePreset } = group;

    if (level === "all") {
      const z = preset && preset.zone !== undefined ? preset.zone : zoneEl.value;
      setSelectOptions(zoneEl, labels.zone, uniqueSorted(allContacts.map((c) => c.Zone)), z, ensurePreset ? z : "");
    }

    if (level === "all" || level === "range") {
      const z = zoneEl.value;
      const r = preset && preset.range !== undefined ? preset.range : rangeEl.value;
      const subset = z ? allContacts.filter((c) => c.Zone === z) : allContacts;
      setSelectOptions(rangeEl, labels.range, uniqueSorted(subset.map((c) => c.Range)), r, ensurePreset ? r : "");
    }

    const z = zoneEl.value;
    const r = rangeEl.value;
    const d = preset && preset.district !== undefined ? preset.district : districtEl.value;
    const districtSubset = allContacts.filter((c) => {
      if (z && c.Zone !== z) return false;
      if (r && c.Range !== r) return false;
      return true;
    });
    setSelectOptions(
      districtEl,
      labels.district,
      uniqueSorted(districtSubset.map((c) => c.District)),
      d,
      ensurePreset ? d : ""
    );
  }

  const FORM_CASCADE = {
    zoneEl: inputZone,
    rangeEl: inputRange,
    districtEl: inputDistrict,
    labels: { zone: "Select Zone", range: "Select Range", district: "Select District" },
    ensurePreset: true
  };

  const FILTER_CASCADE = {
    zoneEl: filterZone,
    rangeEl: filterRange,
    districtEl: filterDistrict,
    labels: { zone: "All Zones", range: "All Ranges", district: "All Districts" },
    ensurePreset: false
  };

  function populateFormDropdowns(preset) {
    syncCascadeSelects(FORM_CASCADE, "all", preset);
  }

  function populateFormRangeOptions() {
    syncCascadeSelects(FORM_CASCADE, "range");
  }

  function populateFormDistrictOptions() {
    syncCascadeSelects(FORM_CASCADE, "district");
  }

  function populateFilterDropdowns() {
    syncCascadeSelects(FILTER_CASCADE, "all");
  }

  function populateRangeFilter() {
    syncCascadeSelects(FILTER_CASCADE, "range");
  }

  function populateDistrictFilter() {
    syncCascadeSelects(FILTER_CASCADE, "district");
  }

  function getFilteredContacts() {
    const z = filterZone.value;
    const r = filterRange.value;
    const d = filterDistrict.value;
    const q = filterSearch.value.trim().toLowerCase();

    return allContacts.filter((c) => {
      if (z && c.Zone !== z) return false;
      if (r && c.Range !== r) return false;
      if (d && c.District !== d) return false;
      if (q) {
        const text = `${c.ID} ${c.Name} ${c.Mobile} ${c.Zone} ${c.Range} ${c.District}`.toLowerCase();
        if (!text.includes(q)) return false;
      }
      return true;
    });
  }

  function renderTable() {
    const filtered = getFilteredContacts();
    tableCount.textContent = `${filtered.length} of ${allContacts.length} records`;

    if (filtered.length === 0) {
      contactsTableBody.innerHTML = `<tr><td colspan="7" class="empty-cell">No matching contacts found.</td></tr>`;
      return;
    }

    const fragment = document.createDocumentFragment();

    filtered.forEach((contact) => {
      const tr = document.createElement("tr");

      const zoneHtml = contact.Zone
        ? `<span class="pill-badge pill-zone">${escapeHtml(contact.Zone)}</span>`
        : `<span class="muted-dash">—</span>`;

      const rangeHtml = contact.Range
        ? `<span class="pill-badge pill-range">${escapeHtml(contact.Range)}</span>`
        : `<span class="muted-dash">—</span>`;

      tr.innerHTML = `
        <td class="mono-number">${escapeHtml(contact.ID)}</td>
        <td>${zoneHtml}</td>
        <td>${rangeHtml}</td>
        <td>${escapeHtml(contact.District) || '<span class="muted-dash">—</span>'}</td>
        <td><strong>${escapeHtml(contact.Name)}</strong></td>
        <td>
          <div class="mobile-cell">
            <span class="mono-number">${escapeHtml(contact.Mobile)}</span>
            <button type="button" class="copy-btn" title="Copy mobile number" aria-label="Copy ${escapeHtml(contact.Mobile)}">
              <svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                <rect x="9" y="9" width="13" height="13" rx="2" ry="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/>
              </svg>
            </button>
          </div>
        </td>
        <td class="col-actions">
          <div class="row-actions">
            <button type="button" class="btn-icon-only edit-btn" title="Edit contact" aria-label="Edit ${escapeHtml(contact.Name)}">
              <svg viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                <path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/><path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/>
              </svg>
            </button>
            <button type="button" class="btn-icon-only btn-icon-danger delete-btn" title="Delete contact" aria-label="Delete ${escapeHtml(contact.Name)}">
              <svg viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                <polyline points="3 6 5 6 21 6"/><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"/>
              </svg>
            </button>
          </div>
        </td>
      `;

      const copyBtn = tr.querySelector(".copy-btn");
      copyBtn.addEventListener("click", () => copyMobile(contact.Mobile, copyBtn));
      tr.querySelector(".edit-btn").addEventListener("click", () => startEditContact(contact));
      tr.querySelector(".delete-btn").addEventListener("click", () => handleDeleteContact(contact));
      fragment.appendChild(tr);
    });

    contactsTableBody.innerHTML = "";
    contactsTableBody.appendChild(fragment);
  }

  async function copyMobile(mobile, btn) {
    try {
      await navigator.clipboard.writeText(mobile);
      btn.classList.add("copied");
      showToast("success", `Copied ${mobile} to clipboard`);
      setTimeout(() => btn.classList.remove("copied"), 1500);
    } catch {
      showToast("error", "Clipboard access blocked by browser.");
    }
  }

  /* --------------------------------------------------------------------------
   * Busy State & Toast Notifications
   * ----------------------------------------------------------------------- */

  function setBusy(busy, message) {
    isBusy = busy;
    refreshBtn.disabled = busy;
    refreshBtn.classList.toggle("btn-spinning", busy);
    saveBtn.disabled = busy;
    if (saveDbDateBtn) saveDbDateBtn.disabled = busy;
    bulkUploadBtn.disabled = busy || parsedUploadRows.length === 0;
    if (busy && message) {
      showToast("info", message, 2200);
    }
  }

  /* --------------------------------------------------------------------------
   * DB Last Updated (Marked by Admin)
   * ----------------------------------------------------------------------- */

  function initDbDateDisplay() {
    const cached = localStorage.getItem(DB_DATE_CACHE_KEY) || "";
    const configured = (CONFIG.DB_LAST_UPDATED || "").trim();
    const activeDate = cached || configured;
    renderDbLastUpdated(activeDate);
    if (!dbLastUpdatedInput.value) {
      dbLastUpdatedInput.value = getTodayIsoDate();
    }
  }

  function renderDbLastUpdated(dateLabel) {
    dbLastUpdatedDisplay.textContent = dateLabel ? dateLabel : "Not marked";
  }

  function getTodayIsoDate() {
    const now = new Date();
    const y = now.getFullYear();
    const m = String(now.getMonth() + 1).padStart(2, "0");
    const d = String(now.getDate()).padStart(2, "0");
    return `${y}-${m}-${d}`;
  }

  function formatDisplayDate(isoDate) {
    if (!isoDate) return "";
    const parts = isoDate.split("-");
    if (parts.length !== 3) return isoDate;
    const d = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
    if (isNaN(d.getTime())) return isoDate;
    return d.toLocaleDateString("en-GB", { day: "2-digit", month: "short", year: "numeric" });
  }

  async function handleSaveDbDate() {
    if (isBusy) return;
    const iso = dbLastUpdatedInput.value;
    if (!iso) {
      showToast("error", "Please select a date first.");
      return;
    }

    const formatted = formatDisplayDate(iso);
    localStorage.setItem(DB_DATE_CACHE_KEY, formatted);
    renderDbLastUpdated(formatted);

    if (!isApiConfigured()) {
      showToast("success", `Marked DB Last Updated on ${formatted}`);
      return;
    }

    setBusy(true, "Saving DB updated date...");
    try {
      await postToSheet({ action: "setLastUpdated", date: formatted });
      showToast("success", `DB Last Updated marked as ${formatted}`);
    } catch (err) {
      showToast("error", `Saved locally (${formatted}). Redeploy Code.gs to sync date to Mobile App.`);
    } finally {
      setBusy(false);
    }
  }

  function showToast(type, message, duration = 3500) {
    const toast = document.createElement("div");
    toast.className = `toast toast-${type}`;
    toast.innerHTML = `
      <span class="toast-msg">${escapeHtml(message)}</span>
      <button type="button" class="toast-close" aria-label="Dismiss">&times;</button>
    `;

    const dismiss = () => toast.remove();
    toast.querySelector(".toast-close").addEventListener("click", dismiss);

    toastContainer.appendChild(toast);
    setTimeout(dismiss, duration);
  }

  function escapeHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  document.addEventListener("DOMContentLoaded", init);
})();
