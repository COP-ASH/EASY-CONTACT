/**
 * Easy Contact - Mobile App Logic
 * --------------------------------
 * - Loads contact data from Google Apps Script Web App (configured in ../config.js)
 * - Caches directory locally in localStorage for instant loading / offline resilience
 * - Cascading Zone -> Range -> District filters
 * - Logs every Tap-to-Dial action into localStorage Dial History
 */

(function () {
  "use strict";

  const CONFIG = window.APP_CONFIG || {};
  const API_URL = (CONFIG.API_URL || "").trim();
  const COUNTRY_CODE = (CONFIG.COUNTRY_CODE || "+91").trim();

  const STORAGE_KEYS = {
    CONTACTS_CACHE: "easy_contact_directory_cache_v1",
    DIAL_HISTORY: "easy_contact_dial_history_v1",
    DB_LAST_UPDATED: "easy_contact_db_last_updated"
  };

  // Sample rows shown ONLY when config.js still contains the placeholder URL
  const SAMPLE_PREVIEW_CONTACTS = [
    { ID: "1", Zone: "North Zone", Range: "Range A", District: "District One", Name: "Sample Officer 1", Mobile: "9876543210" },
    { ID: "2", Zone: "North Zone", Range: "Range B", District: "District Two", Name: "Sample Officer 2", Mobile: "9123456789" },
    { ID: "3", Zone: "South Zone", Range: "Range C", District: "District Three", Name: "Sample Officer 3", Mobile: "9988776655" }
  ];

  let allContacts = [];

  // DOM References
  const appTitleEl = document.getElementById("appTitle");
  const syncStatusEl = document.getElementById("syncStatus");
  const setupBannerEl = document.getElementById("setupBanner");
  const refreshBtn = document.getElementById("refreshBtn");

  const zoneSelect = document.getElementById("zoneSelect");
  const rangeSelect = document.getElementById("rangeSelect");
  const districtSelect = document.getElementById("districtSelect");
  const quickSearch = document.getElementById("quickSearch");
  const resetFiltersBtn = document.getElementById("resetFiltersBtn");

  const contactCountEl = document.getElementById("contactCount");
  const dbUpdatedBadgeEl = document.getElementById("dbUpdatedBadge");
  const dbUpdatedDateEl = document.getElementById("dbUpdatedDate");
  const contactListEl = document.getElementById("contactList");

  const historyCountEl = document.getElementById("historyCount");
  const historyListEl = document.getElementById("historyList");
  const clearHistoryBtn = document.getElementById("clearHistoryBtn");

  const navTabs = document.querySelectorAll(".nav-tab");
  const pages = document.querySelectorAll(".page");

  /* --------------------------------------------------------------------------
   * Initialization
   * ----------------------------------------------------------------------- */

  function init() {
    if (CONFIG.APP_NAME) {
      appTitleEl.textContent = CONFIG.APP_NAME;
      document.title = CONFIG.APP_NAME;
    }

    registerServiceWorker();
    bindEvents();
    renderDbLastUpdated();
    renderDialHistory();
    loadContacts();
  }

  function registerServiceWorker() {
    if ("serviceWorker" in navigator) {
      navigator.serviceWorker.register("./sw.js").catch(() => {
        // Service worker requires HTTP(S); silently ignore on file://
      });
    }
  }

  function bindEvents() {
    // Bottom tab switching
    navTabs.forEach((tab) => {
      tab.addEventListener("click", () => {
        const targetId = tab.getAttribute("data-target");
        navTabs.forEach((t) => t.classList.toggle("active", t === tab));
        pages.forEach((p) => p.classList.toggle("active", p.id === targetId));
        if (targetId === "pageHistory") {
          renderDialHistory();
        }
      });
    });

    // Cascading filter listeners
    zoneSelect.addEventListener("change", () => {
      populateRangeOptions();
      populateDistrictOptions();
      renderContacts();
    });

    rangeSelect.addEventListener("change", () => {
      populateDistrictOptions();
      renderContacts();
    });

    districtSelect.addEventListener("change", renderContacts);
    quickSearch.addEventListener("input", renderContacts);

    resetFiltersBtn.addEventListener("click", () => {
      zoneSelect.value = "";
      populateRangeOptions();
      populateDistrictOptions();
      quickSearch.value = "";
      renderContacts();
    });

    refreshBtn.addEventListener("click", () => loadContacts(true));

    clearHistoryBtn.addEventListener("click", () => {
      if (getDialHistory().length === 0) return;
      localStorage.removeItem(STORAGE_KEYS.DIAL_HISTORY);
      renderDialHistory();
    });
  }

  /* --------------------------------------------------------------------------
   * Data Loading & Caching
   * ----------------------------------------------------------------------- */

  function isApiConfigured() {
    return Boolean(API_URL && API_URL.startsWith("http"));
  }

  async function loadContacts(isManualRefresh = false) {
    if (!isApiConfigured()) {
      setupBannerEl.classList.remove("hidden");
      allContacts = SAMPLE_PREVIEW_CONTACTS;
      syncStatusEl.textContent = "Preview mode (link Google Sheet in config.js)";
      populateAllDropdowns();
      renderContacts();
      return;
    }

    setupBannerEl.classList.add("hidden");

    // Load cached contacts immediately while fetching fresh rows
    const cached = readCache();
    if (cached.length > 0 && !isManualRefresh) {
      allContacts = cached;
      populateAllDropdowns();
      renderContacts();
    }

    refreshBtn.classList.add("spinning");
    syncStatusEl.textContent = "Syncing with Google Sheet...";

    try {
      const response = await fetch(API_URL + "?action=list", { method: "GET" });
      if (!response.ok) {
        throw new Error("HTTP " + response.status);
      }

      const result = await response.json();
      if (result.status !== "success" || !Array.isArray(result.data)) {
        throw new Error(result.message || "Invalid response format");
      }

      allContacts = result.data;
      localStorage.setItem(STORAGE_KEYS.CONTACTS_CACHE, JSON.stringify(allContacts));
      if (result.dbLastUpdated) {
        localStorage.setItem(STORAGE_KEYS.DB_LAST_UPDATED, result.dbLastUpdated);
      }
      renderDbLastUpdated(result.dbLastUpdated);
      syncStatusEl.textContent = "Synced • " + new Date().toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });

      populateAllDropdowns();
      renderContacts();
    } catch (err) {
      if (allContacts.length > 0) {
        syncStatusEl.textContent = "Offline cache (" + allContacts.length + " contacts)";
      } else {
        syncStatusEl.textContent = "Failed to load directory";
        contactListEl.innerHTML = `<div class="empty-state">Unable to fetch contacts. Check your internet connection or <code>API_URL</code>.</div>`;
      }
    } finally {
      refreshBtn.classList.remove("spinning");
    }
  }

  function renderDbLastUpdated(serverDate) {
    const cached = localStorage.getItem(STORAGE_KEYS.DB_LAST_UPDATED) || "";
    const fallback = (CONFIG.DB_LAST_UPDATED || "").trim();
    const dateText = (serverDate || cached || fallback).trim();

    if (dateText) {
      dbUpdatedDateEl.textContent = dateText;
      dbUpdatedBadgeEl.classList.remove("hidden");
    } else {
      dbUpdatedBadgeEl.classList.add("hidden");
    }
  }

  function readCache() {
    try {
      const raw = localStorage.getItem(STORAGE_KEYS.CONTACTS_CACHE);
      const parsed = raw ? JSON.parse(raw) : [];
      return Array.isArray(parsed) ? parsed : [];
    } catch {
      return [];
    }
  }

  /* --------------------------------------------------------------------------
   * Cascading Dropdown Population (Zone -> Range -> District)
   * ----------------------------------------------------------------------- */

  function uniqueSorted(values) {
    return Array.from(new Set(values.map((v) => String(v || "").trim()).filter(Boolean)))
      .sort((a, b) => a.localeCompare(b));
  }

  function setSelectOptions(selectEl, defaultLabel, items, previousValue) {
    selectEl.innerHTML = `<option value="">${escapeHtml(defaultLabel)}</option>`;
    items.forEach((item) => {
      const opt = document.createElement("option");
      opt.value = item;
      opt.textContent = item;
      selectEl.appendChild(opt);
    });
    selectEl.value = items.includes(previousValue) ? previousValue : "";
  }

  function populateAllDropdowns() {
    const prevZone = zoneSelect.value;
    const zones = uniqueSorted(allContacts.map((c) => c.Zone));
    setSelectOptions(zoneSelect, "All Zones", zones, prevZone);
    populateRangeOptions();
    populateDistrictOptions();
  }

  function populateRangeOptions() {
    const selectedZone = zoneSelect.value;
    const prevRange = rangeSelect.value;

    const matching = selectedZone
      ? allContacts.filter((c) => c.Zone === selectedZone)
      : allContacts;

    const ranges = uniqueSorted(matching.map((c) => c.Range));
    setSelectOptions(rangeSelect, "All Ranges", ranges, prevRange);
  }

  function populateDistrictOptions() {
    const selectedZone = zoneSelect.value;
    const selectedRange = rangeSelect.value;
    const prevDistrict = districtSelect.value;

    const matching = allContacts.filter((c) => {
      if (selectedZone && c.Zone !== selectedZone) return false;
      if (selectedRange && c.Range !== selectedRange) return false;
      return true;
    });

    const districts = uniqueSorted(matching.map((c) => c.District));
    setSelectOptions(districtSelect, "All Districts", districts, prevDistrict);
  }

  /* --------------------------------------------------------------------------
   * Contact Rendering & Tap-to-Dial Logging
   * ----------------------------------------------------------------------- */

  function getFilteredContacts() {
    const z = zoneSelect.value;
    const r = rangeSelect.value;
    const d = districtSelect.value;
    const q = quickSearch.value.trim().toLowerCase();

    return allContacts.filter((c) => {
      if (z && c.Zone !== z) return false;
      if (r && c.Range !== r) return false;
      if (d && c.District !== d) return false;
      if (q) {
        const hay = `${c.Name} ${c.Mobile} ${c.District} ${c.Range} ${c.Zone}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }

  function renderContacts() {
    const filtered = getFilteredContacts();
    contactCountEl.textContent = `${filtered.length} contact${filtered.length === 1 ? "" : "s"}`;

    if (filtered.length === 0) {
      contactListEl.innerHTML = `<div class="empty-state">No contacts match the selected filters.</div>`;
      return;
    }

    const fragment = document.createDocumentFragment();

    filtered.forEach((contact) => {
      const card = document.createElement("article");
      card.className = "contact-card";

      const locationParts = [contact.Zone, contact.Range, contact.District].filter(Boolean);
      const telHref = formatTelUri(contact.Mobile);

      card.innerHTML = `
        <div class="contact-info">
          <div class="contact-name">${escapeHtml(contact.Name)}</div>
          <div class="contact-mobile">${escapeHtml(contact.Mobile)}</div>
          <div class="contact-meta">${escapeHtml(locationParts.join(" • "))}</div>
        </div>
        <a class="dial-btn" href="${escapeHtml(telHref)}" aria-label="Dial ${escapeHtml(contact.Name)}">
          <svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">
            <path d="M22 16.92v3a2 2 0 0 1-2.18 2 19.79 19.79 0 0 1-8.63-3.07 19.5 19.5 0 0 1-6-6 19.79 19.79 0 0 1-3.07-8.67A2 2 0 0 1 4.11 2h3a2 2 0 0 1 2 1.72 12.84 12.84 0 0 0 .7 2.81 2 2 0 0 1-.45 2.11L8.09 9.91a16 16 0 0 0 6 6l1.27-1.27a2 2 0 0 1 2.11-.45 12.84 12.84 0 0 0 2.81.7A2 2 0 0 1 22 16.92z"></path>
          </svg>
          <span>Dial</span>
        </a>
      `;

      const dialAnchor = card.querySelector(".dial-btn");
      dialAnchor.addEventListener("click", () => {
        logDialCall(contact.Name, contact.Mobile);
      });

      fragment.appendChild(card);
    });

    contactListEl.innerHTML = "";
    contactListEl.appendChild(fragment);
  }

  /* --------------------------------------------------------------------------
   * Dial History (localStorage)
   * ----------------------------------------------------------------------- */

  function getDialHistory() {
    try {
      const raw = localStorage.getItem(STORAGE_KEYS.DIAL_HISTORY);
      const parsed = raw ? JSON.parse(raw) : [];
      return Array.isArray(parsed) ? parsed : [];
    } catch {
      return [];
    }
  }

  function logDialCall(name, mobile) {
    const history = getDialHistory();
    history.unshift({
      name: String(name || "").trim(),
      mobile: String(mobile || "").trim(),
      time: new Date().toISOString()
    });

    // Keep last 100 entries to stay lightweight
    const trimmed = history.slice(0, 100);
    localStorage.setItem(STORAGE_KEYS.DIAL_HISTORY, JSON.stringify(trimmed));
  }

  function renderDialHistory() {
    const history = getDialHistory();
    historyCountEl.textContent = `${history.length} recent call${history.length === 1 ? "" : "s"}`;
    clearHistoryBtn.disabled = history.length === 0;

    if (history.length === 0) {
      historyListEl.innerHTML = `<div class="empty-state">No calls dialed yet. Tap <strong>Dial</strong> on any contact to log it here.</div>`;
      return;
    }

    const fragment = document.createDocumentFragment();

    history.forEach((entry) => {
      const card = document.createElement("article");
      card.className = "contact-card";

      const telHref = formatTelUri(entry.mobile);
      const formattedTime = formatTimestamp(entry.time);

      card.innerHTML = `
        <div class="contact-info">
          <div class="contact-name">${escapeHtml(entry.name)}</div>
          <div class="contact-mobile">${escapeHtml(entry.mobile)}</div>
          <div class="contact-meta">${escapeHtml(formattedTime)}</div>
        </div>
        <a class="dial-btn" href="${escapeHtml(telHref)}" aria-label="Redial ${escapeHtml(entry.name)}">
          <svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">
            <path d="M22 16.92v3a2 2 0 0 1-2.18 2 19.79 19.79 0 0 1-8.63-3.07 19.5 19.5 0 0 1-6-6 19.79 19.79 0 0 1-3.07-8.67A2 2 0 0 1 4.11 2h3a2 2 0 0 1 2 1.72 12.84 12.84 0 0 0 .7 2.81 2 2 0 0 1-.45 2.11L8.09 9.91a16 16 0 0 0 6 6l1.27-1.27a2 2 0 0 1 2.11-.45 12.84 12.84 0 0 0 2.81.7A2 2 0 0 1 22 16.92z"></path>
          </svg>
          <span>Re-dial</span>
        </a>
      `;

      const redialAnchor = card.querySelector(".dial-btn");
      redialAnchor.addEventListener("click", () => {
        logDialCall(entry.name, entry.mobile);
        renderDialHistory();
      });

      fragment.appendChild(card);
    });

    historyListEl.innerHTML = "";
    historyListEl.appendChild(fragment);
  }

  /* --------------------------------------------------------------------------
   * Formatting & Safety Helpers
   * ----------------------------------------------------------------------- */

  function formatTelUri(rawMobile) {
    const cleaned = String(rawMobile || "").replace(/[^\d+]/g, "");
    if (!cleaned) return "tel:";
    if (cleaned.startsWith("+")) return "tel:" + cleaned;
    if (cleaned.length === 10) return "tel:" + COUNTRY_CODE + cleaned;
    if (cleaned.length === 12 && cleaned.startsWith("91")) return "tel:+" + cleaned;
    return "tel:" + cleaned;
  }

  function formatTimestamp(isoString) {
    const date = new Date(isoString);
    if (isNaN(date.getTime())) return "";
    return date.toLocaleString([], {
      month: "short",
      day: "numeric",
      hour: "2-digit",
      minute: "2-digit"
    });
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
