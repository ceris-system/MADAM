const STORAGE = {
  apiKey: "apps-google-sheets-api-key",
  sources: "apps-google-spreadsheet-sources",
  activeCategory: "apps-google-active-spreadsheet-category",
  appRevision: "apps-dashboard-asset-revision"
};

const APP_UPDATE_ASSETS = [
  "./index.html",
  "./app.js?v=pwa-v1",
  "./styles.css?v=pwa-v1",
  "./service-worker.js",
  "./manifest.webmanifest",
  "./privacy.html",
  "./icons/mama-sita-192.png",
  "./icons/mama-sita-512.png"
];

const DEFAULT_SOURCE = {
  category: "Manning",
  url: "https://docs.google.com/spreadsheets/d/1pbyUYMmbDTipbufbELPPSnM6El28xm1LY9g1614KwK0",
  spreadsheetId: "1pbyUYMmbDTipbufbELPPSnM6El28xm1LY9g1614KwK0",
  sheetName: "manning"
};

const EMPLOYEE_SUMMARY_HEADERS = ["NO", "EMPCODE", "FULL NAME", "AREA ASSIGNMENT/SECTION", "POSITION"];

const state = {
  installPrompt: null,
  checkingAppAssets: false,
  apiKey: localStorage.getItem(STORAGE.apiKey) || "",
  sources: [],
  activeCategory: "",
  spreadsheetId: DEFAULT_SOURCE.spreadsheetId,
  sheetName: DEFAULT_SOURCE.sheetName,
  headerRowNumber: 0,
  sheets: [],
  headers: [],
  rows: [],
  isRefreshing: false,
  appUpdatePending: false,
  tableProgress: 0,
  tableProgressTimer: null,
  tableProgressHideTimer: null
};

const els = {
  connectButton: document.querySelector("#connectButton"),
  installButton: document.querySelector("#installButton"),
  installDialog: document.querySelector("#installDialog"),
  installInstructions: document.querySelector("#installInstructions"),
  settingsButton: document.querySelector("#settingsButton"),
  settingsDialog: document.querySelector("#settingsDialog"),
  settingsForm: document.querySelector("#settingsForm"),
  apiKeyInput: document.querySelector("#apiKeyInput"),
  sourceSelect: document.querySelector("#sourceSelect"),
  deleteSourceButton: document.querySelector("#deleteSourceButton"),
  spreadsheetDialog: document.querySelector("#spreadsheetDialog"),
  spreadsheetForm: document.querySelector("#spreadsheetForm"),
  spreadsheetCategoryInput: document.querySelector("#spreadsheetCategoryInput"),
  spreadsheetUrlInput: document.querySelector("#spreadsheetUrlInput"),
  saveSpreadsheetButton: document.querySelector("#saveSpreadsheetButton"),
  sheetSelect: document.querySelector("#sheetSelect"),
  refreshButton: document.querySelector("#refreshButton"),
  refreshButtonLabel: document.querySelector("#refreshButtonLabel"),
  tableLoading: document.querySelector("#tableLoading"),
  tableProgressPercent: document.querySelector("#tableProgressPercent"),
  tableProgressBar: document.querySelector("#tableProgressBar"),
  searchInput: document.querySelector("#searchInput"),
  addAppButton: document.querySelector("#addAppButton"),
  tableHead: document.querySelector("#tableHead"),
  tableBody: document.querySelector("#tableBody"),
  emptyState: document.querySelector("#emptyState"),
  totalCount: document.querySelector("#totalCount"),
  visibleCount: document.querySelector("#visibleCount"),
  lastUpdated: document.querySelector("#lastUpdated"),
  connectionLabel: document.querySelector("#connectionLabel"),
  detailsDrawer: document.querySelector("#detailsDrawer"),
  detailsAvatar: document.querySelector("#detailsAvatar"),
  detailsTitle: document.querySelector("#detailsTitle"),
  detailsSubtitle: document.querySelector("#detailsSubtitle"),
  detailsFields: document.querySelector("#detailsFields"),
  closeDetailsDrawerButton: document.querySelector("#closeDetailsDrawerButton"),
  toast: document.querySelector("#toast")
};

localStorage.removeItem("apps-google-client-id");
els.apiKeyInput.value = state.apiKey;
state.sources = readSavedSources();
const savedCategory = localStorage.getItem(STORAGE.activeCategory);
state.activeCategory = state.sources.some((source) => source.category === savedCategory)
  ? savedCategory
  : state.sources.find((source) => source.category === DEFAULT_SOURCE.category)?.category || state.sources[0]?.category || "";
const initialSource = getActiveSource();
if (initialSource) {
  state.spreadsheetId = spreadsheetIdFromUrl(initialSource.url);
  state.sheetName = initialSource.sheetName || "";
}
renderSourceOptions();
localStorage.removeItem("apps-google-spreadsheet-id");
localStorage.removeItem("apps-google-spreadsheet-url");
localStorage.removeItem("apps-google-sheet-name");
els.connectionLabel.textContent = state.apiKey ? "API key ready" : "API key required";

els.settingsButton.addEventListener("click", () => els.settingsDialog.showModal());
els.settingsForm.addEventListener("submit", (event) => {
  if (event.submitter?.value === "cancel") return;
  event.preventDefault();
  const apiKey = els.apiKeyInput.value.trim();
  if (!apiKey) return;
  const keyChanged = apiKey !== state.apiKey;
  try {
    localStorage.setItem(STORAGE.apiKey, apiKey);
  } catch (error) {
    toast(`Could not save the API key: ${error.message}`);
    return;
  }
  if (keyChanged) {
    state.apiKey = apiKey;
    state.sheets = [];
    clearTableData();
    setSelectPlaceholder(els.sheetSelect, "Select a spreadsheet");
    showEmptyState("Choose a public spreadsheet", "Add a publicly viewable spreadsheet to load its data.");
    els.connectionLabel.textContent = "API key ready";
    updateRefreshButton();
  }
  els.settingsDialog.close();
  document.querySelector(".status-dot").classList.add("online");
  toast("API key saved");
  if (getActiveSource()) loadSpreadsheet(state.spreadsheetId);
});

els.connectButton.addEventListener("click", openSpreadsheetDialog);
els.addAppButton.textContent = "Add spreadsheet";
els.addAppButton.addEventListener("click", openSpreadsheetDialog);
els.installButton.addEventListener("click", handleInstallClick);
window.addEventListener("beforeinstallprompt", (event) => {
  event.preventDefault();
  state.installPrompt = event;
});
window.addEventListener("appinstalled", () => {
  state.installPrompt = null;
  updateInstallButton();
  toast("Mama Sita's Apps is installed");
});
updateInstallButton();
if (window.isSecureContext && "serviceWorker" in navigator) {
  let hasController = Boolean(navigator.serviceWorker.controller);
  navigator.serviceWorker.addEventListener("controllerchange", () => {
    if (hasController) reloadForAppUpdate();
    else hasController = true;
  });
  navigator.serviceWorker.register("./service-worker.js", { updateViaCache: "none" }).then((registration) => {
    const checkForUpdate = () => {
      if (!navigator.onLine) return;
      registration.update().catch((error) => {
        console.error("App update check failed:", error);
      });
    };
    checkForUpdate();
    window.addEventListener("online", checkForUpdate);
    window.addEventListener("focus", checkForUpdate);
    document.addEventListener("visibilitychange", () => {
      if (!document.hidden) checkForUpdate();
    });
    window.setInterval(checkForUpdate, 30 * 60 * 1000);
  }).catch((error) => {
    console.error("Service worker registration failed:", error);
    toast("Offline support could not be enabled");
  });
}
checkForAppAssetUpdates();
window.addEventListener("online", checkForAppAssetUpdates);
window.addEventListener("focus", checkForAppAssetUpdates);
document.addEventListener("visibilitychange", () => {
  if (!document.hidden) checkForAppAssetUpdates();
});
window.setInterval(checkForAppAssetUpdates, 30 * 60 * 1000);
for (const dialog of [els.spreadsheetDialog, els.settingsDialog]) {
  dialog.addEventListener("close", applyPendingAppUpdate);
}
els.sourceSelect.addEventListener("change", () => selectSource(els.sourceSelect.value));
els.deleteSourceButton.addEventListener("click", deleteSelectedSource);
els.spreadsheetForm.addEventListener("submit", (event) => {
  if (event.submitter?.value === "cancel") return;
  event.preventDefault();
  addSpreadsheetSource();
});
els.sheetSelect.addEventListener("change", () => selectSheet(els.sheetSelect.value));
els.refreshButton.addEventListener("click", refreshSpreadsheet);
els.searchInput.addEventListener("input", renderTable);
els.closeDetailsDrawerButton.addEventListener("click", () => els.detailsDrawer.close());
if (state.apiKey && initialSource) loadSpreadsheet(state.spreadsheetId);

function readSavedSources() {
  const saved = localStorage.getItem(STORAGE.sources);
  if (!saved) {
    const legacyUrl = localStorage.getItem("apps-google-spreadsheet-url");
    return [{ ...DEFAULT_SOURCE, url: legacyUrl || DEFAULT_SOURCE.url }];
  }
  try {
    const sources = JSON.parse(saved);
    if (!Array.isArray(sources)) throw new Error("Saved spreadsheet categories must be a list");
    const validSources = sources.map((source) => {
      if (!source || typeof source.category !== "string" || typeof source.url !== "string") {
        throw new Error("A saved spreadsheet category is missing its name or URL");
      }
      spreadsheetIdFromUrl(source.url);
      return {
        category: source.category.trim(),
        url: source.url.trim(),
        sheetName: typeof source.sheetName === "string" ? source.sheetName : ""
      };
    }).filter((source) => source.category);
    return validSources;
  } catch (error) {
    toast(`Could not read saved spreadsheet categories: ${error.message}`);
    return [{ ...DEFAULT_SOURCE }];
  }
}

function getActiveSource() {
  return state.sources.find((source) => source.category === state.activeCategory);
}

function renderSourceOptions() {
  els.sourceSelect.innerHTML = "";
  state.sources.forEach((source) => {
    const option = document.createElement("option");
    option.value = source.category;
    option.textContent = source.category;
    els.sourceSelect.appendChild(option);
  });
  els.sourceSelect.disabled = state.sources.length === 0;
  els.sourceSelect.value = state.activeCategory;
  els.deleteSourceButton.disabled = !getActiveSource();
  updateRefreshButton();
}

function openSpreadsheetDialog() {
  const source = getActiveSource();
  els.spreadsheetCategoryInput.value = source?.category || "";
  els.spreadsheetUrlInput.value = source?.url || "";
  els.saveSpreadsheetButton.textContent = "Save & load";
  els.spreadsheetDialog.showModal();
}

function persistSourceConfig(sources, activeCategory) {
  try {
    localStorage.setItem(STORAGE.sources, JSON.stringify(sources));
    localStorage.setItem(STORAGE.activeCategory, activeCategory);
    return true;
  } catch (error) {
    toast(`Could not save spreadsheet categories: ${error.message}`);
    return false;
  }
}

function addSpreadsheetSource() {
  const category = els.spreadsheetCategoryInput.value.trim();
  const url = els.spreadsheetUrlInput.value.trim();
  if (!category) {
    toast("Enter a category name");
    return;
  }

  let id;
  try {
    id = spreadsheetIdFromUrl(url);
  } catch (error) {
    toast(error.message);
    return;
  }

  const existingIndex = state.sources.findIndex((source) => source.category.toLowerCase() === category.toLowerCase());
  const existing = existingIndex >= 0 ? state.sources[existingIndex] : null;
  const source = {
    category,
    url,
    sheetName: existing && spreadsheetIdFromUrl(existing.url) === id ? existing.sheetName : ""
  };
  const nextSources = [...state.sources];
  if (existingIndex >= 0) nextSources[existingIndex] = source;
  else nextSources.push(source);
  if (!persistSourceConfig(nextSources, category)) return;

  state.sources = nextSources;
  state.activeCategory = category;
  state.spreadsheetId = id;
  state.sheetName = source.sheetName;
  renderSourceOptions();
  els.spreadsheetDialog.close();
  loadSpreadsheet(id);
}

function selectSource(category) {
  const source = state.sources.find((item) => item.category === category);
  if (!source) return;
  state.activeCategory = category;
  state.spreadsheetId = spreadsheetIdFromUrl(source.url);
  state.sheetName = source.sheetName || "";
  persistSourceConfig(state.sources, category);
  loadSpreadsheet(state.spreadsheetId);
}

async function refreshSpreadsheet() {
  if (state.isRefreshing) return;
  const source = getActiveSource();
  if (!source) return;
  try {
    state.spreadsheetId = spreadsheetIdFromUrl(source.url);
  } catch (error) {
    toast(error.message || "Enter a valid Google Sheets URL or spreadsheet ID");
    return;
  }
  if (!promptForApiKey()) return;

  state.isRefreshing = true;
  els.refreshButton.disabled = true;
  els.refreshButtonLabel.textContent = "Refreshing...";
  startTableProgress();
  let refreshed = false;
  try {
    refreshed = !state.sheetName || !state.sheets.some((sheet) => sheet.properties.title === state.sheetName)
      ? await loadSpreadsheet(state.spreadsheetId)
      : await loadSheetData();
  } finally {
    finishTableProgress(refreshed);
    state.isRefreshing = false;
    updateRefreshButton();
    applyPendingAppUpdate();
  }
}

function deleteSelectedSource() {
  const source = getActiveSource();
  if (!source) return;
  const confirmed = window.confirm(
    `Remove "${source.category}" from this dashboard? This removes its saved URL from this browser only; it will not delete the spreadsheet from Google Drive.`
  );
  if (!confirmed) return;

  const nextSources = state.sources.filter((item) => item.category !== source.category);
  const nextCategory = nextSources[0]?.category || "";
  if (!persistSourceConfig(nextSources, nextCategory)) return;

  state.sources = nextSources;
  state.activeCategory = nextCategory;
  state.spreadsheetId = "";
  state.sheetName = "";
  state.sheets = [];
  renderSourceOptions();
  clearTableData();

  if (!nextSources.length) {
    setSelectPlaceholder(els.sheetSelect, "No spreadsheet selected");
    showEmptyState("No spreadsheet selected", "Add a spreadsheet URL to choose a spreadsheet source.");
  } else {
    showEmptyState("Choose a public spreadsheet", `Load the "${nextCategory}" spreadsheet.`);
    selectSource(nextCategory);
  }
  toast(`Removed "${source.category}" from this dashboard`);
}

function promptForApiKey() {
  if (!state.apiKey) {
    if (!els.settingsDialog.open) els.settingsDialog.showModal();
    els.apiKeyInput.focus();
    return false;
  }
  return true;
}

async function api(path, options = {}) {
  if (!state.apiKey) throw new Error("Enter a Google Sheets API key in Settings");
  const url = new URL(path, "https://sheets.googleapis.com/v4/");
  url.searchParams.set("key", state.apiKey);
  const response = await fetch(url, {
    ...options,
    headers: options.headers || {}
  });
  if (!response.ok) {
    const body = await response.json().catch(() => ({}));
    throw new Error(body.error?.message || `Request failed (${response.status})`);
  }
  return response.status === 204 ? null : response.json();
}

function spreadsheetIdFromUrl(value) {
  const input = value.trim();
  const match = input.match(/^https?:\/\/docs\.google\.com\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/i);
  if (match) return match[1];
  if (/^[a-zA-Z0-9_-]+$/.test(input)) return input;
  throw new Error("Enter a valid Google Sheets URL or spreadsheet ID");
}

async function loadSpreadsheet(id) {
  if (!id) return false;
  if (!promptForApiKey()) return false;
  state.spreadsheetId = id;
  setSelectPlaceholder(els.sheetSelect, "Loading sheets...");
  clearTableData();
  try {
    const data = await api(`spreadsheets/${id}?fields=properties(title),sheets.properties(sheetId,title)`);
    state.sheets = data.sheets || [];
    els.connectionLabel.textContent = "Public read-only";
    document.querySelector(".status-dot").classList.add("online");
    els.sheetSelect.innerHTML = "";
    if (!state.sheets.length) {
      setSelectPlaceholder(els.sheetSelect, "No sheets found");
      showEmptyState("No sheets found", "This spreadsheet does not contain any sheets.");
      return false;
    }

    state.sheets.forEach((sheet) => {
      const option = document.createElement("option");
      option.value = sheet.properties.title;
      option.textContent = sheet.properties.title;
      els.sheetSelect.appendChild(option);
    });
    els.sheetSelect.disabled = false;
    const savedName = state.sheetName;
    const matchingName = state.sheets.find((sheet) => sheet.properties.title === savedName)
      || state.sheets.find((sheet) => sheet.properties.title.toLowerCase() === savedName.toLowerCase());
    els.sheetSelect.value = matchingName?.properties.title || state.sheets[0]?.properties.title || "";
    return await selectSheet(els.sheetSelect.value);
  } catch (error) {
    setSelectPlaceholder(els.sheetSelect, "Could not load sheets");
    els.connectionLabel.textContent = "Public Sheets unavailable";
    document.querySelector(".status-dot").classList.remove("online");
    const message = error.message || "Could not load sheets from this spreadsheet";
    showEmptyState("Could not load sheets", message);
    toast(message);
    return false;
  }
}

async function selectSheet(name) {
  if (!name) return false;
  state.sheetName = name;
  const source = getActiveSource();
  if (source) {
    source.sheetName = name;
    persistSourceConfig(state.sources, state.activeCategory);
  }
  els.searchInput.disabled = false;
  return await loadSheetData();
}

async function loadSheetData() {
  if (!state.spreadsheetId || !state.sheetName) return false;
  if (!promptForApiKey()) return false;
  try {
    const range = encodeURIComponent(`${quoteSheetName(state.sheetName)}!A1:Z1000`);
    const data = await api(`spreadsheets/${state.spreadsheetId}/values/${range}`);
    const values = data.values || [];
    state.headerRowNumber = detectHeaderRow(values);
    state.headers = state.headerRowNumber
      ? (values[state.headerRowNumber - 1] || []).map((header) => String(header ?? "").trim())
      : [];
    while (state.headers.length && !state.headers[state.headers.length - 1]) state.headers.pop();
    state.rows = [];
    if (state.headerRowNumber) {
      values.slice(state.headerRowNumber).forEach((row, index) => {
        if (row.some((cell) => String(cell ?? "").trim())) {
          state.rows.push(row);
        }
      });
    }
    if (isEmployeeSummarySheet()) {
      const missingHeaders = EMPLOYEE_SUMMARY_HEADERS.filter((header) => !state.headers.some((item) => normalizeHeader(item) === normalizeHeader(header)));
      if (missingHeaders.length) {
        const sheetLabel = isConsolidatedSheet() ? "Consolidated sheet" : "Manning sheet";
        toast(`${sheetLabel} is missing columns: ${missingHeaders.join(", ")}`);
      }
    }
    renderTable();
    els.connectionLabel.textContent = "Public read-only";
    document.querySelector(".status-dot").classList.add("online");
    els.lastUpdated.textContent = new Date().toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });
    return true;
  } catch (error) {
    toast(error.message || "Could not load spreadsheet data");
    return false;
  }
}

function startTableProgress() {
  clearInterval(state.tableProgressTimer);
  clearTimeout(state.tableProgressHideTimer);
  state.tableProgress = 0;
  updateTableProgress();
  els.tableLoading.classList.remove("hidden");
  state.tableProgressTimer = window.setInterval(() => {
    state.tableProgress = Math.min(90, state.tableProgress + 2);
    updateTableProgress();
  }, 180);
}

function finishTableProgress(success) {
  clearInterval(state.tableProgressTimer);
  state.tableProgressTimer = null;
  if (!success) {
    els.tableLoading.classList.add("hidden");
    state.tableProgress = 0;
    updateTableProgress();
    return;
  }

  state.tableProgress = 100;
  updateTableProgress();
  state.tableProgressHideTimer = window.setTimeout(() => {
    els.tableLoading.classList.add("hidden");
    state.tableProgress = 0;
    updateTableProgress();
    state.tableProgressHideTimer = null;
  }, 400);
}

function updateTableProgress() {
  const progress = state.tableProgress;
  els.tableProgressPercent.textContent = `${progress}%`;
  els.tableProgressBar.firstElementChild.style.width = `${progress}%`;
  els.tableProgressBar.setAttribute("aria-valuenow", String(progress));
}

function setSelectPlaceholder(select, text) {
  select.innerHTML = "";
  const option = document.createElement("option");
  option.value = "";
  option.textContent = text;
  option.selected = true;
  select.appendChild(option);
  select.disabled = true;
}

function showEmptyState(title, message) {
  els.emptyState.querySelector("h2").textContent = title;
  els.emptyState.querySelector("p").textContent = message;
  els.emptyState.classList.remove("hidden");
}

function clearTableData() {
  state.headerRowNumber = 0;
  state.headers = [];
  state.rows = [];
  els.tableHead.innerHTML = "";
  els.tableBody.innerHTML = "";
  els.totalCount.textContent = "0";
  els.visibleCount.textContent = "0";
  els.lastUpdated.textContent = "—";
  els.searchInput.disabled = true;
  els.refreshButton.disabled = state.isRefreshing || !getActiveSource();
}

function updateRefreshButton() {
  els.refreshButton.disabled = state.isRefreshing || !getActiveSource();
  els.refreshButtonLabel.textContent = state.isRefreshing ? "Refreshing..." : state.apiKey ? "Refresh" : "Set up key";
}

function isAppInstalled() {
  return window.matchMedia("(display-mode: standalone)").matches || navigator.standalone === true;
}

function updateInstallButton() {
  els.installButton.classList.toggle("hidden", isAppInstalled());
}

async function checkForAppAssetUpdates() {
  if (!navigator.onLine || state.checkingAppAssets) return;
  state.checkingAppAssets = true;
  try {
    const assetRevisions = await Promise.all(APP_UPDATE_ASSETS.map(async (asset) => {
      const url = new URL(asset, window.location.href);
      const response = await fetch(url, { method: "HEAD", cache: "no-store" });
      if (!response.ok) throw new Error(`Update check failed for ${url.pathname}: HTTP ${response.status}`);
      return [
        url.pathname + url.search,
        response.headers.get("etag") || "",
        response.headers.get("last-modified") || "",
        response.headers.get("content-length") || ""
      ].join(":");
    }));
    const revision = assetRevisions.join("|");
    const previousRevision = localStorage.getItem(STORAGE.appRevision);
    localStorage.setItem(STORAGE.appRevision, revision);
    if (previousRevision && previousRevision !== revision) reloadForAppUpdate();
  } catch (error) {
    console.error("App asset update check failed:", error);
  } finally {
    state.checkingAppAssets = false;
  }
}

function reloadForAppUpdate() {
  const formIsOpen = [els.spreadsheetDialog, els.settingsDialog].some((dialog) => dialog.open);
  if (formIsOpen || state.isRefreshing) {
    state.appUpdatePending = true;
    toast("An update is ready and will apply after you finish this task.");
    return;
  }
  window.location.reload();
}

function applyPendingAppUpdate() {
  if (!state.appUpdatePending || state.isRefreshing) return;
  if ([els.spreadsheetDialog, els.settingsDialog].some((dialog) => dialog.open)) return;
  state.appUpdatePending = false;
  window.location.reload();
}

async function handleInstallClick() {
  if (isAppInstalled()) {
    updateInstallButton();
    return;
  }
  if (!state.installPrompt) {
    const userAgent = navigator.userAgent;
    const isAppleMobile = /iPad|iPhone|iPod/.test(userAgent)
      || (navigator.platform === "MacIntel" && navigator.maxTouchPoints > 1);
    if (isAppleMobile) {
      els.installInstructions.textContent = "In Safari, tap Share, then choose Add to Home Screen.";
    } else if (/Android/i.test(userAgent)) {
      els.installInstructions.textContent = "Open your browser menu and choose Install app or Add to Home Screen.";
    } else if (/Safari/i.test(userAgent) && !/Chrome|Chromium|Edg/i.test(userAgent)) {
      els.installInstructions.textContent = "In Safari, choose File, then Add to Dock.";
    } else if (/Firefox/i.test(userAgent)) {
      els.installInstructions.textContent = "Open this dashboard in Chrome or Edge to install it as an app.";
    } else {
      els.installInstructions.textContent = "Use the install icon in your browser's address bar, or choose Install app from its menu.";
    }
    els.installDialog.showModal();
    return;
  }

  const prompt = state.installPrompt;
  state.installPrompt = null;
  try {
    await prompt.prompt();
    const choice = await prompt.userChoice;
    if (choice.outcome === "accepted") toast("Installation started");
  } catch (error) {
    console.error("App installation failed:", error);
    toast("Could not start the app installation");
  }
}

function quoteSheetName(name) {
  return `'${name.replace(/'/g, "''")}'`;
}

function detectHeaderRow(values) {
  let bestRowNumber = 0;
  let bestScore = 1;
  const rowsToScan = Math.min(values.length, 50);

  for (let index = 0; index < rowsToScan; index++) {
    const labels = (values[index] || [])
      .map((cell) => String(cell ?? "").trim())
      .filter((cell) => cell && cell.length <= 80 && !/^(?:[-+]?\d[\d,]*(?:\.\d+)?|https?:\/\/|[^\s@]+@[^\s@]+\.[^\s@]+|\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4})$/i.test(cell));
    // The widest row of distinct short text is the best header candidate; ties keep the earliest row.
    const score = new Set(labels.map((label) => label.toLowerCase())).size;
    if (score > bestScore) {
      bestScore = score;
      bestRowNumber = index + 1;
    }
  }

  return bestRowNumber;
}

function filteredRows() {
  const term = els.searchInput.value.trim().toLowerCase();
  if (!term) return state.rows;
  return state.rows.filter((row) => row.some((cell) => String(cell ?? "").toLowerCase().includes(term)));
}

function renderTable() {
  const rows = filteredRows();
  const visibleColumnIndices = getVisibleColumnIndices();
  els.totalCount.textContent = state.rows.length;
  els.visibleCount.textContent = rows.length;

  els.tableHead.innerHTML = "";
  els.tableBody.innerHTML = "";

  if (!state.headers.length) {
    els.emptyState.classList.remove("hidden");
    els.emptyState.querySelector("h2").textContent = "No header row found";
    els.emptyState.querySelector("p").textContent = "Could not find at least two distinct column labels in the first 50 rows.";
    els.searchInput.disabled = true;
    return;
  }

  els.emptyState.classList.add("hidden");
  const headRow = document.createElement("tr");
  visibleColumnIndices.forEach((columnIndex) => {
    const th = document.createElement("th");
    th.textContent = state.headers[columnIndex];
    headRow.appendChild(th);
  });
  if (isEmployeeSummarySheet()) {
    const actionHead = document.createElement("th");
    actionHead.textContent = "Details";
    actionHead.className = "actions";
    headRow.appendChild(actionHead);
  }
  els.tableHead.appendChild(headRow);

  rows.forEach((row) => {
    const realIndex = state.rows.indexOf(row);
    const tr = document.createElement("tr");
    visibleColumnIndices.forEach((columnIndex) => {
      const td = document.createElement("td");
      td.textContent = row[columnIndex] ?? "";
      td.title = td.textContent;
      tr.appendChild(td);
    });
    if (isEmployeeSummarySheet()) {
      const actions = document.createElement("td");
      actions.className = "actions";
      const detailsButton = document.createElement("button");
      detailsButton.className = "row-action";
      detailsButton.type = "button";
      detailsButton.title = "View details";
      detailsButton.setAttribute("aria-label", "View row details");
      detailsButton.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="4.5" y="4.5" width="15" height="15" rx="2"/><path d="M9 9h6M9 12h6M9 15h4"/></svg>`;
      detailsButton.addEventListener("click", () => openDetailsDrawer(realIndex));
      actions.appendChild(detailsButton);
      tr.classList.add("has-details");
      tr.addEventListener("click", (event) => {
        if (!event.target.closest("button")) openDetailsDrawer(realIndex);
      });
      tr.appendChild(actions);
    }
    els.tableBody.appendChild(tr);
  });
}

function getVisibleColumnIndices() {
  if (!isEmployeeSummarySheet()) return state.headers.map((_, index) => index);
  return EMPLOYEE_SUMMARY_HEADERS
    .map((header) => state.headers.findIndex((item) => normalizeHeader(item) === normalizeHeader(header)))
    .filter((index) => index >= 0);
}

function isManningSheet() {
  const sheetName = normalizeHeader(state.sheetName);
  return sheetName === "manning" || sheetName === "manningsheet";
}

function isConsolidatedSheet() {
  const sheetName = normalizeHeader(state.sheetName);
  return sheetName === "consolidated" || sheetName === "consolidatedsheet";
}

function isEmployeeSummarySheet() {
  return isManningSheet() || isConsolidatedSheet();
}

function normalizeHeader(header) {
  return String(header).toLowerCase().replace(/[^a-z0-9]/g, "");
}

function openDetailsDrawer(rowIndex) {
  if (!isEmployeeSummarySheet()) return;
  const row = state.rows[rowIndex];
  if (!row) return;

  const fullNameIndex = state.headers.findIndex((header) => normalizeHeader(header) === "fullname");
  const employeeCodeIndex = state.headers.findIndex((header) => normalizeHeader(header) === "empcode");
  const fullName = fullNameIndex >= 0 && row[fullNameIndex] ? String(row[fullNameIndex]) : "";
  els.detailsTitle.textContent = fullName || "Employee details";
  const initials = fullName.trim().split(/\s+/).filter(Boolean).slice(0, 2).map((part) => part.charAt(0).toUpperCase()).join("");
  els.detailsAvatar.textContent = initials || "?";
  els.detailsSubtitle.textContent = employeeCodeIndex >= 0 && row[employeeCodeIndex]
    ? `Employee code: ${row[employeeCodeIndex]}`
    : "";
  els.detailsFields.innerHTML = "";

  const hiddenColumns = new Set(["empcode", "fullname", "lastday", "transferstatus"]);
  state.headers.forEach((header, index) => {
    const normalizedHeader = normalizeHeader(header);
    if (hiddenColumns.has(normalizedHeader) || /^no\d*$/.test(normalizedHeader) || String(header).trim() === "%") return;
    const item = document.createElement("div");
    item.className = "detail-item";
    const label = document.createElement("dt");
    label.textContent = formatDetailLabel(header || `Column ${index + 1}`);
    const value = document.createElement("dd");
    value.textContent = String(row[index] ?? "").trim() || "—";
    item.append(label, value);
    els.detailsFields.appendChild(item);
  });

  if (!els.detailsFields.children.length) {
    const emptyMessage = document.createElement("p");
    emptyMessage.className = "drawer-empty";
    emptyMessage.textContent = "There are no additional fields for this employee.";
    els.detailsFields.appendChild(emptyMessage);
  }
  els.detailsDrawer.showModal();
}

function formatDetailLabel(header) {
  return String(header).toLowerCase().replace(/(^|[\s/(-])([a-z])/g, (match, prefix, letter) => `${prefix}${letter.toUpperCase()}`);
}

function toast(message) {
  els.toast.textContent = message;
  els.toast.classList.add("visible");
  clearTimeout(toast.timer);
  toast.timer = setTimeout(() => els.toast.classList.remove("visible"), 3200);
}
