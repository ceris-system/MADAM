const STORAGE = {
  appRevision: "apps-dashboard-asset-revision"
};

const APP_UPDATE_ASSETS = [
  "./index.html",
  "./app.js?v=pwa-v20",
  "./styles.css?v=pwa-v5",
  "./login-background.svg",
  "./login.html",
  "./login.js",
  "./admin.html",
  "./admin.js",
  "./supabase-config.js",
  "./supabase-client.js",
  "./auth-guard.js",
  "./service-worker.js",
  "./manifest.webmanifest",
  "./privacy.html",
  "./icons/mama-sita-192.png",
  "./icons/mama-sita-512.png"
];

const EMPLOYEE_SUMMARY_HEADERS = ["NO", "EMPCODE", "FULL NAME", "AREA ASSIGNMENT/SECTION", "POSITION"];

const state = {
  installPrompt: null,
  checkingAppAssets: false,
  user: null,
  profile: null,
  sources: [],
  activeCategory: "",
  spreadsheetId: "",
  sheetName: "",
  headerRowNumber: 0,
  sheets: [],
  headers: [],
  rows: [],
  rawRows: [],
  rowNumbers: [],
  editingEmpCode: null,
  openingRow: false,
  savingRow: false,
  isRefreshing: false,
  appUpdatePending: false,
  tableProgress: 0,
  tableProgressTimer: null,
  tableProgressHideTimer: null
};

try {
  [
    "apps-google-sheets-api-key",
    "apps-google-spreadsheet-sources",
    "apps-google-active-spreadsheet-category",
    "apps-google-client-id",
    "apps-google-spreadsheet-id",
    "apps-google-spreadsheet-url",
    "apps-google-sheet-name"
  ].forEach((key) => localStorage.removeItem(key));
} catch (error) {
  console.warn("Could not clear obsolete public spreadsheet settings:", error);
}

const els = {
  installButton: document.querySelector("#installButton"),
  installDialog: document.querySelector("#installDialog"),
  installInstructions: document.querySelector("#installInstructions"),
  manningDashboardView: document.querySelector("#manningDashboardView"),
  comingSoonView: document.querySelector("#comingSoonView"),
  comingSoonTitle: document.querySelector("#comingSoonTitle"),
  sourceSelect: document.querySelector("#sourceSelect"),
  sheetSelect: document.querySelector("#sheetSelect"),
  refreshButton: document.querySelector("#refreshButton"),
  refreshButtonLabel: document.querySelector("#refreshButtonLabel"),
  tableLoading: document.querySelector("#tableLoading"),
  tableProgressPercent: document.querySelector("#tableProgressPercent"),
  tableProgressBar: document.querySelector("#tableProgressBar"),
  searchInput: document.querySelector("#searchInput"),
  tableAddButton: document.querySelector("#tableAddButton"),
  rowDialog: document.querySelector("#rowDialog"),
  rowForm: document.querySelector("#rowForm"),
  rowAddHeader: document.querySelector("#rowAddHeader"),
  rowEditHeader: document.querySelector("#rowEditHeader"),
  rowDialogTitle: document.querySelector("#rowDialogTitle"),
  rowEmployeeAvatar: document.querySelector("#rowEmployeeAvatar"),
  rowEmployeeName: document.querySelector("#rowEmployeeName"),
  rowEmployeeCode: document.querySelector("#rowEmployeeCode"),
  rowHelp: document.querySelector("#rowHelp"),
  rowFields: document.querySelector("#rowFields"),
  rowMessage: document.querySelector("#rowMessage"),
  saveRowButton: document.querySelector("#saveRowButton"),
  manageUsersLink: document.querySelector("#manageUsersLink"),
  logoutButton: document.querySelector("#logoutButton"),
  tableHead: document.querySelector("#tableHead"),
  tableBody: document.querySelector("#tableBody"),
  emptyState: document.querySelector("#emptyState"),
  readOnlyNotice: document.querySelector("#readOnlyNotice"),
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

renderSourceOptions();
els.connectionLabel.textContent = "Checking sign-in...";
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
for (const dialog of [els.rowDialog, els.installDialog]) {
  dialog.addEventListener("close", applyPendingAppUpdate);
}
els.sourceSelect.addEventListener("change", () => selectSource(els.sourceSelect.value));
els.sheetSelect.addEventListener("change", () => selectSheet(els.sheetSelect.value));
document.querySelectorAll("[data-dashboard]").forEach((item) => {
  item.addEventListener("click", () => selectDashboardView(item.dataset.dashboard));
});
selectDashboardView("manning");
els.refreshButton.addEventListener("click", refreshSpreadsheet);
els.searchInput.addEventListener("input", renderTable);
els.tableAddButton.addEventListener("click", () => openRowDialog());
els.rowForm.addEventListener("submit", saveRow);
document.querySelector("#cancelRowButton").addEventListener("click", () => els.rowDialog.close());
document.querySelector("#closeRowDialogButton").addEventListener("click", () => els.rowDialog.close());
document.querySelector("#closeRowEditDialogButton").addEventListener("click", () => els.rowDialog.close());
els.closeDetailsDrawerButton.addEventListener("click", () => els.detailsDrawer.close());
els.logoutButton.addEventListener("click", signOut);

window.MADAM_AUTH_READY.then(async (auth) => {
  if (!auth) return;
  state.user = auth.user;
  state.profile = auth.profile;
  els.connectionLabel.textContent = `Signed in: ${auth.profile.username}`;
  if (auth.profile.role === "master_admin") els.manageUsersLink.classList.remove("hidden");
  await loadAssignedDashboard();
}).catch((error) => {
  console.error("Dashboard initialization failed:", error);
  toast(error.message || "Could not load your dashboard.");
});

function getActiveSource() {
  return state.sources.find((source) => source.category === state.activeCategory);
}

function selectDashboardView(dashboard) {
  const dashboardTitles = {
    manning: "MANNING",
    attendance: "ATTENDANCE",
    others: "OTHERS"
  };
  const title = dashboardTitles[dashboard];
  if (!title) return;

  const isManning = dashboard === "manning";
  els.manningDashboardView.classList.toggle("hidden", !isManning);
  els.comingSoonView.classList.toggle("hidden", isManning);
  els.comingSoonTitle.textContent = title;
  document.querySelectorAll("[data-dashboard]").forEach((item) => {
    const isActive = item.dataset.dashboard === dashboard;
    item.classList.toggle("active", isActive);
    if (isActive) item.setAttribute("aria-current", "page");
    else item.removeAttribute("aria-current");
  });
}

function updateCrudControls() {
  const canEdit = isManningSheet();
  els.tableAddButton.classList.toggle("hidden", !canEdit);
  els.tableAddButton.disabled = !canEdit || !state.headers.length || state.openingRow;
  els.readOnlyNotice.classList.toggle("hidden", canEdit);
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
  updateRefreshButton();
}

async function loadAssignedDashboard() {
  const { data, error } = await window.madamSupabase
    .from("user_dashboards")
    .select("category, spreadsheet_id, sheet_name, allowed_sheets")
    .eq("user_id", state.user.id)
    .order("category");
  if (error) throw error;
  if (!data?.length) {
    els.connectionLabel.textContent = "No dashboard assigned";
    setSelectPlaceholder(els.sourceSelect, "No dashboard assigned");
    setSelectPlaceholder(els.sheetSelect, "No dashboard assigned");
    showEmptyState("No dashboard assigned", "Ask your master administrator to assign a dashboard to your account.");
    updateRefreshButton();
    return;
  }

  state.sources = data.map((source) => ({
    category: source.category,
    spreadsheetId: source.spreadsheet_id,
    sheetName: source.sheet_name,
    allowedSheets: Array.isArray(source.allowed_sheets) && source.allowed_sheets.length
      ? source.allowed_sheets
      : [source.sheet_name]
  }));
  state.activeCategory = state.sources[0].category;
  renderSourceOptions();
  selectSource(state.activeCategory);
}

function selectSource(category) {
  const source = state.sources.find((item) => item.category === category);
  if (!source) return;
  state.activeCategory = category;
  state.spreadsheetId = source.spreadsheetId;
  state.sheetName = source.sheetName || "";
  updateCrudControls();
  loadSpreadsheet(state.spreadsheetId);
}

async function refreshSpreadsheet() {
  if (state.isRefreshing) return;
  const source = getActiveSource();
  if (!source) return;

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

async function api(action, payload = {}) {
  if (!window.madamSupabase) throw new Error("The authenticated connection is unavailable.");
  const { data, error } = await window.madamSupabase.functions.invoke("user-sheets", {
    body: {
      action,
      category: state.activeCategory,
      spreadsheetId: state.spreadsheetId,
      ...payload
    }
  });
  if (error) {
    if (error.context instanceof Response) {
      const responseBody = await error.context.clone().json().catch(() => null);
      if (typeof responseBody?.error === "string") throw new Error(responseBody.error);
    }
    throw new Error(error.message || "The spreadsheet request failed.");
  }
  if (data?.error) throw new Error(data.error);
  return data;
}

async function loadSpreadsheet(id) {
  if (!id) return false;
  state.spreadsheetId = id;
  setSelectPlaceholder(els.sheetSelect, "Loading sheets...");
  clearTableData();
  try {
    const data = await api("metadata");
    const activeSource = getActiveSource();
    const allowedSheets = new Set(activeSource?.allowedSheets || []);
    state.sheets = (data.sheets || []).filter((sheet) =>
      allowedSheets.has(sheet.properties?.title)
    );
    els.connectionLabel.textContent = `Connected: ${state.profile.username}`;
    document.querySelector(".status-dot").classList.add("online");
    els.sheetSelect.innerHTML = "";
    if (!state.sheets.length) {
      setSelectPlaceholder(els.sheetSelect, "No configured tabs found");
      showEmptyState("No configured tabs found", "None of the tab names configured for this dashboard are available in the spreadsheet. Ask your administrator to update the assignment.");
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
    els.connectionLabel.textContent = "Dashboard unavailable";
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
  updateCrudControls();
  els.searchInput.disabled = false;
  return await loadSheetData();
}

async function loadSheetData() {
  if (!state.spreadsheetId || !state.sheetName) return false;
  try {
    const data = await api("values", { sheetName: state.sheetName });
    const values = data.values || [];
    state.rawRows = Array.isArray(data.rawValues) ? data.rawValues : values;
    state.headerRowNumber = detectHeaderRow(values);
    state.headers = state.headerRowNumber
      ? (values[state.headerRowNumber - 1] || []).map((header) => String(header ?? "").trim())
      : [];
    while (state.headers.length && !state.headers[state.headers.length - 1]) state.headers.pop();
    state.rows = [];
    state.rowNumbers = [];
    if (state.headerRowNumber) {
      values.slice(state.headerRowNumber).forEach((row, index) => {
        if (row.some((cell) => String(cell ?? "").trim())) {
          state.rows.push(row);
          state.rowNumbers.push(state.headerRowNumber + index + 1);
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
    els.connectionLabel.textContent = `Connected: ${state.profile.username}`;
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
  state.rawRows = [];
  state.rowNumbers = [];
  els.tableHead.innerHTML = "";
  els.tableBody.innerHTML = "";
  els.totalCount.textContent = "0";
  els.visibleCount.textContent = "0";
  els.lastUpdated.textContent = "—";
  els.searchInput.disabled = true;
  updateCrudControls();
  els.refreshButton.disabled = state.isRefreshing || !getActiveSource();
}

function updateRefreshButton() {
  els.refreshButton.disabled = state.isRefreshing || !getActiveSource();
  els.refreshButtonLabel.textContent = state.isRefreshing ? "Refreshing..." : "Refresh";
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
  const formIsOpen = [els.rowDialog, els.installDialog].some((dialog) => dialog.open);
  if (formIsOpen || state.isRefreshing || state.savingRow) {
    state.appUpdatePending = true;
    toast("An update is ready and will apply after you finish this task.");
    return;
  }
  window.location.reload();
}

function applyPendingAppUpdate() {
  if (!state.appUpdatePending || state.isRefreshing || state.savingRow) return;
  if ([els.rowDialog, els.installDialog].some((dialog) => dialog.open)) return;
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
      els.installInstructions.textContent = "In Chrome or Edge, open the browser menu and choose Install Mama Sita's Apps. If Install is not listed, refresh the page after the latest site update is published.";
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
    updateCrudControls();
    return;
  }

  els.emptyState.classList.add("hidden");
  els.searchInput.disabled = false;
  updateCrudControls();
  const canEdit = isManningSheet();
  const showDetails = isEmployeeSummarySheet();
  const showActions = canEdit || showDetails;
  const headRow = document.createElement("tr");
  visibleColumnIndices.forEach((columnIndex) => {
    const th = document.createElement("th");
    th.textContent = state.headers[columnIndex];
    headRow.appendChild(th);
  });
  if (showActions) {
    const actionHead = document.createElement("th");
    actionHead.textContent = "Actions";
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
    if (showActions) {
      const actions = document.createElement("td");
      actions.className = "actions";
      if (showDetails) {
        const detailsButton = document.createElement("button");
        detailsButton.className = "row-action";
        detailsButton.type = "button";
        detailsButton.title = "View details";
        detailsButton.setAttribute("aria-label", "View row details");
        detailsButton.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="4.5" y="4.5" width="15" height="15" rx="2"/><path d="M9 9h6M9 12h6M9 15h4"/></svg>`;
        detailsButton.addEventListener("click", () => openDetailsDrawer(realIndex));
        actions.appendChild(detailsButton);
      }
      if (canEdit) {
        const editButton = document.createElement("button");
        editButton.className = "row-action";
        editButton.type = "button";
        editButton.title = "Edit row";
        editButton.setAttribute("aria-label", "Edit row");
        editButton.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L8 18l-4 1 1-4Z"/></svg>`;
        editButton.addEventListener("click", () => openRowDialog(realIndex));
        actions.appendChild(editButton);

        const deleteButton = document.createElement("button");
        deleteButton.className = "row-action delete";
        deleteButton.type = "button";
        deleteButton.title = "Delete row";
        deleteButton.setAttribute("aria-label", "Delete row");
        deleteButton.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 7h16"/><path d="M10 11v6M14 11v6"/><path d="m6 7 1 14h10l1-14M9 7V4h6v3"/></svg>`;
        deleteButton.addEventListener("click", () => deleteRow(realIndex));
        actions.appendChild(deleteButton);
      }
      tr.appendChild(actions);
    }
    els.tableBody.appendChild(tr);
  });
}

async function openRowDialog(rowIndex = null) {
  if (!isManningSheet()) {
    toast("Editing is only available on the MANNING tab.");
    return;
  }
  if (!state.headers.length || state.openingRow || state.savingRow) {
    if (!state.headers.length) toast("Load a sheet with a header row before adding data.");
    return;
  }
  const isEditing = Number.isInteger(rowIndex);
  const row = isEditing ? state.rows[rowIndex] : [];
  if (isEditing && !row) return;

  const empCodeColumns = state.headers
    .map((header, index) => normalizeHeader(header) === "empcode" ? index : -1)
    .filter((index) => index >= 0);
  if (empCodeColumns.length !== 1) {
    toast("The MANNING tab must contain exactly one EMPCODE column.");
    return;
  }
  const empCodeIndex = empCodeColumns[0];
  const empCode = isEditing ? String(row[empCodeIndex] ?? "").trim() : "";
  if (isEditing && !empCode) {
    toast("This row has no EMPCODE. Refresh the table and try again.");
    return;
  }

  state.editingEmpCode = isEditing ? empCode : null;
  state.openingRow = true;
  updateCrudControls();
  els.rowAddHeader.classList.toggle("hidden", isEditing);
  els.rowEditHeader.classList.toggle("hidden", !isEditing);
  els.rowDialogTitle.textContent = isEditing ? "Edit employee" : "Add employee";
  if (isEditing) {
    const fullNameIndex = state.headers.findIndex((header) => normalizeHeader(header) === "fullname");
    const fullName = fullNameIndex >= 0 ? String(row[fullNameIndex] ?? "").trim() : "";
    els.rowEmployeeName.textContent = fullName || "Employee details";
    els.rowEmployeeAvatar.textContent = fullName
      .split(/\s+/)
      .filter(Boolean)
      .slice(0, 2)
      .map((part) => part.charAt(0).toUpperCase())
      .join("") || "?";
    els.rowEmployeeCode.textContent = `Employee code: ${empCode}`;
  }
  els.rowHelp.textContent = isEditing
    ? ""
    : "";
  els.saveRowButton.textContent = isEditing ? "Save changes" : "Add employee";
  els.saveRowButton.disabled = true;
  els.rowMessage.textContent = isEditing ? "" : "Loading dropdown values...";
  els.rowMessage.classList.remove("error");
  els.rowFields.replaceChildren();
  els.rowDialog.showModal();

  try {
    const options = isEditing
      ? { areaAssignments: [], positions: [] }
      : await api("options");
    const physicalRowNumber = isEditing ? state.rowNumbers[rowIndex] : null;
    const rawRow = Number.isInteger(physicalRowNumber)
      ? state.rawRows[physicalRowNumber - 1] || []
      : [];
    renderEmployeeFields(row, rawRow, options, isEditing);
    els.rowMessage.textContent = "";
    els.saveRowButton.disabled = false;
    els.rowFields.querySelector("[data-field]")?.focus();
  } catch (error) {
    els.rowMessage.textContent = error.message || "Could not load dropdown values.";
    els.rowMessage.classList.add("error");
  } finally {
    state.openingRow = false;
    updateCrudControls();
  }
}

function renderEmployeeFields(row, rawRow, options, isEditing) {
  const statusOptions = ["ACTIVE", "INACTIVE", "AWOL"];
  const postingOptions = ["POSTING", "NON-POSTING"];
  const addFields = new Set([
    "empcode",
    "status",
    "posting",
    "areaassignmentsection",
    "position",
  ]);
  const editFields = new Set(["status", "lastday", "coorremarks"]);
  state.headers.forEach((header, index) => {
    const field = editableFieldName(header);
    if (isEditing ? !editFields.has(field) : !addFields.has(field)) return;
    const currentValue = String(row[index] ?? "");
    const label = document.createElement("label");
    label.textContent = header || `Column ${index + 1}`;
    let control;

    if (field === "empcode") {
      control = document.createElement("input");
      control.type = "text";
      control.maxLength = 100;
      control.required = true;
      control.value = currentValue;
      if (!isEditing) {
        control.addEventListener("input", () => {
          control.removeAttribute("aria-invalid");
          control.dataset.duplicateNotified = "";
        });
        control.addEventListener("blur", () => {
          const value = control.value.trim();
          if (!duplicateEmployeeCodeExists(value)) return;
          control.setAttribute("aria-invalid", "true");
          if (control.dataset.duplicateNotified !== value) {
            control.dataset.duplicateNotified = value;
            window.alert(`EMPCODE "${value}" already exists. Data will not be saved.`);
            clearDuplicateEmployeeCode(control);
          }
        });
      }
    } else if (field === "status") {
      control = createSelectControl(statusOptions, currentValue, "Select status", true);
    } else if (field === "posting") {
      control = createSelectControl(postingOptions, currentValue, "Select posting", true);
    } else if (field === "lastday") {
      control = document.createElement("input");
      control.type = "date";
      control.value = dateInputValue(rawRow[index], currentValue);
    } else if (field === "coorremarks") {
      control = document.createElement("textarea");
      control.rows = 3;
      control.maxLength = 5000;
      control.value = currentValue;
    } else if (field === "areaassignmentsection") {
      control = createSelectControl(
        options.areaAssignments || [],
        currentValue,
        "Select area assignment"
      );
    } else if (field === "position") {
      control = createSelectControl(
        options.positions || [],
        currentValue,
        "Select position"
      );
    } else {
      control = document.createElement("input");
      control.type = "text";
      control.value = currentValue;
      control.readOnly = true;
    }

    control.autocomplete = "off";
    control.name = `column-${index}`;
    if (["empcode", "status", "posting", "lastday", "coorremarks", "areaassignmentsection", "position"].includes(field)) {
      control.dataset.field = field;
      control.dataset.originalValue = control.value;
    }
    label.appendChild(control);
    els.rowFields.appendChild(label);
  });
}

function duplicateEmployeeCodeExists(value) {
  const empCode = String(value ?? "").trim().toUpperCase();
  if (!empCode) return false;
  const empCodeIndex = state.headers.findIndex((header) => normalizeHeader(header) === "empcode");
  return empCodeIndex >= 0 && state.rows.some((row) =>
    String(row[empCodeIndex] ?? "").trim().toUpperCase() === empCode
  );
}

function clearDuplicateEmployeeCode(control) {
  control.value = "";
  control.removeAttribute("aria-invalid");
  control.dataset.duplicateNotified = "";
  control.focus();
}

function createSelectControl(values, currentValue, placeholder, normalizeChoice = false) {
  const select = document.createElement("select");
  const placeholderOption = document.createElement("option");
  placeholderOption.value = "";
  placeholderOption.textContent = placeholder;
  select.appendChild(placeholderOption);
  const normalizedCurrentValue = normalizeChoice ? currentValue.trim().toUpperCase() : currentValue;
  const options = values.map((value) => normalizeChoice ? value.toUpperCase() : value);
  if (normalizedCurrentValue && !options.includes(normalizedCurrentValue)) {
    options.push(normalizedCurrentValue);
  }
  [...new Set(options)].forEach((value) => {
    const option = document.createElement("option");
    option.value = value;
    option.textContent = value;
    select.appendChild(option);
  });
  select.value = normalizedCurrentValue;
  return select;
}

function dateInputValue(rawValue, formattedValue) {
  if (typeof rawValue === "number" && Number.isFinite(rawValue)) {
    const timestamp = Date.UTC(1899, 11, 30) + Math.floor(rawValue) * 86_400_000;
    return new Date(timestamp).toISOString().slice(0, 10);
  }
  const value = String(rawValue ?? formattedValue ?? "").trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(value)) return value;
  const parsed = new Date(value);
  if (Number.isNaN(parsed.getTime())) return "";
  const pad = (part) => String(part).padStart(2, "0");
  return `${parsed.getFullYear()}-${pad(parsed.getMonth() + 1)}-${pad(parsed.getDate())}`;
}

async function saveRow(event) {
  event.preventDefault();
  if (!isManningSheet()) {
    toast("Editing is only available on the MANNING tab.");
    return;
  }
  if (state.savingRow) return;

  const controls = Array.from(els.rowFields.querySelectorAll("[data-field]"));
  const isEditing = state.editingEmpCode !== null;
  const empCodeControl = controls.find((control) => control.dataset.field === "empcode");
  if (!isEditing && !empCodeControl?.value.trim()) {
    els.rowMessage.textContent = "Enter an EMPCODE before saving.";
    els.rowMessage.classList.add("error");
    return;
  }
  if (!isEditing && duplicateEmployeeCodeExists(empCodeControl.value)) {
    window.alert(`EMPCODE "${empCodeControl.value.trim()}" already exists. Data will not be saved.`);
    clearDuplicateEmployeeCode(empCodeControl);
    return;
  }
  const changes = controls
    .filter((control) => !isEditing || control.value !== control.dataset.originalValue)
    .map((control) => ({
      field: control.dataset.field,
      value: control.value,
    }));
  if (isEditing && !changes.length) {
    els.rowDialog.close();
    toast("No changes to save.");
    return;
  }

  state.savingRow = true;
  els.saveRowButton.disabled = true;
  els.saveRowButton.textContent = "Saving...";
  els.rowMessage.textContent = "";
  els.rowMessage.classList.remove("error");
  try {
    await api(isEditing ? "update" : "append", {
      sheetName: state.sheetName,
      empCode: state.editingEmpCode,
      changes
    });
    const refreshed = await loadSheetData();
    els.rowDialog.close();
    toast(refreshed
      ? (isEditing ? "Row updated" : "Row added")
      : "Row saved, but the table could not be refreshed.");
  } catch (error) {
    if (!isEditing && error.message === "That EMPCODE is already in use.") {
      window.alert(`EMPCODE "${empCodeControl.value.trim()}" already exists. Data will not be saved.`);
      clearDuplicateEmployeeCode(empCodeControl);
      return;
    }
    els.rowMessage.textContent = error.message || "Could not save this row.";
    els.rowMessage.classList.add("error");
  } finally {
    state.savingRow = false;
    els.saveRowButton.disabled = false;
    els.saveRowButton.textContent = state.editingEmpCode !== null ? "Save changes" : "Add employee";
    applyPendingAppUpdate();
  }
}

async function deleteRow(rowIndex) {
  if (!isManningSheet()) {
    toast("Deleting is only available on the MANNING tab.");
    return;
  }
  const empCodeIndex = state.headers.findIndex((header) => normalizeHeader(header) === "empcode");
  const empCode = String(state.rows[rowIndex]?.[empCodeIndex] ?? "").trim();
  if (empCodeIndex < 0 || !empCode) {
    toast("This employee has no EMPCODE. Refresh the table and try again.");
    return;
  }
  if (!window.confirm(`Permanently delete the employee with EMPCODE ${empCode}?`)) return;
  try {
    await api("delete", { sheetName: state.sheetName, empCode });
    const refreshed = await loadSheetData();
    toast(refreshed ? "Row deleted" : "Row deleted, but the table could not be refreshed.");
  } catch (error) {
    toast(error.message || "Could not delete this row.");
  }
}

async function signOut() {
  const { error } = await window.madamSupabase.auth.signOut();
  if (error) {
    toast(error.message || "Could not sign out.");
    return;
  }
  window.location.replace("./login.html");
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

function editableFieldName(header) {
  const field = normalizeHeader(header);
  return field === "postingnonposting" ? "posting" : field;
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
