const createUserForm = document.querySelector("#createUserForm");
const createUserButton = document.querySelector("#createUserButton");
const createUserMessage = document.querySelector("#createUserMessage");
const credentialResult = document.querySelector("#credentialResult");
const createdUsername = document.querySelector("#createdUsername");
const createdTemporaryPassword = document.querySelector("#createdTemporaryPassword");
const copyCredentialMessage = document.querySelector("#copyCredentialMessage");
const usersTableBody = document.querySelector("#usersTableBody");
const usersMessage = document.querySelector("#usersMessage");
const resetCredentialResult = document.querySelector("#resetCredentialResult");
const resetCredentialUsername = document.querySelector("#resetCredentialUsername");
const resetCredentialPassword = document.querySelector("#resetCredentialPassword");
const copyResetCredentialMessage = document.querySelector("#copyResetCredentialMessage");
const assignDashboardForm = document.querySelector("#assignDashboardForm");
const assignDashboardButton = document.querySelector("#assignDashboardButton");
const assignAllSilButton = document.querySelector("#assignAllSilButton");
const assignDashboardMessage = document.querySelector("#assignDashboardMessage");
const assignmentCategoryInput = document.querySelector("#assignmentCategoryInput");
const assignmentSpreadsheetInput = document.querySelector("#assignmentSpreadsheetInput");
const assignmentSheetNamesInput = document.querySelector("#assignmentSheetNamesInput");
const assignmentUserSelect = document.querySelector("#assignmentUserSelect");
const adminAccountForm = document.querySelector("#adminAccountForm");
const adminAccountMessage = document.querySelector("#adminAccountMessage");
const updateAdminAccountButton = document.querySelector("#updateAdminAccountButton");

function dashboardCategoryLabel(category) {
  const label = String(category ?? "");
  const normalized = label.toUpperCase();
  if (normalized === "OTHERS") return "REPORTS";
  if (normalized === "DASHBOARD 1") return "M.O.M";
  if (normalized === "DASHBOARD 2") return "TARDINESS MONITORING";
  if (normalized === "DASHBOARD 3") return "ABSENT MONITORING";
  if (normalized === "DASHBOARD 4") return "IDR SUMMARY";
  if (normalized === "DASHBOARD 5") return "INCIDENT DEVIATION REPORT";
  if (normalized === "LEAVE MONITORING") return "LEAVE MONITORING";
  return label;
}

function setFormMessage(element, message, type = "error") {
  element.textContent = message;
  element.classList.toggle("error", type === "error" && Boolean(message));
  element.classList.toggle("success", type === "success" && Boolean(message));
}

function addCell(row, value) {
  const cell = document.createElement("td");
  cell.textContent = value || "—";
  row.appendChild(cell);
}

function readSheetNames(value) {
  return String(value || "")
    .split(/\r?\n/)
    .map((name) => name.trim())
    .filter(Boolean);
}

function updateBulkSilAssignmentButton() {
  assignAllSilButton.classList.toggle("hidden", assignmentCategoryInput.value !== "SIL");
}

async function invokeAdmin(action, payload = {}) {
  const { data, error } = await window.madamSupabase.functions.invoke("admin-users", {
    body: { action, ...payload }
  });
  if (error) {
    let message = error.message || "User management request failed.";
    if (error.context instanceof Response) {
      const responseBody = await error.context.clone().json().catch(() => null);
      if (typeof responseBody?.error === "string") {
        message = responseBody.error;
      }
    }
    throw new Error(message);
  }
  if (data?.error) throw new Error(data.error);
  return data;
}

assignmentCategoryInput.addEventListener("change", updateBulkSilAssignmentButton);
updateBulkSilAssignmentButton();

function renderAssignmentTargets(users) {
  assignmentUserSelect.replaceChildren(new Option("Select an account", ""));
  for (const user of users) {
    const roleLabel = user.role === "master_admin" ? "Master admin" : "User";
    assignmentUserSelect.add(new Option(`${user.username} (${roleLabel})`, user.id));
  }
  assignDashboardButton.disabled = users.length === 0;
}

async function loadUsers(successMessage = "") {
  usersMessage.textContent = "Loading accounts...";
  usersTableBody.replaceChildren();
  try {
    const result = await invokeAdmin("list");
    const serviceAccountInfo = document.querySelector("#serviceAccountInfo");
    serviceAccountInfo.textContent = result.googleServiceAccountEmail
      ? ``
      : "Set GOOGLE_SERVICE_ACCOUNT_EMAIL in Supabase secrets and share the spreadsheet with that account as an Editor.";
    const users = result.users || [];
    renderAssignmentTargets(users);
    for (const user of users) {
      const row = document.createElement("tr");
      addCell(row, user.username);
      addCell(row, user.role === "master_admin" ? "Master admin" : "User");
      const dashboardsCell = document.createElement("td");
      const dashboards = user.dashboards || [];
      if (!dashboards.length) {
        dashboardsCell.textContent = "No dashboards assigned";
      }
      for (const dashboard of dashboards) {
        const assignment = document.createElement("div");
        assignment.className = "dashboard-assignment";
        const label = document.createElement("span");
        const spreadsheetName = dashboard.spreadsheet_name ||
          dashboard.spreadsheet_id;
        label.textContent = `${dashboardCategoryLabel(dashboard.category)} / ${spreadsheetName} / ${(dashboard.allowed_sheets || [dashboard.sheet_name]).join(", ")}`;
        assignment.appendChild(label);
        const removeButton = document.createElement("button");
        removeButton.type = "button";
        removeButton.className = "secondary-button danger-button compact";
        removeButton.textContent = "Remove";
        removeButton.setAttribute(
          "aria-label",
          `Remove ${spreadsheetName} from ${dashboardCategoryLabel(dashboard.category)} for ${user.username}`,
        );
        removeButton.addEventListener("click", () =>
          removeDashboardAssignment(
            user.id,
            user.username,
            dashboard.category,
            spreadsheetName,
            dashboard.spreadsheet_id,
            dashboards.length === 1,
            removeButton,
          )
        );
        assignment.appendChild(removeButton);
        dashboardsCell.appendChild(assignment);
      }
      row.appendChild(dashboardsCell);
      addCell(row, user.must_change_password ? "Password change required" : "Active");
      const actionsCell = document.createElement("td");
      if (user.role === "master_admin") {
        actionsCell.textContent = "Protected";
      } else {
        const resetButton = document.createElement("button");
        resetButton.type = "button";
        resetButton.className = "secondary-button compact";
        resetButton.textContent = "Reset password";
        resetButton.setAttribute("aria-label", `Reset ${user.username}'s password`);
        resetButton.addEventListener("click", () =>
          issueTemporaryPassword(user.id, user.username, resetButton)
        );
        actionsCell.appendChild(resetButton);
        const deleteButton = document.createElement("button");
        deleteButton.type = "button";
        deleteButton.className = "secondary-button danger-button compact";
        deleteButton.textContent = "Delete";
        deleteButton.setAttribute("aria-label", `Delete ${user.username} account`);
        deleteButton.addEventListener("click", () =>
          deleteUserAccount(user.id, user.username, deleteButton)
        );
        actionsCell.appendChild(deleteButton);
      }
      row.appendChild(actionsCell);
      usersTableBody.appendChild(row);
    }
    if (successMessage) {
      setFormMessage(usersMessage, successMessage, "success");
    } else if (users.length) {
      setFormMessage(usersMessage, "", "success");
    } else {
      setFormMessage(usersMessage, "No users have been added yet.", "error");
    }
  } catch (error) {
    setFormMessage(usersMessage, error.message || "Could not load users.");
  }
}

async function issueTemporaryPassword(userId, username, button) {
  const confirmed = window.confirm(
    `Issue a new temporary password for ${username}? Their current password will stop working.`,
  );
  if (!confirmed) return;

  button.disabled = true;
  button.textContent = "Resetting...";
  try {
    const result = await invokeAdmin("reset-password", { userId });
    resetCredentialUsername.textContent = result.username;
    resetCredentialPassword.textContent = result.temporaryPassword;
    copyResetCredentialMessage.textContent = "";
    resetCredentialResult.classList.remove("hidden");
    await loadUsers(
      `${username}'s password was reset. Share the temporary password securely.`,
    );
  } catch (error) {
    setFormMessage(usersMessage, error.message || "Could not reset this password.");
  } finally {
    button.disabled = false;
    button.textContent = "Reset password";
  }
}

async function deleteUserAccount(userId, username, button) {
  const confirmed = window.confirm(
    `Permanently delete ${username}'s account and dashboard assignments? Their Google spreadsheets will not be deleted.`,
  );
  if (!confirmed) return;

  button.disabled = true;
  button.textContent = "Deleting...";
  try {
    await invokeAdmin("delete", { userId });
    await loadUsers(`${username} was deleted.`);
  } catch (error) {
    setFormMessage(usersMessage, error.message || "Could not delete this account.");
    button.disabled = false;
    button.textContent = "Delete";
  }
}

async function removeDashboardAssignment(
  userId,
  username,
  category,
  spreadsheetName,
  spreadsheetId,
  isLastDashboard,
  button,
) {
  const accessImpact = isLastDashboard
    ? " This will leave the account with no dashboard access."
    : "";
  const confirmed = window.confirm(
    `Remove "${spreadsheetName}" from ${dashboardCategoryLabel(category)} for ${username}? This will not delete the Google spreadsheet.${accessImpact}`,
  );
  if (!confirmed) return;

  button.disabled = true;
  button.textContent = "Removing...";
  try {
    await invokeAdmin("unassign", { userId, category, spreadsheetId });
    await loadUsers(`${dashboardCategoryLabel(category)} spreadsheet was removed from ${username}.`);
  } catch (error) {
    setFormMessage(usersMessage, error.message || "Could not remove this dashboard.");
    button.disabled = false;
    button.textContent = "Remove";
  }
}

async function initializeAdminPage() {
  if (window.MADAM_SUPABASE_ERROR || !window.madamSupabase) {
    setFormMessage(createUserMessage, window.MADAM_SUPABASE_ERROR || "Supabase is not configured.");
    createUserButton.disabled = true;
    updateAdminAccountButton.disabled = true;
    assignDashboardButton.disabled = true;
    document.querySelector("#adminSignOutButton").disabled = true;
    document.querySelector("#reloadUsersButton").disabled = true;
    return;
  }

  const { data: sessionData, error: sessionError } = await window.madamSupabase.auth.getSession();
  if (sessionError) throw sessionError;
  if (!sessionData.session) {
    window.location.replace("./login.html");
    return;
  }

  const { data: profile, error: profileError } = await window.madamSupabase
    .from("profiles")
    .select("username, role, must_change_password")
    .eq("id", sessionData.session.user.id)
    .single();
  if (profileError) throw profileError;
  if (profile.must_change_password) {
    window.location.replace("./login.html?change=1");
    return;
  }
  if (profile.role !== "master_admin") {
    window.location.replace("./index.html");
    return;
  }
  document.querySelector("#currentAdminUsername").textContent = profile.username;
  document.querySelector("#newAdminUsernameInput").value = profile.username;
  await loadUsers();
}

adminAccountForm.addEventListener("submit", async (event) => {
  event.preventDefault();
  setFormMessage(adminAccountMessage, "");
  const form = new FormData(adminAccountForm);
  const username = String(form.get("username") || "").trim();
  const password = String(form.get("password") || "");
  const confirmation = String(form.get("confirmPassword") || "");
  if (password !== confirmation) {
    setFormMessage(adminAccountMessage, "The new passwords do not match.");
    return;
  }

  updateAdminAccountButton.disabled = true;
  updateAdminAccountButton.textContent = "Updating...";
  try {
    await invokeAdmin("update-self", { username, password });
    document.querySelector("#newAdminPasswordInput").value = "";
    document.querySelector("#confirmAdminPasswordInput").value = "";
    const { error: signOutError } = await window.madamSupabase.auth.signOut();
    if (signOutError) {
      setFormMessage(
        adminAccountMessage,
        `Credentials changed, but sign-out failed: ${signOutError.message}. Sign out manually before signing in again.`,
        "error"
      );
      return;
    }
    window.location.replace("./login.html?accountUpdated=1");
  } catch (error) {
    setFormMessage(adminAccountMessage, error.message || "Could not update the admin login.");
  } finally {
    updateAdminAccountButton.disabled = false;
    updateAdminAccountButton.textContent = "Update admin login";
  }
});

createUserForm.addEventListener("submit", async (event) => {
  event.preventDefault();
  setFormMessage(createUserMessage, "");
  credentialResult.classList.add("hidden");
  copyCredentialMessage.textContent = "";
  createUserButton.disabled = true;
  createUserButton.textContent = "Creating...";
  const form = new FormData(createUserForm);
  const temporaryPassword = String(form.get("temporaryPassword") || "");
  try {
    const result = await invokeAdmin("create", {
      username: form.get("username"),
      temporaryPassword: form.get("temporaryPassword"),
      category: form.get("category"),
      spreadsheetUrl: form.get("spreadsheetUrl"),
      sheetNames: readSheetNames(form.get("sheetNames"))
    });
    setFormMessage(createUserMessage, `${result.user.username} was created. Share the temporary password securely; it must be changed at first sign-in.`, "success");
    createdUsername.textContent = result.user.username;
    createdTemporaryPassword.textContent = temporaryPassword;
    credentialResult.classList.remove("hidden");
    createUserForm.reset();
    await loadUsers();
  } catch (error) {
    setFormMessage(createUserMessage, error.message || "Could not create the user.");
  } finally {
    createUserButton.disabled = false;
    createUserButton.textContent = "Create user and dashboard";
  }
});

assignDashboardForm.addEventListener("submit", async (event) => {
  event.preventDefault();
  setFormMessage(assignDashboardMessage, "");
  assignDashboardButton.disabled = true;
  assignDashboardButton.textContent = "Assigning...";
  const form = new FormData(assignDashboardForm);
  try {
    const result = await invokeAdmin("assign", {
      userId: form.get("userId"),
      category: form.get("category"),
      spreadsheetUrl: form.get("spreadsheetUrl"),
      sheetNames: readSheetNames(form.get("sheetNames"))
    });
    const assignment = result.assignment;
    setFormMessage(
      assignDashboardMessage,
      `${dashboardCategoryLabel(assignment.dashboard.category)} was ${
        assignment.replaced ? "updated for" : "assigned to"
      } ${assignment.user.username}.`,
      "success"
    );
    assignDashboardForm.reset();
    updateBulkSilAssignmentButton();
    await loadUsers();
  } catch (error) {
    setFormMessage(assignDashboardMessage, error.message || "Could not assign this spreadsheet.");
  } finally {
    assignDashboardButton.disabled = false;
    assignDashboardButton.textContent = "Assign spreadsheet";
  }
});

assignAllSilButton.addEventListener("click", async () => {
  setFormMessage(assignDashboardMessage, "");
  if (
    !assignmentSpreadsheetInput.reportValidity() ||
    !assignmentSheetNamesInput.reportValidity()
  ) return;

  const sheetNames = readSheetNames(assignmentSheetNamesInput.value);
  if (sheetNames.length !== 1 || sheetNames[0] !== "MASTERLIST 2026*") {
    setFormMessage(
      assignDashboardMessage,
      'Bulk SIL assignment requires the single tab "MASTERLIST 2026*".',
    );
    return;
  }
  if (!window.confirm(
    "Assign GREAT SOLOMON_MASTERLIST_2026 to all accounts without an existing SIL dashboard? Existing SIL assignments will be left unchanged.",
  )) return;

  assignAllSilButton.disabled = true;
  assignAllSilButton.textContent = "Assigning to accounts...";
  try {
    const result = await invokeAdmin("assign-all-sil", {
      spreadsheetUrl: assignmentSpreadsheetInput.value,
      sheetNames
    });
    const summary = result.result;
    setFormMessage(
      assignDashboardMessage,
      `${summary.assignedCount} accounts assigned. ${summary.skippedExistingCount} existing SIL assignments left unchanged.`,
      "success"
    );
    await loadUsers();
  } catch (error) {
    setFormMessage(assignDashboardMessage, error.message || "Could not assign SIL to eligible accounts.");
  } finally {
    assignAllSilButton.disabled = false;
    assignAllSilButton.textContent = "Assign SIL to accounts without an existing SIL dashboard";
  }
});

document.querySelector("#copyCredentialButton").addEventListener("click", async () => {
  const username = createdUsername.textContent;
  const password = createdTemporaryPassword.textContent;
  if (!username || !password) return;
  try {
    await navigator.clipboard.writeText(`Username: ${username}\nTemporary password: ${password}`);
    setFormMessage(copyCredentialMessage, "Credentials copied. Share them securely.", "success");
  } catch (error) {
    setFormMessage(copyCredentialMessage, error.message || "Could not copy credentials. Select them to copy manually.");
  }
});

document.querySelector("#copyResetCredentialButton").addEventListener("click", async () => {
  const username = resetCredentialUsername.textContent;
  const password = resetCredentialPassword.textContent;
  if (!username || !password) return;
  try {
    await navigator.clipboard.writeText(`Username: ${username}\nTemporary password: ${password}`);
    setFormMessage(copyResetCredentialMessage, "Credentials copied. Share them securely.", "success");
  } catch (error) {
    setFormMessage(copyResetCredentialMessage, error.message || "Could not copy credentials. Select them to copy manually.");
  }
});

document.querySelector("#reloadUsersButton").addEventListener("click", loadUsers);
document.querySelector("#adminSignOutButton").addEventListener("click", async () => {
  const { error } = await window.madamSupabase.auth.signOut();
  if (error) {
    setFormMessage(usersMessage, error.message);
    return;
  }
  window.location.replace("./login.html");
});

initializeAdminPage().catch((error) => {
  setFormMessage(usersMessage, error.message || "Could not verify master-admin access.");
});
