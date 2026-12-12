const loginForm = document.querySelector("#loginForm");
const passwordChangeForm = document.querySelector("#passwordChangeForm");
const loginMessage = document.querySelector("#loginMessage");
const passwordMessage = document.querySelector("#passwordMessage");
const forgotPasswordButton = document.querySelector("#forgotPasswordButton");
const forgotPasswordHelp = document.querySelector("#forgotPasswordHelp");
const loginButton = document.querySelector("#loginButton");
const changePasswordButton = document.querySelector("#changePasswordButton");
let authenticatedUser = null;

function showMessage(element, message, isError = true) {
  element.textContent = message;
  element.classList.toggle("error", isError);
  element.classList.toggle("success", !isError && Boolean(message));
}

function usernameAuthEmail(username) {
  return `${username.trim().toLowerCase()}@users.madam.invalid`;
}

forgotPasswordButton.addEventListener("click", () => {
  const isExpanded = forgotPasswordButton.getAttribute("aria-expanded") === "true";
  forgotPasswordButton.setAttribute("aria-expanded", String(!isExpanded));
  forgotPasswordHelp.classList.toggle("hidden", isExpanded);
});

if (new URLSearchParams(window.location.search).get("accountUpdated") === "1") {
  showMessage(loginMessage, "Admin login updated. Sign in with your new username and password.", false);
}

async function showRequiredPasswordChange(user) {
  const { data: profile, error } = await window.madamSupabase
    .from("profiles")
    .select("id, username, role, must_change_password")
    .eq("id", user.id)
    .single();
  if (error || !profile) {
    await window.madamSupabase.auth.signOut();
    throw error || new Error("Your account profile could not be loaded.");
  }
  if (profile.must_change_password) {
    authenticatedUser = user;
    loginForm.hidden = true;
    passwordChangeForm.hidden = false;
    document.querySelector(".auth-heading h1").textContent = "Secure your account";
    document.querySelector(".auth-heading > p:last-child").textContent = `Welcome, ${profile.username}. Update your temporary password to continue.`;
    return;
  }
  window.location.replace("./index.html");
}

loginForm.addEventListener("submit", async (event) => {
  event.preventDefault();
  showMessage(loginMessage, "");
  const username = document.querySelector("#usernameInput").value.trim().toLowerCase();
  const password = document.querySelector("#passwordInput").value;
  if (!/^[a-z0-9._-]{3,30}$/.test(username)) {
    showMessage(loginMessage, "Enter a valid username.");
    return;
  }

  loginButton.disabled = true;
  loginButton.textContent = "Signing in...";
  try {
    if (window.MADAM_SUPABASE_ERROR || !window.madamSupabase) {
      throw new Error(window.MADAM_SUPABASE_ERROR || "Supabase is not configured.");
    }
    const { data, error } = await window.madamSupabase.auth.signInWithPassword({
      email: usernameAuthEmail(username),
      password
    });
    if (error) {
      const message = /invalid login credentials/i.test(error.message)
        ? "Incorrect username or password."
        : error.message;
      throw new Error(message);
    }
    if (!data.user) throw new Error("Sign-in did not return an account.");
    await showRequiredPasswordChange(data.user);
  } catch (error) {
    showMessage(loginMessage, error.message || "Could not sign in.");
  } finally {
    loginButton.disabled = false;
    loginButton.textContent = "Sign in";
  }
});

passwordChangeForm.addEventListener("submit", async (event) => {
  event.preventDefault();
  showMessage(passwordMessage, "");
  const newPassword = document.querySelector("#newPasswordInput").value;
  const confirmation = document.querySelector("#confirmPasswordInput").value;
  if (newPassword.length < 6) {
    showMessage(passwordMessage, "Use a password with at least 6 characters.");
    return;
  }
  if (newPassword.length > 72) {
    showMessage(passwordMessage, "Use a password with no more than 72 characters.");
    return;
  }
  if (newPassword !== confirmation) {
    showMessage(passwordMessage, "The passwords do not match.");
    return;
  }

  changePasswordButton.disabled = true;
  changePasswordButton.textContent = "Updating...";
  try {
    if (!authenticatedUser) throw new Error("Sign in again before changing your password.");
    const { error: updateError } = await window.madamSupabase.auth.updateUser({ password: newPassword });
    if (updateError) throw updateError;
    const { error: completionError } = await window.madamSupabase.functions.invoke("complete-password-change", {
      body: { newPassword }
    });
    if (completionError) throw completionError;
    window.location.replace("./index.html");
  } catch (error) {
    showMessage(passwordMessage, error.message || "Could not update your password.");
  } finally {
    changePasswordButton.disabled = false;
    changePasswordButton.textContent = "Update password";
  }
});

(async function resumeExistingSession() {
  if (window.MADAM_SUPABASE_ERROR || !window.madamSupabase) {
    showMessage(loginMessage, window.MADAM_SUPABASE_ERROR || "Supabase is not configured.");
    loginButton.disabled = true;
    return;
  }
  const { data, error } = await window.madamSupabase.auth.getSession();
  if (error) {
    showMessage(loginMessage, error.message);
    return;
  }
  if (data.session?.user) {
    try {
      await showRequiredPasswordChange(data.session.user);
    } catch (profileError) {
      showMessage(loginMessage, profileError.message || "Could not load your account.");
    }
  }
})();
