const loginForm = document.querySelector("#loginForm");
const passwordChangeForm = document.querySelector("#passwordChangeForm");
const forgotPasswordForm = document.querySelector("#forgotPasswordForm");
const loginMessage = document.querySelector("#loginMessage");
const passwordMessage = document.querySelector("#passwordMessage");
const forgotPasswordButton = document.querySelector("#forgotPasswordButton");
const resetUsernameInput = document.querySelector("#resetUsernameInput");
const resetTemporaryPasswordInput = document.querySelector("#resetTemporaryPasswordInput");
const resetNewPasswordInput = document.querySelector("#resetNewPasswordInput");
const resetConfirmPasswordInput = document.querySelector("#resetConfirmPasswordInput");
const forgotPasswordMessage = document.querySelector("#forgotPasswordMessage");
const resetPasswordSubmitButton = document.querySelector("#resetPasswordSubmitButton");
const backToSignInButton = document.querySelector("#backToSignInButton");
const loginButton = document.querySelector("#loginButton");
const changePasswordButton = document.querySelector("#changePasswordButton");
let authenticatedUser = null;
const loginTitle = "Welcome back";
const loginDescription = "Sign in with the username and password provided by your administrator.";

function showMessage(element, message, isError = true) {
  element.textContent = message;
  element.classList.toggle("error", isError);
  element.classList.toggle("success", !isError && Boolean(message));
}

async function passwordChangeFunctionError(error) {
  let message = error?.message || "Could not complete the password change.";
  if (error?.context instanceof Response) {
    const body = await error.context.clone().json().catch(() => null);
    if (typeof body?.error === "string") message = body.error;
    else if (typeof body?.message === "string") message = body.message;
  }
  return new Error(message);
}

function usernameAuthEmail(username) {
  return `${username.trim().toLowerCase()}@users.madam.invalid`;
}

forgotPasswordButton.addEventListener("click", () => {
  document.body.classList.add("auth-reset-mode");
  loginForm.hidden = true;
  passwordChangeForm.hidden = true;
  forgotPasswordForm.hidden = false;
  resetUsernameInput.value =
    document.querySelector("#usernameInput").value.trim().toLowerCase();
  document.querySelector(".auth-heading h1").textContent = "Reset your password";
  document.querySelector(".auth-heading > p:last-child").textContent =
    "Enter the temporary password provided by your administrator, then choose a new password.";
  forgotPasswordButton.setAttribute("aria-expanded", "true");
  resetUsernameInput.focus();
});

backToSignInButton.addEventListener("click", () => {
  const username = resetUsernameInput.value.trim();
  document.body.classList.remove("auth-reset-mode");
  forgotPasswordForm.reset();
  document.querySelector("#usernameInput").value = username;
  forgotPasswordForm.hidden = true;
  loginForm.hidden = false;
  document.querySelector(".auth-heading h1").textContent = loginTitle;
  document.querySelector(".auth-heading > p:last-child").textContent =
    loginDescription;
  forgotPasswordButton.setAttribute("aria-expanded", "false");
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
    document.body.classList.remove("auth-reset-mode");
    authenticatedUser = user;
    loginForm.hidden = true;
    forgotPasswordForm.hidden = true;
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

forgotPasswordForm.addEventListener("submit", async (event) => {
  event.preventDefault();
  showMessage(forgotPasswordMessage, "");
  const username = resetUsernameInput.value.trim().toLowerCase();
  const temporaryPassword = resetTemporaryPasswordInput.value;
  const newPassword = resetNewPasswordInput.value;
  const confirmation = resetConfirmPasswordInput.value;
  if (!/^[a-z0-9._-]{3,30}$/.test(username)) {
    showMessage(forgotPasswordMessage, "Enter a valid username.");
    return;
  }
  if (newPassword.length < 6 || newPassword.length > 72) {
    showMessage(forgotPasswordMessage, "Use a new password with 6–72 characters.");
    return;
  }
  if (newPassword !== confirmation) {
    showMessage(forgotPasswordMessage, "The new passwords do not match.");
    return;
  }
  if (newPassword === temporaryPassword) {
    showMessage(
      forgotPasswordMessage,
      "Choose a new password different from the temporary password.",
    );
    return;
  }

  resetPasswordSubmitButton.disabled = true;
  resetPasswordSubmitButton.textContent = "Updating...";
  try {
    if (window.MADAM_SUPABASE_ERROR || !window.madamSupabase) {
      throw new Error(window.MADAM_SUPABASE_ERROR || "Supabase is not configured.");
    }
    const { data, error: signInError } = await window.madamSupabase.auth
      .signInWithPassword({
        email: usernameAuthEmail(username),
        password: temporaryPassword,
      });
    if (signInError) {
      if (/invalid login credentials/i.test(signInError.message)) {
        throw new Error("Username or temporary password is incorrect.");
      }
      throw signInError;
    }
    if (!data.user) throw new Error("Account verification failed.");

    const { data: profile, error: profileError } = await window.madamSupabase
      .from("profiles")
      .select("must_change_password")
      .eq("id", data.user.id)
      .single();
    if (profileError || !profile) {
      await window.madamSupabase.auth.signOut();
      throw profileError || new Error("Your account profile could not be loaded.");
    }
    if (!profile.must_change_password) {
      await window.madamSupabase.auth.signOut();
      throw new Error("Ask your administrator to issue a temporary password before resetting your password.");
    }

    const { error: updateError } = await window.madamSupabase.auth.updateUser({
      password: newPassword,
    });
    if (updateError) throw updateError;
    const { error: completionError } = await window.madamSupabase.functions
      .invoke("complete-password-change", {
        body: { newPassword },
      });
    if (completionError) {
      throw await passwordChangeFunctionError(completionError);
    }
    window.location.replace("./index.html");
  } catch (error) {
    showMessage(
      forgotPasswordMessage,
      error.message || "Could not update your password.",
    );
  } finally {
    resetPasswordSubmitButton.disabled = false;
    resetPasswordSubmitButton.textContent = "Reset password";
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
    if (completionError) {
      throw await passwordChangeFunctionError(completionError);
    }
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
