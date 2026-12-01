window.MADAM_AUTH_READY = (async function checkDashboardSession() {
  if (window.MADAM_SUPABASE_ERROR) throw new Error(window.MADAM_SUPABASE_ERROR);
  const client = window.madamSupabase;
  if (!client) throw new Error("Supabase is not configured.");

  const { data: sessionData, error: sessionError } = await client.auth.getSession();
  if (sessionError) throw sessionError;
  const session = sessionData.session;
  if (!session) {
    window.location.replace("./login.html");
    return null;
  }

  const { data: profile, error: profileError } = await client
    .from("profiles")
    .select("id, username, role, must_change_password")
    .eq("id", session.user.id)
    .single();
  if (profileError || !profile) throw profileError || new Error("Your account profile could not be loaded.");
  if (profile.must_change_password) {
    window.location.replace("./login.html?change=1");
    return null;
  }
  return { client, user: session.user, profile };
})()
  .then((auth) => {
    if (auth) {
      document.body.classList.remove("auth-pending");
      document.querySelector("#authLoading")?.remove();
    }
    return auth;
  })
  .catch((error) => {
    const loading = document.querySelector("#authLoading");
    if (loading) {
      loading.textContent = error.message || "Could not verify your sign-in. Please refresh and try again.";
      loading.classList.add("auth-error");
    }
    throw error;
  });
