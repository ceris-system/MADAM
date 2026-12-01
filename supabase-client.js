(function initializeSupabaseClient() {
  const config = window.MADAM_SUPABASE_CONFIG;
  if (!window.supabase?.createClient) {
    window.MADAM_SUPABASE_ERROR = "Supabase's browser library could not be loaded. Check your internet connection.";
    return;
  }
  if (!config || !/^https:\/\/[^/]+\.supabase\.co$/.test(config.url) || !config.anonKey || config.anonKey === "YOUR_SUPABASE_ANON_KEY") {
    window.MADAM_SUPABASE_ERROR = "Add your Supabase project URL and anon key to supabase-config.js.";
    return;
  }

  window.madamSupabase = window.supabase.createClient(config.url, config.anonKey, {
    auth: {
      autoRefreshToken: true,
      detectSessionInUrl: true,
      persistSession: true
    }
  });
})();
