import { createClient } from "https://esm.sh/@supabase/supabase-js@2.120.0";
import { HttpError } from "./http.ts";

const supabaseUrl = Deno.env.get("SUPABASE_URL");
const serviceRoleKey = Deno.env.get("SUPABASE_SERVICE_ROLE_KEY");

if (!supabaseUrl || !serviceRoleKey) {
  throw new Error(
    "SUPABASE_URL and SUPABASE_SERVICE_ROLE_KEY must be configured.",
  );
}

export const adminClient = createClient(supabaseUrl, serviceRoleKey, {
  auth: { autoRefreshToken: false, persistSession: false },
});

export async function requireUser(request: Request) {
  const authorization = request.headers.get("Authorization");
  const token = authorization?.match(/^Bearer\s+(.+)$/i)?.[1];
  if (!token) throw new HttpError(401, "Sign in to continue.");

  const { data: userData, error: userError } = await adminClient.auth.getUser(
    token,
  );
  if (userError || !userData.user) {
    throw new HttpError(401, "Your session is invalid or expired.");
  }

  const { data: profile, error: profileError } = await adminClient
    .from("profiles")
    .select("id, username, role, must_change_password")
    .eq("id", userData.user.id)
    .single();

  if (profileError || !profile) {
    throw new HttpError(403, "Your account profile is unavailable.");
  }
  return { user: userData.user, profile };
}

export async function requireMasterAdmin(request: Request) {
  const result = await requireUser(request);
  if (result.profile.role !== "master_admin") {
    throw new HttpError(403, "Master-admin access is required.");
  }
  if (result.profile.must_change_password) {
    throw new HttpError(
      403,
      "Change your temporary password before continuing.",
    );
  }
  return result;
}
