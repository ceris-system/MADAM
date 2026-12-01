import { createClient } from "https://esm.sh/@supabase/supabase-js@2.120.0";
import { adminClient, requireUser } from "../_shared/auth.ts";
import {
  corsHeaders,
  errorResponse,
  HttpError,
  jsonResponse,
  readJson,
} from "../_shared/http.ts";

Deno.serve(async (request: Request) => {
  if (request.method === "OPTIONS") {
    return new Response("ok", { headers: corsHeaders });
  }
  if (request.method !== "POST") {
    return jsonResponse({ error: "Method not allowed." }, 405);
  }

  try {
    const { user, profile } = await requireUser(request);
    const body = await readJson(request);
    const newPassword = body.newPassword;
    if (
      typeof newPassword !== "string" || newPassword.length < 12 ||
      newPassword.length > 72
    ) {
      throw new HttpError(400, "The new password must be 12–72 characters.");
    }

    const { data: challenge, error: challengeError } = await adminClient
      .from("password_change_challenges")
      .select("temporary_password_hash")
      .eq("user_id", user.id)
      .maybeSingle();
    if (challengeError || !challenge) {
      throw new HttpError(
        400,
        "There is no pending temporary-password change for this account.",
      );
    }
    const digest = new Uint8Array(
      await crypto.subtle.digest(
        "SHA-256",
        new TextEncoder().encode(newPassword),
      ),
    );
    const submittedHash = Array.from(
      digest,
      (byte) => byte.toString(16).padStart(2, "0"),
    ).join("");
    if (submittedHash === challenge.temporary_password_hash) {
      throw new HttpError(
        400,
        "Choose a password different from the temporary password.",
      );
    }

    const supabaseUrl = Deno.env.get("SUPABASE_URL");
    const anonKey = Deno.env.get("SUPABASE_ANON_KEY");
    if (!supabaseUrl || !anonKey) {
      throw new Error("Supabase authentication configuration is unavailable.");
    }
    const verifier = createClient(supabaseUrl, anonKey, {
      auth: { autoRefreshToken: false, persistSession: false },
    });
    const { data: verified, error: verifyError } = await verifier.auth
      .signInWithPassword({
        email: `${profile.username}@users.madam.invalid`,
        password: newPassword,
      });
    if (verifyError || verified.user?.id !== user.id) {
      throw new HttpError(
        400,
        "The new password has not been applied to this account yet.",
      );
    }

    const { error: completionError } = await adminClient.rpc(
      "complete_password_change_for_user",
      {
        target_user_id: user.id,
      },
    );
    if (completionError) {
      throw new HttpError(
        500,
        "Could not finish the required password update.",
      );
    }
    return jsonResponse({ success: true });
  } catch (error) {
    return errorResponse(error);
  }
});
