import { adminClient, requireMasterAdmin } from "../_shared/auth.ts";
import {
  corsHeaders,
  errorResponse,
  HttpError,
  jsonResponse,
  readJson,
} from "../_shared/http.ts";
import { googleApi, spreadsheetMetadataPath } from "../_shared/google.ts";

const usernamePattern = /^[a-z0-9._-]{3,30}$/;

function requiredText(
  value: unknown,
  label: string,
  maxLength: number,
): string {
  if (typeof value !== "string") {
    throw new HttpError(400, `${label} is required.`);
  }
  const text = value.trim();
  if (!text || text.length > maxLength) {
    throw new HttpError(
      400,
      `${label} is required and must be at most ${maxLength} characters.`,
    );
  }
  return text;
}

function spreadsheetIdFromInput(value: unknown): string {
  const input = requiredText(value, "Google spreadsheet URL or ID", 500);
  const match = input.match(
    /^https?:\/\/docs\.google\.com\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/i,
  );
  const id = match ? match[1] : input;
  if (!/^[a-zA-Z0-9_-]{10,}$/.test(id)) {
    throw new HttpError(
      400,
      "Enter a valid Google Sheets URL or spreadsheet ID.",
    );
  }
  return id;
}

function authEmail(username: string): string {
  return `${username}@users.madam.invalid`;
}

async function passwordHash(password: string): Promise<string> {
  const digest = new Uint8Array(
    await crypto.subtle.digest("SHA-256", new TextEncoder().encode(password)),
  );
  return Array.from(digest, (byte) => byte.toString(16).padStart(2, "0")).join(
    "",
  );
}

async function listUsers() {
  const [
    { data: profiles, error: profileError },
    { data: dashboards, error: dashboardError },
  ] = await Promise.all([
    adminClient
      .from("profiles")
      .select("id, username, role, must_change_password, created_at")
      .order("username"),
    adminClient
      .from("user_dashboards")
      .select("user_id, category, spreadsheet_id, sheet_name"),
  ]);
  if (profileError || dashboardError) {
    throw new HttpError(500, "Could not load user accounts.");
  }

  const dashboardByUser = new Map(
    (dashboards || []).map((dashboard) => [dashboard.user_id, dashboard]),
  );
  return (profiles || []).map((profile) => ({
    ...profile,
    dashboard: dashboardByUser.get(profile.id) || null,
  }));
}

async function createUser(body: Record<string, unknown>) {
  const username = requiredText(body.username, "Username", 30).toLowerCase();
  if (!usernamePattern.test(username)) {
    throw new HttpError(
      400,
      "Username must be 3–30 characters using letters, numbers, dots, underscores, or hyphens.",
    );
  }
  if (
    typeof body.temporaryPassword !== "string" ||
    body.temporaryPassword.length < 12 || body.temporaryPassword.length > 72
  ) {
    throw new HttpError(400, "Temporary passwords must be 12–72 characters.");
  }
  const temporaryPassword = body.temporaryPassword;
  const category = requiredText(body.category, "Dashboard category", 80);
  const sheetName = requiredText(body.sheetName, "Sheet tab name", 100);
  const spreadsheetId = spreadsheetIdFromInput(
    body.spreadsheetUrl ?? body.spreadsheetId,
  );

  let spreadsheet: Record<string, unknown>;
  try {
    spreadsheet = await googleApi(spreadsheetMetadataPath(spreadsheetId));
  } catch (error) {
    const message = error instanceof Error
      ? error.message
      : "Google Sheets could not access the spreadsheet.";
    throw new HttpError(
      400,
      `Could not verify this spreadsheet. Share it with the configured Google service account as an Editor, then try again. ${message}`,
    );
  }
  const sheets = Array.isArray(spreadsheet.sheets) ? spreadsheet.sheets : [];
  const hasSheet = sheets.some((sheet) => {
    const properties =
      (sheet as { properties?: { title?: string } }).properties;
    return properties?.title === sheetName;
  });
  if (!hasSheet) {
    throw new HttpError(
      400,
      `The spreadsheet does not contain a tab named "${sheetName}".`,
    );
  }

  const { data: created, error: createError } = await adminClient.auth.admin
    .createUser({
      email: authEmail(username),
      password: temporaryPassword,
      email_confirm: true,
      user_metadata: { username },
    });
  if (createError || !created.user) {
    throw new HttpError(
      400,
      createError?.message || "Could not create this account.",
    );
  }

  const { error: profileError } = await adminClient.from("profiles").upsert({
    id: created.user.id,
    username,
    role: "user",
    must_change_password: true,
  });
  if (profileError) {
    const { error: cleanupError } = await adminClient.auth.admin.deleteUser(
      created.user.id,
    );
    if (cleanupError) {
      console.error("Could not remove incomplete user:", cleanupError);
    }
    throw new HttpError(400, profileError.message);
  }

  const { error: challengeError } = await adminClient.from(
    "password_change_challenges",
  ).insert({
    user_id: created.user.id,
    temporary_password_hash: await passwordHash(temporaryPassword),
  });
  if (challengeError) {
    const { error: cleanupError } = await adminClient.auth.admin.deleteUser(
      created.user.id,
    );
    if (cleanupError) {
      console.error("Could not remove incomplete user:", cleanupError);
    }
    throw new HttpError(
      500,
      "Could not set up the required first-login password change.",
    );
  }

  const { error: assignmentError } = await adminClient.from("user_dashboards")
    .upsert({
      user_id: created.user.id,
      category,
      spreadsheet_id: spreadsheetId,
      sheet_name: sheetName,
    });
  if (assignmentError) {
    const { error: cleanupError } = await adminClient.auth.admin.deleteUser(
      created.user.id,
    );
    if (cleanupError) {
      console.error("Could not remove incomplete user:", cleanupError);
    }
    throw new HttpError(
      500,
      "The account was created but its dashboard could not be assigned.",
    );
  }

  return {
    id: created.user.id,
    username,
    dashboard: {
      category,
      spreadsheet_id: spreadsheetId,
      sheet_name: sheetName,
    },
  };
}

Deno.serve(async (request: Request) => {
  if (request.method === "OPTIONS") {
    return new Response("ok", { headers: corsHeaders });
  }
  if (request.method !== "POST") {
    return jsonResponse({ error: "Method not allowed." }, 405);
  }

  try {
    await requireMasterAdmin(request);
    const body = await readJson(request);
    if (body.action === "list") {
      return jsonResponse({
        users: await listUsers(),
        googleServiceAccountEmail:
          Deno.env.get("GOOGLE_SERVICE_ACCOUNT_EMAIL") || "",
      });
    }
    if (body.action === "create") {
      return jsonResponse({ user: await createUser(body) }, 201);
    }
    throw new HttpError(400, "Unsupported user-management action.");
  } catch (error) {
    return errorResponse(error);
  }
});
