import { HttpError } from "./http.ts";

const sheetsApiRoot = "https://sheets.googleapis.com/v4";
let cachedToken: { accessToken: string; expiresAt: number } | null = null;

function base64Url(bytes: Uint8Array): string {
  let binary = "";
  for (const byte of bytes) binary += String.fromCharCode(byte);
  return btoa(binary).replace(/=/g, "").replace(/\+/g, "-").replace(/\//g, "_");
}

function pemToBytes(pem: string): Uint8Array {
  const encoded = pem
    .replace(/-----BEGIN PRIVATE KEY-----/g, "")
    .replace(/-----END PRIVATE KEY-----/g, "")
    .replace(/\s/g, "");
  return Uint8Array.from(atob(encoded), (character) => character.charCodeAt(0));
}

async function getAccessToken(): Promise<string> {
  if (cachedToken && cachedToken.expiresAt > Date.now() + 60_000) {
    return cachedToken.accessToken;
  }

  const serviceAccountEmail = Deno.env.get("GOOGLE_SERVICE_ACCOUNT_EMAIL");
  const privateKeySetting = Deno.env.get("GOOGLE_SERVICE_ACCOUNT_PRIVATE_KEY");
  if (!serviceAccountEmail || !privateKeySetting) {
    throw new HttpError(
      500,
      "Google service-account secrets are not configured.",
    );
  }

  const now = Math.floor(Date.now() / 1000);
  const header = base64Url(
    new TextEncoder().encode(JSON.stringify({ alg: "RS256", typ: "JWT" })),
  );
  const payload = base64Url(new TextEncoder().encode(JSON.stringify({
    iss: serviceAccountEmail,
    scope: "https://www.googleapis.com/auth/spreadsheets",
    aud: "https://oauth2.googleapis.com/token",
    iat: now,
    exp: now + 3600,
  })));
  const unsignedAssertion = `${header}.${payload}`;
  const pemBytes = pemToBytes(privateKeySetting.replace(/\\n/g, "\n"));
  const keyData = new ArrayBuffer(pemBytes.byteLength);
  new Uint8Array(keyData).set(pemBytes);
  let privateKey: CryptoKey;
  try {
    privateKey = await crypto.subtle.importKey(
      "pkcs8",
      keyData,
      { name: "RSASSA-PKCS1-v1_5", hash: "SHA-256" },
      false,
      ["sign"],
    );
  } catch {
    throw new HttpError(
      500,
      "The Google service-account private key is invalid.",
    );
  }
  const signature = new Uint8Array(
    await crypto.subtle.sign(
      "RSASSA-PKCS1-v1_5",
      privateKey,
      new TextEncoder().encode(unsignedAssertion),
    ),
  );
  const assertion = `${unsignedAssertion}.${base64Url(signature)}`;
  const form = new URLSearchParams({
    grant_type: "urn:ietf:params:oauth:grant-type:jwt-bearer",
    assertion,
  });
  let response: Response;
  try {
    response = await fetch("https://oauth2.googleapis.com/token", {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body: form,
    });
  } catch {
    throw new HttpError(502, "Could not reach Google authorization.");
  }
  const result = await response.json();
  if (!response.ok || typeof result.access_token !== "string") {
    throw new HttpError(
      502,
      "Google could not authorize the configured service account.",
    );
  }

  cachedToken = {
    accessToken: result.access_token,
    expiresAt: Date.now() + Number(result.expires_in || 3600) * 1000,
  };
  return cachedToken.accessToken;
}

export async function googleApi(path: string, init: RequestInit = {}) {
  const accessToken = await getAccessToken();
  let response: Response;
  try {
    response = await fetch(`${sheetsApiRoot}/${path}`, {
      ...init,
      headers: {
        ...(init.headers || {}),
        Authorization: `Bearer ${accessToken}`,
        "Content-Type": "application/json",
      },
    });
  } catch {
    throw new HttpError(502, "Could not reach Google Sheets.");
  }
  const text = await response.text();
  let result: Record<string, unknown> = {};
  if (text) {
    try {
      result = JSON.parse(text);
    } catch {
      throw new HttpError(
        502,
        "Google Sheets returned an unreadable response.",
      );
    }
  }
  if (!response.ok) {
    const googleError = result.error as { message?: string } | undefined;
    throw new HttpError(
      502,
      googleError?.message ||
        `Google Sheets request failed (${response.status}).`,
    );
  }
  return result;
}

export function spreadsheetMetadataPath(spreadsheetId: string): string {
  const query = new URLSearchParams({
    fields: "properties(title),sheets.properties(sheetId,title,gridProperties(rowCount,columnCount))",
  });
  return `spreadsheets/${encodeURIComponent(spreadsheetId)}?${query}`;
}
