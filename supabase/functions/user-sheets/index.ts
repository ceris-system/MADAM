import { adminClient, requireUser } from "../_shared/auth.ts";
import {
  corsHeaders,
  errorResponse,
  HttpError,
  jsonResponse,
  readJson,
} from "../_shared/http.ts";
import { googleApi, spreadsheetMetadataPath } from "../_shared/google.ts";

type SheetMetadata = {
  sheets?: Array<{ properties?: { sheetId?: number; title?: string } }>;
};

function sheetRange(sheetName: string, suffix: string): string {
  return `${
    encodeURIComponent(`'${sheetName.replace(/'/g, "''")}'!${suffix}`)
  }`;
}

function columnName(columnNumber: number): string {
  let number = columnNumber;
  let result = "";
  while (number > 0) {
    const remainder = (number - 1) % 26;
    result = String.fromCharCode(65 + remainder) + result;
    number = Math.floor((number - 1) / 26);
  }
  return result;
}

function requireRowNumber(value: unknown): number {
  const rowNumber = Number(value);
  if (!Number.isInteger(rowNumber) || rowNumber < 2 || rowNumber > 10000) {
    throw new HttpError(400, "Choose a valid data row (rows 2–10000).");
  }
  return rowNumber;
}

function requireValues(value: unknown): string[] {
  if (!Array.isArray(value) || value.length < 1 || value.length > 26) {
    throw new HttpError(400, "Row data must contain between 1 and 26 columns.");
  }
  return value.map((cell) => {
    if (cell === null || cell === undefined) return "";
    if (
      typeof cell !== "string" && typeof cell !== "number" &&
      typeof cell !== "boolean"
    ) {
      throw new HttpError(
        400,
        "Cell values must be text, numbers, or booleans.",
      );
    }
    return String(cell);
  });
}

function isWritableSheetName(sheetName: string): boolean {
  const normalized = sheetName.toLowerCase().replace(/[^a-z0-9]/g, "");
  return normalized === "manning" || normalized === "manningsheet";
}

async function getDashboardSpreadsheet(
  spreadsheetId: string,
): Promise<SheetMetadata> {
  return await googleApi(
    spreadsheetMetadataPath(spreadsheetId),
  ) as SheetMetadata;
}

function findSheet(metadata: SheetMetadata, sheetName: string) {
  const sheet = metadata.sheets?.find((item) =>
    item.properties?.title === sheetName
  );
  if (!sheet?.properties || typeof sheet.properties.sheetId !== "number") {
    throw new HttpError(
      400,
      "That sheet tab is not part of your assigned spreadsheet.",
    );
  }
  return sheet.properties;
}

Deno.serve(async (request: Request) => {
  if (request.method === "OPTIONS") {
    return new Response("ok", { headers: corsHeaders });
  }
  if (request.method !== "POST") {
    return jsonResponse({ error: "Method not allowed." }, 405);
  }

  try {
    const { user, profile } = await requireUser(request);
    if (profile.must_change_password) {
      throw new HttpError(
        403,
        "Change your temporary password before using the dashboard.",
      );
    }

    const body = await readJson(request);
    const { data: assignments, error: assignmentError } = await adminClient
      .from("user_dashboards")
      .select("category, spreadsheet_id, sheet_name, allowed_sheets")
      .eq("user_id", user.id);
    if (assignmentError) {
      throw new HttpError(500, "Could not load your dashboard assignments.");
    }
    const requestedCategory = typeof body.category === "string"
      ? body.category.trim()
      : "";
    const requestedSpreadsheetId = body.spreadsheetId;
    let assignment = requestedCategory
      ? assignments?.find((item) => item.category === requestedCategory)
      : requestedSpreadsheetId
      ? assignments?.find((item) =>
        item.spreadsheet_id === requestedSpreadsheetId
      )
      : null;
    if (!assignment && !requestedCategory && !requestedSpreadsheetId) {
      assignment = assignments?.length === 1 ? assignments[0] : null;
    }
    if (!assignment) {
      throw new HttpError(
        403,
        "No dashboard has been assigned to your account.",
      );
    }
    if (
      requestedSpreadsheetId &&
      requestedSpreadsheetId !== assignment.spreadsheet_id
    ) {
      throw new HttpError(
        403,
        "You can only access the spreadsheet assigned to your account.",
      );
    }
    const action = typeof body.action === "string" ? body.action : "";
    if (
      !["metadata", "values", "append", "update", "delete"].includes(action)
    ) {
      throw new HttpError(400, "Unsupported spreadsheet action.");
    }
    const spreadsheetId = assignment.spreadsheet_id;
    const allowedSheetNames: string[] =
      Array.isArray(assignment.allowed_sheets) &&
        assignment.allowed_sheets.length
        ? assignment.allowed_sheets
        : [assignment.sheet_name];

    if (action === "metadata") {
      const metadata = await getDashboardSpreadsheet(spreadsheetId);
      const allowedNames = new Set(allowedSheetNames);
      return jsonResponse({
        ...metadata,
        category: assignment.category,
        defaultSheetName: assignment.sheet_name,
        sheets: (metadata.sheets || []).filter((sheet) =>
          allowedNames.has(sheet.properties?.title || "")
        ),
      });
    }

    const sheetName = typeof body.sheetName === "string"
      ? body.sheetName.trim()
      : "";
    if (!sheetName) throw new HttpError(400, "Choose a sheet tab.");
    if (!allowedSheetNames.includes(sheetName)) {
      throw new HttpError(
        403,
        "That tab is not included in your dashboard assignment.",
      );
    }
    if (
      ["append", "update", "delete"].includes(action) &&
      !isWritableSheetName(sheetName)
    ) {
      throw new HttpError(
        403,
        "Editing and deletion are only allowed on the MANNING tab.",
      );
    }
    const metadata = await getDashboardSpreadsheet(spreadsheetId);
    const sheet = findSheet(metadata, sheetName);

    if (action === "values") {
      const range = sheetRange(sheetName, "A1:Z10000");
      const result = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${range}`,
      );
      return jsonResponse(result);
    }

    if (action === "append" || action === "update") {
      let values = requireValues(body.values);
      const rowNumber = action === "update"
        ? requireRowNumber(body.rowNumber)
        : null;
      if (action === "update") {
        const rowRange = sheetRange(sheetName, `A${rowNumber}:Z${rowNumber}`);
        const formulaQuery = new URLSearchParams({
          valueRenderOption: "FORMULA",
        });
        const [formattedRow, formulaRow] = await Promise.all([
          googleApi(
            `spreadsheets/${
              encodeURIComponent(spreadsheetId)
            }/values/${rowRange}`,
          ),
          googleApi(
            `spreadsheets/${
              encodeURIComponent(spreadsheetId)
            }/values/${rowRange}?${formulaQuery}`,
          ),
        ]);
        const currentValues =
          (formattedRow.values as string[][] | undefined)?.[0] || [];
        const currentFormulas =
          (formulaRow.values as string[][] | undefined)?.[0] || [];
        values = values.map((value, index) => {
          const formula = currentFormulas[index];
          return typeof formula === "string" &&
              formula.startsWith("=") &&
              String(currentValues[index] ?? "") === value
            ? formula
            : value;
        });
      }
      const range = action === "append"
        ? sheetRange(sheetName, `A:${columnName(values.length)}`)
        : sheetRange(
          sheetName,
          `A${rowNumber}:${columnName(values.length)}${rowNumber}`,
        );
      const path = action === "append"
        ? `spreadsheets/${
          encodeURIComponent(spreadsheetId)
        }/values/${range}:append?valueInputOption=USER_ENTERED&insertDataOption=INSERT_ROWS`
        : `spreadsheets/${
          encodeURIComponent(spreadsheetId)
        }/values/${range}?valueInputOption=USER_ENTERED`;
      const result = await googleApi(path, {
        method: action === "append" ? "POST" : "PUT",
        body: JSON.stringify({ majorDimension: "ROWS", values: [values] }),
      });
      return jsonResponse(result);
    }

    if (action === "delete") {
      const rowNumber = requireRowNumber(body.rowNumber);
      const result = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({
            requests: [{
              deleteDimension: {
                range: {
                  sheetId: sheet.sheetId,
                  dimension: "ROWS",
                  startIndex: rowNumber - 1,
                  endIndex: rowNumber,
                },
              },
            }],
          }),
        },
      );
      return jsonResponse(result);
    }

    throw new HttpError(400, "Unsupported spreadsheet action.");
  } catch (error) {
    return errorResponse(error);
  }
});
